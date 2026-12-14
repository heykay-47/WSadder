const path = require('node:path').posix;
const { crc32, deflateRawSync, inflateRawSync } = require('node:zlib');
const { SaxesParser } = require('saxes');
const { utils } = require('xlsx');

const STATUS_HEADER = 'WhatsApp Add Status';
const PACKAGE_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_RELS = [
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  'http://purl.oclc.org/ooxml/officeDocument/relationships',
];
const SPREADSHEET = [
  'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'http://purl.oclc.org/ooxml/spreadsheetml/main',
];
const utf8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });

function requireFormat(condition, reason) {
  if (!condition) throw new Error(`Cannot update source workbook: ${reason}.`);
}

// Keep existing local records (including extras, compression and descriptors) and
// central directory metadata. Only the replaced record and ZIP offsets need edits.
function readZip(source) {
  requireFormat(Buffer.isBuffer(source) && source.length >= 22, 'invalid ZIP archive');
  const endSignature = Buffer.from([0x50, 0x4b, 0x05, 0x06]);
  let end = source.lastIndexOf(endSignature, source.length - 22);
  while (end >= 0) {
    if (end + 22 + source.readUInt16LE(end + 20) <= source.length &&
        source.readUInt32LE(end + 16) + source.readUInt32LE(end + 12) === end) break;
    end = end === 0 ? -1 : source.lastIndexOf(endSignature, end - 1);
  }
  requireFormat(end >= 0, 'missing ZIP directory');
  const count = source.readUInt16LE(end + 10);
  const centralStart = source.readUInt32LE(end + 16);
  requireFormat(count !== 0xffff && source.readUInt32LE(end + 4) === 0 &&
    source.readUInt16LE(end + 8) === count && centralStart + source.readUInt32LE(end + 12) === end,
  'unsupported ZIP64, split or malformed ZIP directory');

  const entries = new Map();
  let central = centralStart;
  for (let index = 0; index < count; index++) {
    requireFormat(central + 46 <= end && source.readUInt32LE(central) === 0x02014b50, 'invalid ZIP directory entry');
    const nameLength = source.readUInt16LE(central + 28);
    const nameEnd = central + 46 + nameLength;
    const next = nameEnd + source.readUInt16LE(central + 30) + source.readUInt16LE(central + 32);
    requireFormat(nameLength > 0 && next <= end && source.readUInt16LE(central + 34) === 0, 'invalid ZIP entry lengths');
    const rawName = source.subarray(central + 46, nameEnd);
    const name = utf8.decode(rawName);
    const key = name.toLowerCase();
    requireFormat(!entries.has(key) && !/^[\\/]|[\\\0]/.test(name), 'invalid or duplicate ZIP entry name');
    const flags = source.readUInt16LE(central + 8);
    const method = source.readUInt16LE(central + 10);
    const crc = source.readUInt32LE(central + 16);
    const compressed = source.readUInt32LE(central + 20);
    const size = source.readUInt32LE(central + 24);
    const local = source.readUInt32LE(central + 42);
    requireFormat((flags & ~0x080e) === 0 && (method === 0 || method === 8) &&
      compressed !== 0xffffffff && size !== 0xffffffff, `unsupported ZIP entry "${name}"`);
    entries.set(key, { name, rawName, central, flags, method, crc, compressed, size, local });
    central = next;
  }
  requireFormat(central === end, 'invalid ZIP directory length');

  const ordered = [...entries.values()].sort((a, b) => a.local - b.local);
  for (const [index, entry] of ordered.entries()) {
    const { name, rawName, local, flags, method, crc, compressed, size } = entry;
    const limit = ordered[index + 1]?.local ?? centralStart;
    const invalid = `invalid ZIP local record for "${name}"`;
    requireFormat(local + 30 <= limit && source.readUInt32LE(local) === 0x04034b50, invalid);
    const nameEnd = local + 30 + source.readUInt16LE(local + 26);
    const data = nameEnd + source.readUInt16LE(local + 28);
    const dataEnd = data + compressed;
    requireFormat(dataEnd <= limit && source.readUInt16LE(local + 6) === flags &&
      source.readUInt16LE(local + 8) === method && rawName.equals(source.subarray(local + 30, nameEnd)), invalid);
    const hasDescriptor = (flags & 8) !== 0;
    const matches = offset => offset + 12 <= limit && source.readUInt32LE(offset) === crc &&
      source.readUInt32LE(offset + 4) === compressed && source.readUInt32LE(offset + 8) === size;
    let descriptor;
    if (hasDescriptor) {
      descriptor = dataEnd + 4 <= limit && source.readUInt32LE(dataEnd) === 0x08074b50 && matches(dataEnd + 4)
        ? dataEnd + 4 : dataEnd;
    }
    requireFormat(matches(descriptor ?? (local + 14)), invalid);
    Object.assign(entry, { data, dataEnd, descriptor });
  }
  return { entries, centralStart, end };
}

function partXml(source, entry) {
  requireFormat(entry, 'missing XML package part');
  const compressed = source.subarray(entry.data, entry.dataEnd);
  const content = entry.method === 0 ? compressed : inflateRawSync(compressed, { maxOutputLength: entry.size || 1 });
  requireFormat(content.length === entry.size && crc32(content) === entry.crc, `invalid ZIP data for "${entry.name}"`);
  return utf8.decode(content);
}

function replacePart(source, zip, entry, content) {
  const compressed = entry.method === 0 ? content : deflateRawSync(content);
  const delta = compressed.length - entry.compressed;
  requireFormat(zip.centralStart + delta < 0xffffffff && content.length < 0xffffffff, 'output requires ZIP64');
  const output = Buffer.concat([source.subarray(0, entry.data), compressed, source.subarray(entry.dataEnd)]);
  const checksum = crc32(content);
  function writeSizes(offset) {
    output.writeUInt32LE(checksum, offset);
    output.writeUInt32LE(compressed.length, offset + 4);
    output.writeUInt32LE(content.length, offset + 8);
  }
  if (entry.descriptor === undefined) {
    writeSizes(entry.local + 14);
  } else {
    // Writers typically leave these local fields at zero when using a descriptor.
    for (const [offset, value] of [[14, checksum], [18, compressed.length], [22, content.length]]) {
      if (source.readUInt32LE(entry.local + offset)) output.writeUInt32LE(value, entry.local + offset);
    }
    writeSizes(entry.descriptor + delta);
  }
  writeSizes(entry.central + delta + 16);
  for (const member of zip.entries.values()) {
    if (member.local > entry.local) output.writeUInt32LE(member.local + delta, member.central + delta + 42);
  }
  output.writeUInt32LE(zip.centralStart + delta, zip.end + delta + 16);
  return output;
}

// Parse names and namespaces, but edit the original text using the source spans.
// Serializing a DOM would also rewrite whitespace, entities and extension markup.
function xmlTree(xml, fileName) {
  const parser = new SaxesParser({ xmlns: true, fileName });
  const stack = [];
  let start;
  let root;
  parser.on('xmldecl', ({ version, encoding }) => {
    requireFormat(version === '1.0' && (!encoding || /^utf-8$/i.test(encoding)), `unsupported XML encoding or version in "${fileName}"`);
  });
  parser.on('doctype', () => requireFormat(false, `unexpected XML doctype in "${fileName}"`));
  parser.on('opentagstart', () => { start = xml.lastIndexOf('<', parser.position - 1); });
  parser.on('opentag', tag => {
    const node = { ...tag, start, openEnd: parser.position, children: [] };
    const parent = stack.at(-1);
    if (parent) parent.children.push(node);
    else root = node;
    stack.push(node);
  });
  parser.on('closetag', () => {
    const node = stack.pop();
    node.end = parser.position;
    node.closeStart = node.isSelfClosing ? node.openEnd : xml.lastIndexOf('<', node.end - 1);
  });
  parser.write(xml).close();
  return root;
}

function attr(node, name) {
  return node.attributes[name]?.value;
}

function children(node, local, uri = node.uri) {
  return node.children.filter(child => child.local === local && child.uri === uri);
}

function only(matches, description) {
  requireFormat(matches.length === 1, `expected one ${description}`);
  return matches[0];
}

function relationships(source, zip, part) {
  const rels = part === '' ? '_rels/.rels' : path.join(path.dirname(part), '_rels', `${path.basename(part)}.rels`);
  const root = xmlTree(partXml(source, zip.entries.get(rels.toLowerCase())), rels);
  requireFormat(root.local === 'Relationships' && root.uri === PACKAGE_RELS, `invalid relationships in "${rels}"`);
  const byId = new Map();
  for (const rel of children(root, 'Relationship')) {
    const id = attr(rel, 'Id');
    requireFormat(id && !byId.has(id), `invalid relationship ID in "${rels}"`);
    byId.set(id, rel);
  }
  return byId;
}

function officeRelationship(rel, kind) {
  return OFFICE_RELS.some(namespace => attr(rel, 'Type') === `${namespace}/${kind}`);
}

function relationshipPart(zip, from, rel) {
  const target = attr(rel, 'Target');
  const mode = attr(rel, 'TargetMode');
  requireFormat((mode === undefined || mode === 'Internal') && target &&
    !/^[a-z][a-z\d+.-]*:|^\/\/|[\\#?\0]/i.test(target), 'unsupported external or invalid package relationship');
  const absoluteTarget = target.startsWith('/');
  const segments = absoluteTarget || !from ? [] : from.name.split('/').slice(0, -1);
  for (const segment of (absoluteTarget ? target.slice(1) : target).split('/')) {
    if (segment === '.') continue;
    requireFormat(segment && (segment !== '..' || segments.length), 'invalid package relationship path');
    if (segment === '..') segments.pop();
    else segments.push(segment);
  }
  const absolute = segments.join('/');
  const entry = zip.entries.get(absolute.toLowerCase());
  requireFormat(entry && !entry.name.endsWith('/'), `missing package part "${absolute}"`);
  return entry;
}

function findWorksheet(source, zip, sheetName) {
  const rootRels = [...relationships(source, zip, '').values()];
  const bookPart = relationshipPart(zip, '', only(rootRels.filter(rel => officeRelationship(rel, 'officeDocument')), 'workbook relationship'));
  const workbook = xmlTree(partXml(source, bookPart), bookPart.name);
  requireFormat(workbook.local === 'workbook' && SPREADSHEET.includes(workbook.uri), 'invalid workbook XML');
  const sheets = only(children(workbook, 'sheets'), 'workbook sheets element');
  const sheet = only(children(sheets, 'sheet').filter(node => attr(node, 'name') === sheetName), `worksheet named "${sheetName}"`);
  const id = only(Object.values(sheet.attributes).filter(attribute => attribute.local === 'id' &&
    OFFICE_RELS.includes(attribute.uri)), 'worksheet relationship ID').value;
  const rel = relationships(source, zip, bookPart.name).get(id);
  requireFormat(rel && officeRelationship(rel, 'worksheet'), `invalid relationship for worksheet "${sheetName}"`);
  const signed = rootRels.some(root => attr(root, 'Type') === `${PACKAGE_RELS}/digital-signature/origin`) ||
    [...zip.entries.keys()].some(name => name.startsWith('_xmlsignatures/'));
  return { part: relationshipPart(zip, bookPart, rel), signed };
}

function cellAddress(ref) {
  requireFormat(/^[A-Z]{1,3}[1-9][0-9]{0,6}$/.test(ref ?? ''), `invalid cell reference "${ref}"`);
  const address = utils.decode_cell(ref);
  requireFormat(address.c <= 16383 && address.r <= 1048575, `out-of-range cell reference "${ref}"`);
  return address;
}

function cellRange(ref) {
  const [start, end = start, ...extra] = (ref ?? '').split(':');
  const s = cellAddress(start);
  const e = cellAddress(end);
  requireFormat(!extra.length && s.c <= e.c && s.r <= e.r, `invalid worksheet range "${ref}"`);
  return { s, e };
}

function elementName(node, local) {
  return node.prefix ? `${node.prefix}:${local}` : local;
}

function openingWithAttribute(xml, node, name, value) {
  const open = xml.slice(node.start, node.openEnd);
  const attributes = /\s+([^\s=]+)\s*=\s*(["'])(.*?)\2/gs;
  for (const match of open.matchAll(attributes)) {
    if (match[1] !== name) continue;
    const end = match.index + match[0].length - 1;
    return open.slice(0, end - match[3].length) + value + open.slice(end);
  }
  const end = open.length - (node.isSelfClosing ? 2 : 1);
  return `${open.slice(0, end)} ${name}="${value}"${open.slice(end)}`;
}

function inlineValue(node, value) {
  const escape = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '\r': '&#13;' };
  const text = value.replace(/_x[0-9a-fA-F]{4}_/g, word => `_x005F_${word.slice(1)}`).replace(/[&<>\r]/g, char => escape[char]);
  const is = elementName(node, 'is');
  const t = elementName(node, 't');
  return `<${is}><${t} xml:space="preserve">${text}</${t}></${is}>`;
}

function worksheetRows(data) {
  const rows = new Map();
  const formulaRanges = [];
  let previous = 0;
  let lastColumn = -1;
  for (const row of data.children) {
    requireFormat(row.local === 'row' && row.uri === data.uri, 'unsupported sheetData child');
    const rawNumber = attr(row, 'r');
    const number = rawNumber === undefined ? previous + 1 : Number(rawNumber);
    requireFormat((rawNumber === undefined || /^[0-9]+$/.test(rawNumber)) &&
      number > previous && number <= 1048576, 'invalid or unsorted worksheet row');
    const cells = new Map();
    let prior = -1;
    let extension;
    for (const cell of row.children) {
      requireFormat(!extension && cell.uri === row.uri && (cell.local === 'c' || cell.local === 'extLst'), 'unsupported worksheet row child');
      if (cell.local === 'extLst') {
        extension = cell;
        continue;
      }
      const ref = attr(cell, 'r');
      const address = ref === undefined ? { r: number - 1, c: prior + 1 } : cellAddress(ref);
      requireFormat(address.r === number - 1 && address.c > prior && address.c <= 16383, 'invalid or unsorted worksheet cell');
      const formulas = children(cell, 'f');
      for (const formula of formulas) {
        const range = attr(formula, 'ref');
        if (range !== undefined) formulaRanges.push(cellRange(range));
      }
      cells.set(address.c, cell);
      prior = address.c;
    }
    lastColumn = Math.max(lastColumn, prior);
    rows.set(number, { row, cells, extension });
    previous = number;
  }
  return { rows, lastColumn, formulaRanges };
}

function writeCell(xml, edits, row, cell, column, ref, value) {
  const inline = inlineValue(cell ?? row.row, value);
  if (!cell) {
    const next = [...row.cells].find(([col]) => col > column)?.[1];
    requireFormat(!next || attr(next, 'r') !== undefined, `inserting ${ref} would shift an implicit cell reference`);
    const at = next?.start ?? row.extension?.start ?? row.row.closeStart;
    const c = elementName(row.row, 'c');
    edits.push({ start: at, end: at, text: `<${c} r="${ref}" t="inlineStr">${inline}</${c}>` });
    return;
  }
  const open = openingWithAttribute(xml, cell, 't', 'inlineStr');
  if (cell.isSelfClosing) {
    edits.push({ start: cell.start, end: cell.end, text: `${open.slice(0, -2)}>${inline}</${cell.name}>` });
    return;
  }
  const values = cell.children.filter(node => node.uri === cell.uri && ['v', 'is'].includes(node.local));
  requireFormat(values.length <= 1, `invalid status cell ${ref}`);
  const valueNode = values[0];
  const at = valueNode?.start ?? cell.children[0]?.start ?? cell.closeStart;
  edits.push({ start: cell.start, end: cell.openEnd, text: open });
  edits.push({ start: at, end: valueNode?.end ?? at, text: inline });
}

function applyEdits(xml, edits) {
  const parts = [];
  let offset = 0;
  for (const { start, end, text } of edits.sort((a, b) => a.start - b.start)) {
    requireFormat(start >= offset, 'overlapping worksheet XML edits');
    parts.push(xml.slice(offset, start), text);
    offset = end;
  }
  parts.push(xml.slice(offset));
  return parts.join('');
}

function sourceStatusBuffer(source, { sheetName, sheet, statusColumn }, outcomes) {
  if (!outcomes.length) return source;
  requireFormat(Number.isInteger(statusColumn) && statusColumn >= 0 && statusColumn <= 16383, 'invalid status column');
  const zip = readZip(source);
  const { part, signed } = findWorksheet(source, zip, sheetName);
  const xml = partXml(source, part);
  const root = xmlTree(xml, part.name);
  requireFormat(root.local === 'worksheet' && SPREADSHEET.includes(root.uri), 'invalid worksheet XML');
  const data = only(children(root, 'sheetData'), 'sheetData element');
  const { rows, lastColumn, formulaRanges } = worksheetRows(data);
  const merged = children(root, 'mergeCells').flatMap(node => children(node, 'mergeCell').map(merge => cellRange(attr(merge, 'ref'))));
  const dimensionNodes = children(root, 'dimension');
  requireFormat(dimensionNodes.length <= 1, 'duplicate worksheet dimensions');
  const dimension = dimensionNodes[0];
  const bounds = dimension && cellRange(attr(dimension, 'ref'));
  const column = utils.encode_col(statusColumn);
  const headerRef = `${column}1`;
  const header = rows.get(1)?.cells.get(statusColumn);
  const hasHeader = String(sheet[headerRef]?.v ?? '').trim() === STATUS_HEADER;
  if (hasHeader) {
    requireFormat(header && !sheet[headerRef]?.f && !children(header, 'f').length, `formula or missing status header ${headerRef}`);
  } else {
    requireFormat(statusColumn > Math.max(lastColumn, bounds?.e.c ?? -1), 'status column would overlap the existing worksheet');
  }

  const targets = new Map(hasHeader ? [] : [[1, STATUS_HEADER]]);
  for (const [number, value] of outcomes) {
    requireFormat(Number.isInteger(number) && number >= 2 && !targets.has(number), `invalid or duplicate status row ${number}`);
    requireFormat(typeof value === 'string' && value.length > 0 && value.length <= 32767 &&
      /^[\t\n\r\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]+$/u.test(value), 'invalid status text');
    targets.set(number, value);
  }
  const edits = [];
  let widen = false;
  for (const [number, value] of targets) {
    const ref = `${column}${number}`;
    const row = rows.get(number);
    requireFormat(row && !row.row.isSelfClosing, `missing data row ${number}`);
    const cell = row.cells.get(statusColumn);
    if (cell && sheet[ref]?.v === value) continue;
    const inside = range => range.s.r < number && number <= range.e.r + 1 &&
      range.s.c <= statusColumn && statusColumn <= range.e.c;
    requireFormat(!merged.some(inside), `status cell ${ref} is merged`);
    requireFormat(!formulaRanges.some(inside) && sheet[ref]?.f === undefined && sheet[ref]?.F === undefined &&
      (!cell || (!children(cell, 'f').length && attr(cell, 'cm') === undefined && attr(cell, 'vm') === undefined)),
    `status cell ${ref} contains a formula or cell metadata`);
    writeCell(xml, edits, row, cell, statusColumn, ref, value);
    if (bounds && !inside(bounds)) {
      bounds.s.r = Math.min(bounds.s.r, number - 1);
      bounds.s.c = Math.min(bounds.s.c, statusColumn);
      bounds.e.r = Math.max(bounds.e.r, number - 1);
      bounds.e.c = Math.max(bounds.e.c, statusColumn);
      widen = true;
    }
  }
  if (!edits.length) return source;
  requireFormat(!signed, 'the package has a digital signature');
  if (widen) edits.push({
    start: dimension.start,
    end: dimension.openEnd,
    text: openingWithAttribute(xml, dimension, 'ref', utils.encode_range(bounds)),
  });
  return replacePart(source, zip, part, Buffer.from(applyEdits(xml, edits)));
}

module.exports = { STATUS_HEADER, sourceStatusBuffer };
