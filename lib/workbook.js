const fs = require('node:fs');
const path = require('node:path');
const { createHash } = require('node:crypto');
const XLSX = require('xlsx');

const STATUS_COLUMN = 'WhatsApp Add Status';
const COUNTRY_CODES = {
  malaysia: '60', my: '60', singapore: '65', sg: '65', china: '86', cn: '86',
  usa: '1', us: '1', america: '1', uk: '44', gb: '44', unitedkingdom: '44', england: '44',
  thailand: '66', th: '66', hongkong: '852', hk: '852', taiwan: '886', tw: '886',
  vietnam: '84', vn: '84',
};

function countryCode(value) {
  const text = String(value ?? '').trim();
  const code = text.match(/^(?:\+|00)?([1-9]\d{0,2})$/)?.[1];
  return code || COUNTRY_CODES[text.toLowerCase().replace(/[\s.-]/g, '')];
}

function normalizePhone(value, code) {
  const text = String(value ?? '').trim();
  if (!/^\+?[\d().\s-]+$/.test(text)) return null;
  const digits = text.replace(/\D/g, '');
  let number;
  if (text.startsWith('+')) number = digits;
  else if (digits.startsWith('00')) number = digits.slice(2);
  else if (code && digits.startsWith('0')) number = code + digits.slice(1);
  else if (code) number = digits.startsWith(code) ? digits : code + digits;
  return /^[1-9]\d{7,14}$/.test(number ?? '') ? number : null;
}

function readWorkbook(filePath) {
  if (path.extname(filePath).toLowerCase() !== '.xlsx') throw new Error('Choose an .xlsx workbook.');
  const source = fs.readFileSync(filePath);
  const wb = XLSX.read(source, {
    type: 'buffer', cellStyles: true, cellFormula: true, cellNF: true, bookFiles: true,
  });
  if (!wb.SheetNames.length) throw new Error('The workbook has no sheets.');
  return { filePath, wb, fingerprint: createHash('sha256').update(source).digest('hex') };
}

function sheetHeaders(workbook, sheetName) {
  const ws = workbook.wb.Sheets[sheetName];
  if (!Object.hasOwn(workbook.wb.Sheets, sheetName)) throw new Error(`Sheet "${sheetName}" was not found.`);
  if (!ws['!ref']) throw new Error(`Sheet "${sheetName}" is empty.`);
  const lastColumn = XLSX.utils.decode_range(ws['!ref']).e.c;
  const headers = [];
  for (let c = 0; c <= lastColumn; c++) {
    const name = String(ws[XLSX.utils.encode_cell({ r: 0, c })]?.v ?? '').trim();
    if (name) headers.push({ name, column: c });
  }
  if (!headers.length) throw new Error(`Sheet "${sheetName}" needs headers in row 1.`);
  return headers;
}

function mappedColumn(headers, label, name, required) {
  const matches = name ? headers.filter(header => header.name === name.trim()) : [];
  if (!matches.length && !required) return undefined;
  if (matches.length !== 1) {
    throw new Error(`${label} column "${name ?? ''}" ${matches.length ? 'matches more than one header' : 'was not found'}.`);
  }
  return matches[0].column;
}

function phoneValue(cell) {
  if (!cell) return null;
  if (isFormula(cell)) return 'formula';
  if (cell.t !== 'n') return cell.v;
  if (!Number.isSafeInteger(cell.v) || cell.v < 0) return 'invalid number';
  if (typeof cell.w === 'string' && /^[+\d().\s-]+$/.test(cell.w) &&
      cell.w.replace(/\D/g, '').replace(/^0+/, '') === String(cell.v)) return cell.w;
  return cell.v;
}

function isFormula(cell) {
  return cell?.f !== undefined || cell?.F !== undefined;
}

function hasConsent(cell) {
  if (isFormula(cell)) return false;
  const value = cell?.v;
  return value === true || value === 1 || ['yes', 'true', '1'].includes(String(value ?? '').trim().toLowerCase());
}

function loadRows(workbook, settings) {
  const sheetName = settings.sheetName || workbook.wb.SheetNames[0];
  const headers = sheetHeaders(workbook, sheetName);
  const columns = {
    phone: mappedColumn(headers, 'Phone', settings.phoneColumn, true),
    name: mappedColumn(headers, 'Name', settings.nameColumn, true),
    add: mappedColumn(headers, 'Add consent', settings.addConsentColumn, false),
    invite: mappedColumn(headers, 'Invite consent', settings.inviteConsentColumn, false),
    status: mappedColumn(headers, 'Status', STATUS_COLUMN, false),
  };
  if (new Set(Object.values(columns).filter(column => column !== undefined)).size !==
      Object.values(columns).filter(column => column !== undefined).length) {
    throw new Error('Choose a different column for each field.');
  }
  const sheet = workbook.wb.Sheets[sheetName];
  const byRow = new Map();
  for (const address of Object.keys(sheet)) {
    if (address.startsWith('!')) continue;
    const cell = sheet[address];
    if ((!cell.f && (cell.v == null || cell.v === '')) || cell.t === 'z') continue;
    const { r, c } = XLSX.utils.decode_cell(address);
    if (r === 0 || c === columns.status) continue;
    let row = byRow.get(r + 1);
    if (!row) {
      row = {};
      byRow.set(r + 1, row);
    }
    row[c] = cell;
  }
  const rows = [];
  const seen = new Set();
  let consentFormulas = 0;
  const code = countryCode(settings.defaultCountryCode);
  if (settings.defaultCountryCode && !code) throw new Error('Set a valid default country code.');
  for (const [number, cells] of [...byRow].sort(([a], [b]) => a - b)) {
    const raw = phoneValue(cells[columns.phone]);
    const phone = normalizePhone(raw, code);
    const kind = !String(raw ?? '').trim() ? 'missing' : !phone ? 'invalid' : seen.has(phone) ? 'duplicate' : 'eligible';
    if (kind === 'eligible') seen.add(phone);
    const add = cells[columns.add];
    const invite = cells[columns.invite];
    consentFormulas += [add, invite].filter(isFormula).length;
    rows.push({
      number, kind, phone,
      name: String(cells[columns.name]?.v ?? '').trim(),
      consent: { add: hasConsent(add), invite: hasConsent(invite) },
    });
  }
  const statusColumn = columns.status ?? (XLSX.utils.decode_range(sheet['!ref']).e.c + 1);
  if (statusColumn > 16383) throw new Error(`Sheet "${sheetName}" has no room for a results column.`);
  return { ...workbook, sheetName, sheet, rows, statusColumn, columns, consentFormulas };
}

function exportLimitations(workbook) {
  const unsupported = (workbook.wb.keys ?? []).filter(file =>
    /^xl\/(?:drawings|charts|tables|pivot[^/]*|embeddings|activeX|externalLinks|slicers|threadedComments)\//i.test(file) ||
    /^customXml\//i.test(file) || /^xl\/vbaProject\.bin$/i.test(file));
  return unsupported.length ? 'The results copy may omit Excel objects such as tables, charts, drawings, or custom data.' : null;
}

function resultsBuffer(workbook, outcomes) {
  const { sheetName, statusColumn } = workbook;
  const sheet = { ...workbook.sheet };
  XLSX.utils.sheet_add_aoa(sheet, [[STATUS_COLUMN]], { origin: { r: 0, c: statusColumn } });
  for (const [row, status] of outcomes) {
    XLSX.utils.sheet_add_aoa(sheet, [[status]], { origin: { r: row - 1, c: statusColumn } });
  }
  const wb = { ...workbook.wb, Sheets: { ...workbook.wb.Sheets, [sheetName]: sheet } };
  return XLSX.write(wb, { type: 'buffer', bookType: 'xlsx', cellStyles: true });
}

module.exports = { countryCode, exportLimitations, loadRows, readWorkbook, resultsBuffer, sheetHeaders };
