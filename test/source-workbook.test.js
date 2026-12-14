const assert = require('node:assert/strict');
const test = require('node:test');
const XLSX = require('xlsx');
const { sourceStatusBuffer } = require('../lib/source-workbook');

const sheetName = 'Contacts & sales';
const sheetPart = 'xl/worksheets/contact-list.xml';
const statusHeader = 'WhatsApp Add Status';
const rowExtension = '<extLst><ext uri="urn:row-example"><other:row xmlns:other="urn:other"/></ext></extLst>';
const sheetExtension = '<extLst><ext uri="urn:sheet-example"><other:x xmlns:other="urn:other" other:v=\'&amp;&#x41;\'/></ext></extLst>';

function members(buffer) {
  const { FullPaths, FileIndex } = XLSX.CFB.read(buffer, { type: 'buffer' });
  return new Map(FullPaths.flatMap((name, index) => {
    const entry = FileIndex[index];
    const part = name.slice(FullPaths[0].length);
    return entry.type === 2 && part !== '\u0001Sh33tJ5' ? [[part, Buffer.from(entry.content)]] : [];
  }));
}

function fixture({ existing = true, compression = true, edit = xml => xml, signed = false } = {}) {
  const input = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(input, XLSX.utils.aoa_to_sheet([['Other sheet'], ['Do not change']]), 'Other');
  XLSX.utils.book_append_sheet(input, XLSX.utils.aoa_to_sheet([
    ['Phone', 'Name', existing ? statusHeader : 'Tag', 'Formula'],
    ['100', 'Ada'],
    ['200', 'Chris', 'keep'],
    [],
    ['500', 'Max', null, { t: 'n', v: 4, f: '2+2', z: '0.00' }],
  ]), sheetName);
  const parts = members(XLSX.write(input, { type: 'buffer', bookSST: true }));
  const generatedPart = 'xl/worksheets/sheet2.xml';
  for (const part of ['[Content_Types].xml', 'xl/_rels/workbook.xml.rels']) {
    parts.set(part, Buffer.from(parts.get(part).toString().replace('worksheets/sheet2.xml', 'worksheets/contact-list.xml')));
  }
  const xml = edit(parts.get(generatedPart).toString()
    .replace('<row r="2">', '<row r="2" customHeight="1" ht="17">')
    .replace('</row><row r="3">', `${existing ? "<c r='C2' s='1'/>" : ''}${rowExtension}</row><row r="3">`)
    .replace('</worksheet>', `${sheetExtension}</worksheet>`));
  parts.delete(generatedPart);
  parts.set(sheetPart, Buffer.from(xml));
  parts.set('customXml/item1.xml', Buffer.from('<custom>untouched</custom>'));
  parts.set('xl/worksheets/_rels/contact-list.xml.rels', Buffer.from(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
  ));
  if (signed) parts.set('_xmlsignatures/origin.sigs', Buffer.from('signature marker'));

  const zip = XLSX.CFB.utils.cfb_new();
  for (const [name, data] of parts) XLSX.CFB.utils.cfb_add(zip, name, data);
  const source = XLSX.CFB.write(zip, { type: 'buffer', fileType: 'zip', compression });
  const wb = XLSX.read(source, { type: 'buffer' });
  return { source, xml, workbook: { sheetName, sheet: wb.Sheets[sheetName], statusColumn: existing ? 2 : 4, wb } };
}

function changedSheet(source, output) {
  const before = members(source);
  const after = members(output);
  assert.deepEqual([...after.keys()], [...before.keys()]);
  const different = [...before.keys()].filter(name => !before.get(name).equals(after.get(name)));
  assert.deepEqual(different, [sheetPart]);
  return after.get(sheetPart).toString();
}

for (const compression of [false, true]) {
  test(`writes physical rows and preserves all unrelated package content (compression: ${compression})`, () => {
    const { source, xml, workbook } = fixture({ compression });
    const output = sourceStatusBuffer(source, workbook, [[2, ' added & <checked> 🙂 '], [5, 'not added']]);
    const expected = xml
      .replace("<c r='C2' s='1'/>", "<c r='C2' s='1' t=\"inlineStr\"><is><t xml:space=\"preserve\"> added &amp; &lt;checked&gt; 🙂 </t></is></c>")
      .replace('<c r="D5"', '<c r="C5" t="inlineStr"><is><t xml:space="preserve">not added</t></is></c><c r="D5"');
    assert.equal(changedSheet(source, output), expected);
    const wb = XLSX.read(output, { type: 'buffer' });
    assert.equal(wb.Sheets[sheetName].C1.v, statusHeader);
    assert.equal(wb.Sheets[sheetName].C2.v, ' added & <checked> 🙂 ');
    assert.equal(wb.Sheets[sheetName].C3.v, 'keep');
    assert.equal(wb.Sheets[sheetName].C4, undefined);
    assert.equal(wb.Sheets[sheetName].C5.v, 'not added');
    assert.equal(wb.Sheets[sheetName].D5.f, '2+2');
    assert.strictEqual(sourceStatusBuffer(output, { ...workbook, sheet: wb.Sheets[sheetName], wb },
      [[2, ' added & <checked> 🙂 '], [5, 'not added']]), output);
  });
}

test('appends a status column after the used range and before the row extension', () => {
  const { source, xml, workbook } = fixture({ existing: false });
  assert.strictEqual(sourceStatusBuffer(source, workbook, []), source);
  const output = sourceStatusBuffer(source, workbook, [[2, '_x2040_']]);
  assert.equal(changedSheet(source, output), xml
    .replace('<dimension ref="A1:D5"/>', '<dimension ref="A1:E5"/>')
    .replace('</row><row r="2"', `<c r="E1" t="inlineStr"><is><t xml:space="preserve">${statusHeader}</t></is></c></row><row r="2"`)
    .replace(rowExtension, `<c r="E2" t="inlineStr"><is><t xml:space="preserve">_x005F_x2040_</t></is></c>${rowExtension}`));
  const wb = XLSX.read(output, { type: 'buffer' });
  assert.equal(wb.Sheets[sheetName].E1.v, statusHeader);
  assert.equal(wb.Sheets[sheetName].E2.v, '_x2040_');
  assert.equal(wb.Sheets[sheetName].E3, undefined);
  assert.equal(wb.Sheets[sheetName].E5, undefined);
});

test('replaces a previous shared-string status without rewriting the shared strings', () => {
  const { source, xml, workbook } = fixture();
  const output = sourceStatusBuffer(source, workbook, [[3, 'added']]);
  assert.equal(changedSheet(source, output), xml.replace(
    /<c r="C3" t="s"><v>\d+<\/v><\/c>/,
    '<c r="C3" t="inlineStr"><is><t xml:space="preserve">added</t></is></c>',
  ));
  assert.equal(XLSX.read(output, { type: 'buffer' }).Sheets[sheetName].C3.v, 'added');
});

test('refuses to overwrite a merged cell, formula range, or formula header', () => {
  const withMerge = fixture({
    edit: xml => xml.replace('</sheetData>', '</sheetData><mergeCells><mergeCell ref="B2:C2"/></mergeCells>'),
  });
  assert.throws(() => sourceStatusBuffer(withMerge.source, withMerge.workbook, [[2, 'added']]), /C2 is merged/);

  const withArrayFormula = fixture({
    edit: xml => xml.replace('<f>2+2</f>', '<f t="array" ref="D5:D5">2+2</f>')
      .replace("<c r='C2' s='1'/>", '<c r="C2"><f t="array" ref="C2:C3">3+3</f><v>6</v></c>'),
  });
  assert.throws(() => sourceStatusBuffer(withArrayFormula.source, withArrayFormula.workbook, [[3, 'added']]), /C3 contains a formula/);

  const withFormulaHeader = fixture({
    edit: xml => xml.replace('<c r="C1" t="s"><v>', '<c r="C1" t="s"><f>""</f><v>'),
  });
  assert.throws(() => sourceStatusBuffer(withFormulaHeader.source, withFormulaHeader.workbook, [[2, 'added']]), /formula or missing status header C1/);
});

test('rejects edits to signed workbooks and malformed worksheet XML', () => {
  const signed = fixture({ signed: true });
  assert.strictEqual(sourceStatusBuffer(signed.source, signed.workbook, [[3, 'keep']]), signed.source);
  assert.throws(() => sourceStatusBuffer(signed.source, signed.workbook, [[2, 'added']]), /digital signature/);

  const malformed = fixture({ edit: xml => xml.replace('</worksheet>', '</different>') });
  assert.throws(() => sourceStatusBuffer(malformed.source, malformed.workbook, [[2, 'added']]), /unexpected close tag/);
});
