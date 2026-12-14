const fs = require('node:fs');
const path = require('node:path');
const { createHash, randomUUID } = require('node:crypto');
const { utils } = require('xlsx');
const { writeNew } = require('./settings');
const { STATUS_HEADER, sourceStatusBuffer } = require('./source-workbook');

function fingerprint(bytes) {
  return createHash('sha256').update(bytes).digest('hex');
}

// Every version a run writes is recorded beside its journal, so resume accepts it.
function sourceVersion(run, digest) {
  return path.join(path.dirname(run.file), `source-${digest}.sha256`);
}

function matchesRunWorkbook(run, workbook) {
  return run.meta.fingerprint === workbook.fingerprint ||
    fs.existsSync(sourceVersion(run, workbook.fingerprint));
}

function readUnchanged(file, digest) {
  const bytes = fs.readFileSync(file);
  if (fingerprint(bytes) !== digest) throw new Error('The source workbook changed during this run.');
  return bytes;
}

// The source workbook as this run last loaded or wrote it: its bytes, their
// fingerprint and the status cells. Each write refuses a file someone else
// changed, then moves this state to the version it wrote.
function openSourceWriter(workbook, file) {
  const { sheetName, statusColumn } = workbook;
  const column = utils.encode_col(statusColumn);
  const sheet = { ...workbook.sheet };
  let digest = workbook.fingerprint;
  let bytes = readUnchanged(file, digest);
  let wrote = false;

  function write(run, outcomes) {
    const changed = outcomes.filter(([row, status]) => status !== 'not attempted' && sheet[`${column}${row}`]?.v !== status);
    if (!changed.length) return;
    const updated = sourceStatusBuffer(bytes, { sheetName, sheet, statusColumn }, changed);
    if (updated === bytes) return;

    const next = fingerprint(updated);
    const temp = `${file}.${randomUUID()}.tmp`;
    const permissions = fs.statSync(file).mode & 0o777;
    try {
      readUnchanged(file, digest);
      fs.writeFileSync(temp, updated, { flag: 'wx', mode: 0o600, flush: true });
      fs.chmodSync(temp, permissions);
      const version = sourceVersion(run, next);
      if (!fs.existsSync(version)) writeNew(version, next + '\n');
      readUnchanged(file, digest);
      fs.renameSync(temp, file);
    } finally {
      fs.rmSync(temp, { force: true });
    }
    bytes = updated;
    digest = next;
    sheet[`${column}1`] = { t: 's', v: STATUS_HEADER };
    for (const [row, status] of changed) sheet[`${column}${row}`] = { t: 's', v: status };
    wrote = true;
  }

  return { write, wrote: () => wrote };
}

module.exports = { matchesRunWorkbook, openSourceWriter };
