const fs = require('node:fs');
const path = require('node:path');
const { createHash, randomUUID } = require('node:crypto');
const { writeNew } = require('./settings');
const { sourceStatusBuffer } = require('./source-workbook');

function fingerprint(bytes) {
  return createHash('sha256').update(bytes).digest('hex');
}

function sourceVersion(run, digest) {
  return path.join(path.dirname(run.file), `source-${digest}.sha256`);
}

function matchesRunWorkbook(run, workbook) {
  return run.meta.fingerprint === workbook.fingerprint ||
    fs.existsSync(sourceVersion(run, workbook.fingerprint));
}

function readCurrentSource(workbook, file) {
  const bytes = fs.readFileSync(file);
  if (fingerprint(bytes) !== workbook.fingerprint) {
    throw new Error('The source workbook changed during this run.');
  }
  return bytes;
}

function writeSourceStatuses(run, workbook, rows) {
  const outcomes = rows.filter(({ status }) => status !== 'not attempted').map(({ row, status }) => [row, status]);
  if (!outcomes.length) return false;

  const file = fs.realpathSync(workbook.filePath);
  const source = readCurrentSource(workbook, file);
  const updated = sourceStatusBuffer(source, workbook, outcomes);
  if (updated === source) return false;

  const temp = `${file}.${randomUUID()}.tmp`;
  const permissions = fs.statSync(file).mode & 0o777;
  try {
    fs.writeFileSync(temp, updated, { flag: 'wx', mode: 0o600, flush: true });
    fs.chmodSync(temp, permissions);
    const digest = fingerprint(updated);
    const version = sourceVersion(run, digest);
    if (!fs.existsSync(version)) writeNew(version, digest + '\n');
    readCurrentSource(workbook, file);
    fs.renameSync(temp, file);
  } finally {
    fs.rmSync(temp, { force: true });
  }
  return true;
}

module.exports = { matchesRunWorkbook, readCurrentSource, writeSourceStatuses };
