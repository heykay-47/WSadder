const fs = require('node:fs');
const path = require('node:path');
const { createHash, randomUUID } = require('node:crypto');
const { writeNew } = require('./settings');

const RUN_ID = /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/;

function recordPath(home, id) {
  if (!RUN_ID.test(id)) throw new Error('Invalid run ID. Use --history to find a run.');
  return path.join(home, 'runs', id, 'journal.jsonl');
}

function readRun(home, id, { missingOkay = false } = {}) {
  const file = recordPath(home, id);
  let text;
  try {
    text = fs.readFileSync(file, 'utf8');
  } catch (error) {
    if (error.code === 'ENOENT' && missingOkay) return null;
    if (error.code === 'ENOENT') throw new Error(`Run ${id} was not found.`);
    throw error;
  }
  const complete = text.lastIndexOf('\n') + 1;
  if (!complete) throw new Error(`Run ${id} has an incomplete header.`);
  let records;
  try {
    records = text.slice(0, complete - 1).split('\n').map(line => JSON.parse(line));
  } catch {
    throw new Error(`Run ${id} has a damaged journal.`);
  }
  const [meta, ...events] = records;
  if (meta.version !== 1 || meta.id !== id) throw new Error(`Run ${id} has an unsupported journal.`);
  const completeBytes = complete < text.length ? Buffer.byteLength(text.slice(0, complete)) : null;
  return { meta, events, file, completeBytes };
}

function listRuns(home) {
  const directory = path.join(home, 'runs');
  if (!fs.existsSync(directory)) return [];
  return fs.readdirSync(directory, { withFileTypes: true })
    .filter(entry => entry.isDirectory() && RUN_ID.test(entry.name))
    .map(entry => readRun(home, entry.name, { missingOkay: true }))
    .filter(Boolean)
    .sort((a, b) => b.meta.startedAt.localeCompare(a.meta.startedAt));
}

function createRun(home, details) {
  const id = randomUUID();
  const meta = { ...details, version: 1, id, startedAt: new Date().toISOString() };
  const file = recordPath(home, id);
  writeNew(file, JSON.stringify(meta) + '\n');
  return readRun(home, id);
}

function journal(run) {
  if (run.completeBytes !== null) fs.truncateSync(run.file, run.completeBytes);
  const fd = fs.openSync(run.file, 'a');
  return {
    append(event) {
      const bytes = Buffer.from(JSON.stringify(event) + '\n');
      let offset = 0;
      while (offset < bytes.length) {
        offset += fs.writeSync(fd, bytes, offset, bytes.length - offset);
      }
      fs.fsyncSync(fd);
      run.events.push(event);
    },
    close() {
      fs.closeSync(fd);
    },
  };
}

function alive(pid) {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    if (error.code === 'ESRCH') return false;
    throw error;
  }
}

async function withActiveLock(home, target, busyMessage, work) {
  const key = createHash('sha256').update(target).digest('hex');
  const directory = path.join(home, 'active', key);
  fs.mkdirSync(directory, { recursive: true, mode: 0o700 });
  const name = `${process.pid}-${randomUUID()}`;
  const file = path.join(directory, name);
  fs.writeFileSync(file, '', { flag: 'wx', mode: 0o600 });
  try {
    const busy = fs.readdirSync(directory).some(candidate => {
      const pid = Number(candidate.match(/^([1-9]\d*)-[\da-f-]+$/)?.[1]);
      return candidate !== name && pid && alive(pid);
    });
    if (busy) throw new Error(busyMessage);
    return await work();
  } finally {
    fs.rmSync(file);
  }
}

function forAccount(home, accountId, work) {
  return withActiveLock(home, accountId, 'Another live run is active for this WhatsApp account.', work);
}

function forWorkbook(home, file, work) {
  return withActiveLock(home, `workbook:${file}`, 'Another live run is active for this workbook.', work);
}

function rowProgress(events) {
  const rows = new Map();
  for (const event of events) {
    const { row } = event;
    const state = rows.get(row) ?? {};
    if (event.kind === 'intent') state[event.action] = { uncertain: true };
    if (event.kind === 'response') state[event.action] = event;
    if (event.kind === 'result') state.result = event;
    rows.set(row, state);
  }
  return rows;
}

function reachableOutcome(state) {
  if (state.result) return state.result;
  if (state.add?.uncertain || state.invite?.uncertain) {
    return { status: 'needs review', reason: 'WhatsApp outcome unknown' };
  }
  if (state.invite) return state.invite;
  if (state.add && state.add.status !== 'invite eligible') return state.add;
  return null;
}

function runReport(run) {
  const progress = rowProgress(run.events);
  const rows = run.meta.rows.map(({ number, kind }) => {
    const state = progress.get(number) || {};
    const outcome = reachableOutcome(state);
    return {
      row: number,
      status: outcome?.status ?? (kind === 'eligible' ? 'not attempted' : kind),
      ...(outcome?.reason ? { reason: outcome.reason } : {}),
    };
  });
  const counts = {};
  for (const { status } of rows) counts[status] = (counts[status] || 0) + 1;
  return { rows, counts };
}

const SETTLED = new Set(['added', 'invited', 'already in group', 'needs review']);

// Contacts an earlier run for this account and group already settled or left
// uncertain. A later run must skip them instead of contacting them again.
function priorOutcomes(runs, accountId, groupId) {
  const settled = new Map();
  for (const { meta, events } of runs) {
    if (meta.accountId !== accountId || meta.groupId !== groupId) continue;
    const contacts = new Map(events.filter(event => event.kind === 'intent').map(event => [event.row, event.contact]));
    for (const [row, state] of rowProgress(events)) {
      const status = reachableOutcome(state)?.status;
      const contact = contacts.get(row);
      if (contact && SETTLED.has(status) && !settled.has(contact)) settled.set(contact, { status, runId: meta.id });
    }
  }
  return settled;
}

function contactKey(phone) {
  return createHash('sha256').update(phone).digest('hex');
}

module.exports = { contactKey, createRun, forAccount, forWorkbook, journal, priorOutcomes, listRuns, readRun, reachableOutcome, rowProgress, runReport };
