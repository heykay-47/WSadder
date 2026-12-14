const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { spawn, spawnSync } = require('node:child_process');
const { once } = require('node:events');
const { PassThrough, Writable } = require('node:stream');
const { test } = require('node:test');
const XLSX = require('xlsx');
const { runCLI } = require('../index');

const entry = path.join(__dirname, '..', 'index.js');
const fakeEntry = path.join(__dirname, '..', 'fixtures', 'fake-cli.cjs');
const columns = ['Name', 'Phone', 'Allow WhatsApp Add', 'Allow WhatsApp Invite', 'WhatsApp Add Status'];

function fixture(t, rows) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'wsadder-test-'));
  t.after(() => fs.rmSync(root, { recursive: true, force: true }));
  const settings = {
    excelFile: 'input.xlsx', phoneColumn: 'Phone', nameColumn: 'Name',
    defaultCountryCode: '1', groupId: 'test-group@g.us', groupName: 'Example group',
    eventName: 'Fixture event', eventDate: '2026-12-02', delayMsBetweenAdds: 0,
  };
  fs.writeFileSync(path.join(root, 'config.json'), JSON.stringify(settings));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([columns, ...rows]), 'Registrations');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
    ['Original', 'Alternate phone', 'Invite OK'],
    ['Keep me', '+12025550190', true],
  ]), 'Other');
  wb.Sheets.Other.A3 = { f: '1+1', t: 'n', v: 2 };
  wb.Sheets.Other['!ref'] = 'A1:C3';
  XLSX.writeFile(wb, path.join(root, settings.excelFile));
  return root;
}

function cli(root, ...args) {
  return invoke(root, entry, {}, args);
}

function fakeCLI(root, answers, scenario, ...args) {
  return invoke(root, fakeEntry, {
    FIXTURE_ANSWERS: JSON.stringify(answers),
    FIXTURE_SCENARIO: JSON.stringify(scenario),
  }, args);
}

function invoke(root, command, env, args) {
  return spawnSync(process.execPath, [command, ...args], {
    cwd: root, encoding: 'utf8', timeout: 10_000,
    env: { ...process.env, WSADDER_HOME: path.join(root, '.wsadder'), ...env },
  });
}

function providerCalls(root) {
  const log = path.join(root, 'provider.jsonl');
  return fs.existsSync(log) ? fs.readFileSync(log, 'utf8').trim().split('\n').map(line => JSON.parse(line)) : [];
}

test('preview counts valid, invalid and duplicate phones without changing local files', (t) => {
  const root = fixture(t, [
    ['One', '+1 202 555 0101', true, false, 'added'],
    [],
    ['Two', '2025550102', 'yes', '', 'invited'],
    ['Duplicate', '0012025550101', true],
    ['Invalid', '+1 202 555 XXXX'],
  ]);
  const input = path.join(root, 'input.xlsx');
  const log = path.join(root, 'add_log.json');
  fs.writeFileSync(log, '{"previous":true}');
  const before = fs.readFileSync(input);
  const settings = fs.readFileSync(path.join(root, 'config.json'));
  const result = cli(root, '--preview');
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /Eligible: 2/);
  assert.match(result.stdout, /Invalid phone: 1/);
  assert.match(result.stdout, /Duplicate: 1/);
  assert.match(result.stdout, /row 4/i);
  assert.doesNotMatch(result.stdout, /202555010[12]/);
  assert.deepEqual(fs.readFileSync(input), before);
  assert.deepEqual(fs.readFileSync(path.join(root, 'config.json')), settings);
  assert.equal(fs.readFileSync(log, 'utf8'), '{"previous":true}');
  assert.equal(fs.existsSync(path.join(root, '.wsadder')), false);
  assert.equal(cli(root).status, 0);
});

test('live CLI rejects an invalid mapping before it opens WhatsApp', (t) => {
  const root = fixture(t, [['One', '+12025550101', true]]);
  const config = path.join(root, 'config.json');
  fs.writeFileSync(config, JSON.stringify({
    excelFile: 'input.xlsx', phoneColumn: 'Not a heading', nameColumn: 'Name',
    dryRun: false,
  }));
  const result = cli(root);
  assert.equal(result.status, 1, result.stderr);
  assert.match(result.stderr, /column.*Not a heading/i);
  assert.doesNotMatch(result.stdout, /Starting WhatsApp/i);
});

test('interactive start lists groups without contact consent, while explicit live runs stop', (t) => {
  const root = fixture(t, [['One', '+12025550101', false, false]]);
  const config = path.join(root, 'config.json');
  const workbook = path.join(root, 'input.xlsx');
  fs.writeFileSync(config, JSON.stringify({ ...JSON.parse(fs.readFileSync(config)), dryRun: false }));
  const configBefore = fs.readFileSync(config);
  const workbookBefore = fs.readFileSync(workbook);

  const started = fakeCLI(root, ['YES'], {});
  assert.equal(started.status, 0, started.stderr);
  assert.match(started.stdout, /no valid rows consented/i);
  assert.match(started.stdout, /Example group \[test-group@g\.us\]/);
  assert.doesNotMatch(started.stdout, /Type YES/);

  const live = fakeCLI(root, ['YES'], {}, '--live');
  assert.equal(live.status, 1);
  assert.match(live.stderr, /no valid rows consented/i);
  assert.doesNotMatch(live.stdout, /Example group/);

  const explicitMode = fakeCLI(root, ['YES'], {}, '--mode', 'add');
  assert.equal(explicitMode.status, 1);
  assert.match(explicitMode.stderr, /no valid rows consented/i);

  const noninteractive = cli(root);
  assert.equal(noninteractive.status, 1);
  assert.match(noninteractive.stderr, /no valid rows consented/i);
  assert.doesNotMatch(noninteractive.stdout, /Starting WhatsApp/);

  assert.deepEqual(providerCalls(root), []);
  assert.deepEqual(fs.readFileSync(config), configBefore);
  assert.deepEqual(fs.readFileSync(workbook), workbookBefore);
  assert.equal(fs.existsSync(path.join(root, '.wsadder')), false);
});

test('a changed group ID and cancelled confirmation produce no contact writes', (t) => {
  const root = fixture(t, [['One', '+12025550101', true]]);
  const config = path.join(root, 'config.json');
  const settings = JSON.parse(fs.readFileSync(config));
  fs.writeFileSync(config, JSON.stringify({ ...settings, groupId: 'missing@g.us' }));
  const cancelled = fakeCLI(root, ['2', 'no'], {}, '--live');
  assert.equal(cancelled.status, 0, cancelled.stderr);
  assert.match(cancelled.stdout, /same-name@g\.us/);
  assert.match(cancelled.stdout, /saved group ID could not be verified/i);
  assert.deepEqual(providerCalls(root), []);
  assert.equal(fs.existsSync(path.join(root, '.wsadder')), false);
  const accepted = fakeCLI(root, ['2', 'YES'], {}, '--live');
  assert.equal(accepted.status, 0, accepted.stderr);
  assert.deepEqual(providerCalls(root), [{ kind: 'add', group: 'same-name@g.us', contact: '12025550101@c.us' }]);
});

test('a disconnected session interrupts confirmation without contacting anyone', async (t) => {
  const root = fixture(t, [['One', '+12025550101', true]]);
  const controller = new AbortController();
  const input = new PassThrough();
  let text = '';
  let contacted = false;
  const output = new Writable({
    write(chunk, _encoding, callback) {
      text += chunk.toString();
      if (text.includes('Type YES')) queueMicrotask(() => controller.abort(new Error('WhatsApp connection was lost.')));
      callback();
    },
  });
  const session = {
    signal: controller.signal,
    account: async () => ({ id: '12025559999@c.us' }),
    getGroup: async id => ({ id, name: 'Example', participantIds: [] }),
    assertConnected() { controller.signal.throwIfAborted(); },
    lookup() { contacted = true; },
    close: async () => {},
  };
  await assert.rejects(runCLI(['--live'], {
    baseDir: root, home: path.join(root, '.wsadder'), input, output, interactive: true,
    connect: async () => session,
  }), /WhatsApp connection was lost/);
  assert.equal(contacted, false);
  assert.equal(fs.existsSync(path.join(root, '.wsadder', 'runs')), false);
  input.destroy();
});

test('both workbooks preserve other sheets and write status to the physical row', (t) => {
  const root = fixture(t, [
    ['One', '+12025550101', true, false, 'previous'],
    [],
    ['Two', 2025550102, 'yes'],
    ['Three', '2025550103', false],
  ]);
  const input = path.join(root, 'input.xlsx');
  const run = fakeCLI(root, ['YES'], {}, '--live');
  assert.equal(run.status, 0, run.stderr);
  assert.match(run.stdout, /source workbook was updated as each row finished/i);
  for (const file of [input, run.stdout.match(/Results workbook: (.+)/)[1]]) {
    const output = XLSX.readFile(file);
    assert.equal(output.Sheets.Registrations.E2.v, 'added');
    assert.equal(output.Sheets.Registrations.E3, undefined);
    assert.equal(output.Sheets.Registrations.E4.v, 'added');
    assert.equal(output.Sheets.Registrations.E5.v, 'no consent');
    assert.equal(output.Sheets.Other.A2.v, 'Keep me');
    assert.equal(output.Sheets.Other.A3.f, '1+1');
  }
  assert.deepEqual(providerCalls(root).map(call => call.contact), ['12025550101@c.us', '12025550102@c.us']);
  const updated = fs.readFileSync(input);
  const repeated = fakeCLI(root, ['YES'], {}, '--live');
  assert.equal(repeated.status, 0, repeated.stderr);
  assert.match(repeated.stdout, /Row 2 One \(\*\*\*0101\): added \(Recorded in run /);
  assert.equal(providerCalls(root).length, 2);
  assert.deepEqual(fs.readFileSync(input), updated);
});

test('a stopped run updates recorded rows, preserves prior statuses, and can resume', (t) => {
  const root = fixture(t, [
    ['One', '+12025550101', true, false, 'previous'],
    ['Two', '+12025550102', true, false, 'previous'],
    ['Three', '+12025550103', true, false, 'keep this status'],
  ]);
  const input = path.join(root, 'input.xlsx');
  const stopped = fakeCLI(root, ['YES'], { codes: { '12025550102': 429 } }, '--live');
  assert.equal(stopped.status, 1, stopped.stderr);
  assert.match(stopped.stderr, /rate limit/i);
  const id = stopped.stdout.match(/Run ID: ([a-f\d-]+)/)[1];
  const journal = fs.readFileSync(path.join(root, '.wsadder', 'runs', id, 'journal.jsonl'), 'utf8')
    .trim().split('\n').map(line => JSON.parse(line));
  const stop = journal.find(event => event.kind === 'response' && event.stop);
  assert.equal(stop.code, 429);
  assert.equal(stop.status, 'failed');
  const source = XLSX.readFile(input).Sheets.Registrations;
  const snapshot = XLSX.readFile(stopped.stdout.match(/Results workbook: (.+)/)[1]).Sheets.Registrations;
  assert.equal(source.E2.v, 'added');
  assert.equal(source.E3.v, 'failed');
  assert.equal(source.E4.v, 'keep this status');
  assert.equal(snapshot.E4.v, 'not attempted');

  const resumed = fakeCLI(root, ['YES'], {}, '--resume', id);
  assert.equal(resumed.status, 0, resumed.stderr);
  assert.equal(XLSX.readFile(input).Sheets.Registrations.E4.v, 'added');
  assert.deepEqual(providerCalls(root).map(call => call.contact), ['12025550101@c.us', '12025550102@c.us', '12025550103@c.us']);
});

test('default mode adds, DMs people who cannot be added, logs each row live, and stops on rate limits', (t) => {
  const root = fixture(t, [
    ['One', '+12025550101', true],
    ['Two', '+12025550102', true],
    ['Three', '+12025550103', false, false],
    ['Four', '+12025550104', true],
    ['Five', '+12025550105', true],
  ]);
  const result = fakeCLI(root, ['YES'], {
    codes: { '12025550102': 403, '12025550105': 429 },
  }, '--live');
  assert.equal(result.status, 1);
  assert.match(result.stderr, /rate limit/i);
  assert.match(result.stdout, /Contact actions: direct adds and eligible DM invitations/);
  assert.match(result.stdout, /\[1\/5\] Row 2 One \(\*\*\*0101\): added/);
  assert.match(result.stdout, /Row 3 Two \(\*\*\*0102\): could not be added directly/);
  assert.match(result.stdout, /Row 3 Two \(\*\*\*0102\): invited/);
  assert.match(result.stdout, /Row 4 Three \(\*\*\*0103\): no consent/);
  assert.doesNotMatch(result.stdout, /FakeFixtureLink|1202555010[1-5]/);
  assert.deepEqual(providerCalls(root).map(call => [call.kind, call.contact]), [
    ['add', '12025550101@c.us'],
    ['add', '12025550102@c.us'],
    ['invite-link', undefined],
    ['send', '12025550102@c.us'],
    ['add', '12025550104@c.us'],
    ['add', '12025550105@c.us'],
  ]);
});

test('add mode never sends invites', (t) => {
  const root = fixture(t, [['One', '+12025550101', true, true]]);
  const result = fakeCLI(root, ['YES'], { codes: { '12025550101': 403 } }, '--live', '--mode', 'add');
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /invite not sent: 1/);
  assert.deepEqual(providerCalls(root).map(call => call.kind), ['add']);
});

test('an unrecognized add refusal is recorded and the batch continues without an invite', (t) => {
  const root = fixture(t, [['One', '+12025550101', true, true], ['Two', '+12025550102', true, true]]);
  const result = fakeCLI(root, ['YES'], { codes: { '12025550101': 500 } }, '--live', '--mode', 'fallback');
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /not added: 1/);
  assert.match(result.stdout, /added: 1/);
  assert.deepEqual(providerCalls(root).map(call => [call.kind, call.contact]), [
    ['add', '12025550101@c.us'], ['add', '12025550102@c.us'],
  ]);
  const id = result.stdout.match(/Run ID: ([a-f\d-]+)/)[1];
  assert.equal(cli(root, '--follow-up', id, '--output', 'review.json').status, 0);
  assert.deepEqual(JSON.parse(fs.readFileSync(path.join(root, 'review.json'))).rows, [
    { row: 2, status: 'not added', reason: 'WhatsApp refused the add (code 500)' },
  ]);
});

test('a new run after an edited workbook retries refused contacts and skips settled ones', (t) => {
  const root = fixture(t, [['One', '+12025550101', true], ['Two', '+12025550102', true], ['Three', '+12025550103', true]]);
  const first = fakeCLI(root, ['YES'], { codes: { '12025550102': 500 } }, '--live', '--mode', 'add');
  assert.equal(first.status, 0, first.stderr);
  fs.appendFileSync(path.join(root, 'input.xlsx'), 'edited');
  fs.rmSync(path.join(root, 'provider.jsonl'));
  const second = fakeCLI(root, ['YES'], { codes: { '12025550102': 403 } }, '--live');
  assert.equal(second.status, 0, second.stderr);
  assert.equal(fs.readFileSync(path.join(root, 'input.xlsx')).subarray(-6).toString(), 'edited');
  assert.deepEqual(providerCalls(root).map(call => [call.kind, call.contact]), [
    ['add', '12025550102@c.us'], ['invite-link', undefined], ['send', '12025550102@c.us'],
  ]);
  assert.match(second.stdout, /Row 2 One \(\*\*\*0101\): added \(Recorded in run /);
});

test('an unreadable WhatsApp add reply needs review without stopping the batch', (t) => {
  const root = fixture(t, [['One', '+12025550101', true, true], ['Two', '+12025550102', true, true]]);
  const result = fakeCLI(root, ['YES'], { unparsed: ['12025550101'] }, '--live');
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /Row 2 One \(\*\*\*0101\): needs review \(WSadder could not read the WhatsApp reply \(AddParticipantsResponseSuccess:otherMixin\)\)/);
  assert.deepEqual(providerCalls(root).map(call => call.kind), ['add', 'add']);
});

test('an add with no answer for the contact needs review and stops the batch', (t) => {
  const root = fixture(t, [['One', '+12025550101', true, true], ['Two', '+12025550102', true, true]]);
  const result = fakeCLI(root, ['YES'], { noAnswer: ['12025550101'] }, '--live', '--mode', 'fallback');
  assert.equal(result.status, 1);
  assert.match(result.stdout, /needs review: 1/);
  assert.deepEqual(providerCalls(root).map(call => call.kind), ['add']);
});

test('a cached formula value cannot supply a phone number or grant consent', (t) => {
  const root = fixture(t, [
    ['Cached consent', '+12025550101', true], ['Literal values', '+12025550102', true],
    ['Cached phone', '+12025550103', true],
  ]);
  const input = path.join(root, 'input.xlsx');
  const book = XLSX.readFile(input);
  book.Sheets.Registrations.C2 = { f: 'FALSE()', t: 'b', v: true };
  book.Sheets.Registrations.B4 = { f: '42', t: 'n', v: 12025550103 };
  XLSX.writeFile(book, input);
  const preview = cli(root, '--preview');
  assert.equal(preview.status, 0, preview.stderr);
  assert.match(preview.stdout, /Consent formula cells ignored: 1/);
  assert.match(preview.stdout, /Invalid phone: 1/);
  const result = fakeCLI(root, ['YES'], {}, '--live');
  assert.equal(result.status, 0, result.stderr);
  assert.deepEqual(providerCalls(root).map(call => call.contact), ['12025550102@c.us']);
});

test('invite-only skips linked group members and invites eligible nonmembers without trying to add', (t) => {
  const root = fixture(t, [
    ['Member', '+12025550101', false, true],
    ['Invite', '+12025550102', false, true],
    ['Cannot verify', '+12025550103', false, true],
    ['No consent', '+12025550104', true, false],
  ]);
  const result = fakeCLI(root, ['YES'], {
    members: ['1234@lid'],
    links: { '12025550101@c.us': '1234@lid', '12025550102@c.us': '5678@lid' },
  }, '--live', '--mode', 'invite-only');
  assert.equal(result.status, 0, result.stderr);
  assert.match(result.stdout, /already in group: 1/);
  assert.match(result.stdout, /invite not sent: 1/);
  assert.deepEqual(providerCalls(root).map(call => [call.kind, call.contact]), [
    ['invite-link', undefined], ['send', '12025550102@c.us'],
  ]);
});

// Starts the fake CLI in the background so a test can act while it holds an add.
function backgroundCLI(t, root, scenario, ...args) {
  const child = spawn(process.execPath, [fakeEntry, ...args], {
    cwd: root,
    env: { ...process.env, WSADDER_HOME: path.join(root, '.wsadder'),
      FIXTURE_ANSWERS: '["YES"]', FIXTURE_SCENARIO: JSON.stringify(scenario) },
  });
  t.after(() => child.kill('SIGKILL'));
  let stdout = '';
  let stderr = '';
  child.stdout.on('data', chunk => { stdout += chunk; });
  child.stderr.on('data', chunk => { stderr += chunk; });
  const exited = once(child, 'exit');
  return {
    child,
    output: () => stdout,
    waitFor(text) {
      return new Promise((resolve, reject) => {
        const check = () => {
          if (stdout.includes(text)) {
            child.stdout.off('data', check);
            resolve();
          }
        };
        child.once('exit', () => reject(new Error(`The fixture exited before printing "${text}".\n${stdout}\n${stderr}`)));
        child.stdout.on('data', check);
        check();
      });
    },
    async finished() {
      const [code, signal] = await exited;
      return { code, signal, stdout, stderr };
    },
  };
}

test('two live commands cannot share an account or workbook', { timeout: 10_000 }, async (t) => {
  const root = fixture(t, [['One', '+12025550101', true]]);
  const first = backgroundCLI(t, root, { holdOnAdd: true }, '--live');
  await first.waitFor('Fixture is waiting for release.');
  const second = fakeCLI(root, ['YES'], {}, '--live');
  assert.equal(second.status, 1, second.stderr);
  assert.match(second.stderr, /another live run is active for this WhatsApp account/i);
  const differentAccount = fakeCLI(root, ['YES'], { account: '12025559998@c.us' }, '--live');
  assert.equal(differentAccount.status, 1, differentAccount.stderr);
  assert.match(differentAccount.stderr, /another live run is active for this workbook/i);
  first.child.stdin.end('release');
  const done = await first.finished();
  assert.deepEqual([done.code, done.signal], [0, null], done.stderr);
  assert.equal(providerCalls(root).length, 1);
});

test('the source workbook shows each finished row while later contacts are still running', { timeout: 10_000 }, async (t) => {
  const root = fixture(t, [['One', '+12025550101', true], ['Two', '+12025550102', true]]);
  const input = path.join(root, 'input.xlsx');
  const run = backgroundCLI(t, root, { holdOnAdd: '12025550102' }, '--live');
  await run.waitFor('Fixture is waiting for release.');
  const during = XLSX.readFile(input).Sheets.Registrations;
  assert.equal(during.E1?.v, 'WhatsApp Add Status');
  assert.equal(during.E2?.v, 'added');
  assert.equal(during.E3, undefined);
  run.child.stdin.end('release');
  const done = await run.finished();
  assert.equal(done.code, 0, done.stderr);
  assert.match(done.stdout, /source workbook was updated as each row finished/i);
  const after = XLSX.readFile(input).Sheets.Registrations;
  assert.equal(after.E2.v, 'added');
  assert.equal(after.E3.v, 'added');
  assert.equal(after.E1.v, 'WhatsApp Add Status');
});

test('Ctrl+C finishes the current contact, saves its status, and stops before the next one', { timeout: 10_000 }, async (t) => {
  const root = fixture(t, [
    ['One', '+12025550101', true], ['Two', '+12025550102', true], ['Three', '+12025550103', true],
  ]);
  const input = path.join(root, 'input.xlsx');
  const run = backgroundCLI(t, root, { holdOnAdd: '12025550101' }, '--live');
  await run.waitFor('Fixture is waiting for release.');
  run.child.kill('SIGINT');
  await run.waitFor('Stopping after the current contact. Press Ctrl+C again to quit now.');
  run.child.stdin.end('release');
  const done = await run.finished();
  assert.deepEqual([done.code, done.signal], [130, null], done.stderr);
  assert.deepEqual(providerCalls(root).map(call => call.contact), ['12025550101@c.us']);
  const id = done.stdout.match(/Run ID: ([a-f\d-]+)/)[1];
  const journal = fs.readFileSync(path.join(root, '.wsadder', 'runs', id, 'journal.jsonl'), 'utf8')
    .trim().split('\n').slice(1).map(line => JSON.parse(line));
  assert.deepEqual(journal.filter(event => event.kind === 'response').map(event => [event.row, event.status]), [[2, 'added']]);
  const source = XLSX.readFile(input).Sheets.Registrations;
  assert.equal(source.E2.v, 'added');
  assert.equal(source.E3, undefined);
  const copy = XLSX.readFile(done.stdout.match(/Results workbook: (.+)/)[1]).Sheets.Registrations;
  assert.equal(copy.E2.v, 'added');
  assert.equal(copy.E3.v, 'not attempted');
  assert.equal(copy.E4.v, 'not attempted');
  assert.match(done.stderr, /stopped/i);

  const resumed = fakeCLI(root, ['YES'], {}, '--resume', id);
  assert.equal(resumed.status, 0, resumed.stderr);
  assert.deepEqual(['E2', 'E3', 'E4'].map(ref => XLSX.readFile(input).Sheets.Registrations[ref].v), ['added', 'added', 'added']);
});

test('Ctrl+C during the wait between contacts records nothing for the next row', { timeout: 10_000 }, async (t) => {
  const root = fixture(t, [['One', '+12025550101', true], ['Two', '+12025550102', true]]);
  const config = path.join(root, 'config.json');
  fs.writeFileSync(config, JSON.stringify({ ...JSON.parse(fs.readFileSync(config)), delayMsBetweenAdds: 60_000 }));
  const run = backgroundCLI(t, root, {}, '--live');
  await run.waitFor('Row 2 One (***0101): added');
  run.child.kill('SIGINT');
  const done = await run.finished();
  assert.equal(done.code, 130, done.stderr);
  assert.deepEqual(providerCalls(root).map(call => call.contact), ['12025550101@c.us']);
  const id = done.stdout.match(/Run ID: ([a-f\d-]+)/)[1];
  const journal = fs.readFileSync(path.join(root, '.wsadder', 'runs', id, 'journal.jsonl'), 'utf8')
    .trim().split('\n').slice(1).map(line => JSON.parse(line));
  assert.deepEqual(journal.filter(event => event.row === 3), []);
  assert.equal(XLSX.readFile(path.join(root, 'input.xlsx')).Sheets.Registrations.E3, undefined);
});

test('a second Ctrl+C quits at once', { timeout: 10_000 }, async (t) => {
  const root = fixture(t, [['One', '+12025550101', true]]);
  const run = backgroundCLI(t, root, { holdOnAdd: true }, '--live');
  await run.waitFor('Fixture is waiting for release.');
  run.child.kill('SIGINT');
  await run.waitFor('Press Ctrl+C again to quit now.');
  run.child.kill('SIGINT');
  const done = await run.finished();
  assert.equal(done.code, 130);
  assert.doesNotMatch(done.stdout, /Results workbook/);
});

test('a workbook edited during the run is left alone and the results copy is still saved', async (t) => {
  const root = fixture(t, [['One', '+12025550101', true], ['Two', '+12025550102', true]]);
  const input = path.join(root, 'input.xlsx');
  let edited;
  let adds = 0;
  let stdout = '';
  const output = new Writable({ write(chunk, encoding, callback) { stdout += chunk; callback(); } });
  await assert.rejects(runCLI(['--live', '--mode', 'add'], {
    baseDir: root,
    home: '.wsadder',
    interactive: true,
    output,
    ask: async () => 'YES',
    connect: async () => ({
      account: async () => ({ id: 'test-account@c.us' }),
      getGroup: async id => ({ id, name: 'Example group', participantIds: [] }),
      lookup: async phone => `${phone}@c.us`,
      async add() {
        if (++adds === 1) {
          const wb = XLSX.readFile(input);
          XLSX.utils.sheet_add_aoa(wb.Sheets.Registrations, [['Edited while running']], { origin: 'A2' });
          XLSX.writeFile(wb, input);
          edited = fs.readFileSync(input);
        }
        return { code: 200 };
      },
      assertConnected() {},
      async close() {},
    }),
  }), /source workbook was not fully updated.*changed during this run/is);
  assert.equal(adds, 2);
  assert.deepEqual(fs.readFileSync(input), edited);
  assert.equal(stdout.match(/Warning: .*source workbook changed during this run/gi)?.length, 1);
  const copy = XLSX.readFile(stdout.match(/Results workbook: (.+)/)[1]).Sheets.Registrations;
  assert.equal(copy.E2.v, 'added');
  assert.equal(copy.E3.v, 'added');
});

test('resume never repeats an acknowledged action without a recorded result', (t) => {
  const root = fixture(t, [
    ['One', '+12025550101', true, true],
    ['Two', '+12025550102', true, true],
    ['Three', '+12025550103', true, true],
  ]);
  const scenario = { codes: { '12025550102': 403 }, inviteEligible: ['12025550102'], crashOnSend: true };
  const crash = fakeCLI(root, ['YES'], scenario, '--live', '--mode', 'fallback');
  assert.equal(crash.signal, 'SIGKILL');
  const id = crash.stdout.match(/Run ID: ([a-f\d-]+)/)[1];
  fs.appendFileSync(path.join(root, '.wsadder', 'runs', id, 'journal.jsonl'), '{"kind":"response"');

  const wrongAccount = fakeCLI(root, ['YES'], { account: '12025559998@c.us' }, '--resume', id);
  assert.equal(wrongAccount.status, 1);
  assert.match(wrongAccount.stderr, /does not match the original run/);
  const resume = fakeCLI(root, ['YES'], scenario, '--resume', id);
  assert.equal(resume.status, 0, resume.stderr);
  assert.match(resume.stdout, /needs review: 1/);
  assert.deepEqual(providerCalls(root).map(call => [call.kind, call.contact]), [
    ['add', '12025550101@c.us'],
    ['add', '12025550102@c.us'],
    ['invite-link', undefined],
    ['send', '12025550102@c.us'],
    ['add', '12025550103@c.us'],
  ]);
  const history = cli(root, '--history');
  assert.equal(history.status, 0, history.stderr);
  assert.match(history.stdout, new RegExp(id));
  assert.match(history.stdout, /added: 2/);
  const exported = cli(root, '--follow-up', id, '--output', 'review.json');
  assert.equal(exported.status, 0, exported.stderr);
  assert.deepEqual(JSON.parse(fs.readFileSync(path.join(root, 'review.json'))).rows, [
    { row: 3, status: 'needs review', reason: 'WhatsApp outcome unknown' },
  ]);
  assert.equal(cli(root, '--follow-up', id, '--output', 'review.json').status, 1);

  fs.appendFileSync(path.join(root, 'input.xlsx'), 'changed');
  const changed = fakeCLI(root, ['YES'], scenario, '--resume', id);
  assert.equal(changed.status, 1);
  assert.match(changed.stderr, /changed/i);
  const fresh = fakeCLI(root, ['YES'], scenario, '--live', '--mode', 'fallback');
  const callsBefore = providerCalls(root).length;
  assert.equal(fresh.status, 0, fresh.stderr);
  assert.match(fresh.stdout, /needs review: 1/);
  assert.equal(providerCalls(root).length, callsBefore);
});

test('legacy migration is repeatable and profile mappings stay separate', (t) => {
  const root = fixture(t, [['One', '+12025550101', true]]);
  const legacy = path.join(root, 'config.json');
  const before = fs.readFileSync(legacy);
  assert.equal(cli(root, '--migrate-config').status, 0);
  assert.deepEqual(fs.readFileSync(legacy), before);
  fs.writeFileSync(legacy, '{}\n');
  assert.match(cli(root, '--migrate-config').stdout, /already exists/);
  const setup = fakeCLI(root, ['input.xlsx', '2', '2', '1', '0', '3', '1', 'Second event', '2027-01-01'],
    {}, '--setup', '--profile', 'second');
  assert.equal(setup.status, 0, setup.stderr);
  assert.match(cli(root, '--profiles').stdout, /default\s+second/);
  assert.match(cli(root, '--preview').stdout, /Registrations/);
  const other = cli(root, '--preview', '--profile', 'second');
  assert.equal(other.status, 0, other.stderr);
  assert.match(other.stdout, /Sheet: Other/);
  assert.match(other.stdout, /Consent to invite: 1/);
  assert.match(other.stdout, /Consent to add: 0/);
});
