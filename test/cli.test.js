const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { spawn, spawnSync } = require('node:child_process');
const { once } = require('node:events');
const { test } = require('node:test');
const XLSX = require('xlsx');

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

test('results preserve other sheets and write status to the physical row', (t) => {
  const root = fixture(t, [
    ['One', '+12025550101', true, false, 'previous'],
    [],
    ['Two', 2025550102, 'yes'],
    ['Three', '2025550103', false],
  ]);
  const input = path.join(root, 'input.xlsx');
  const before = fs.readFileSync(input);
  const run = fakeCLI(root, ['YES'], {}, '--live');
  assert.equal(run.status, 0, run.stderr);
  assert.deepEqual(fs.readFileSync(input), before);
  const output = XLSX.readFile(run.stdout.match(/Results workbook: (.+)/)[1]);
  assert.equal(output.Sheets.Registrations.E2.v, 'added');
  assert.equal(output.Sheets.Registrations.E3, undefined);
  assert.equal(output.Sheets.Registrations.E4.v, 'added');
  assert.equal(output.Sheets.Registrations.E5.v, 'no consent');
  assert.equal(output.Sheets.Other.A2.v, 'Keep me');
  assert.equal(output.Sheets.Other.A3.f, '1+1');
  assert.deepEqual(providerCalls(root).map(call => call.contact), ['12025550101@c.us', '12025550102@c.us']);
  const repeated = fakeCLI(root, ['YES'], {}, '--live');
  assert.equal(repeated.status, 1);
  assert.match(repeated.stderr, /already have run/);
  assert.equal(providerCalls(root).length, 2);
});

test('fallback requires permission and stops on rate limits', (t) => {
  const root = fixture(t, [
    ['One', '+12025550101', true, false],
    ['Two', '+12025550102', true, true],
    ['Three', '+12025550103', true, true],
    ['Four', '+12025550104', true, true],
  ]);
  const result = fakeCLI(root, ['YES'], {
    codes: { '12025550101': 403, '12025550102': 403, '12025550103': 429 },
    inviteEligible: ['12025550101', '12025550102'],
  }, '--live', '--mode', 'fallback');
  assert.equal(result.status, 1);
  assert.match(result.stderr, /rate limit/i);
  assert.doesNotMatch(result.stdout, /FakeFixtureLink|1202555010[1-4]/);
  assert.deepEqual(providerCalls(root).map(call => [call.kind, call.contact]), [
    ['add', '12025550101@c.us'],
    ['add', '12025550102@c.us'],
    ['invite-link', undefined],
    ['send', '12025550102@c.us'],
    ['add', '12025550103@c.us'],
  ]);
});

test('unknown add responses do not send an invite', (t) => {
  const root = fixture(t, [['One', '+12025550101', true, true]]);
  const result = fakeCLI(root, ['YES'], { codes: { '12025550101': 403 } }, '--live', '--mode', 'fallback');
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

test('two live commands cannot act on the same account concurrently', { timeout: 10_000 }, async (t) => {
  const root = fixture(t, [['One', '+12025550101', true]]);
  const first = spawn(process.execPath, [fakeEntry, '--live'], {
    cwd: root,
    env: { ...process.env, WSADDER_HOME: path.join(root, '.wsadder'),
      FIXTURE_ANSWERS: '["YES"]', FIXTURE_SCENARIO: '{"holdOnAdd":true}' },
  });
  t.after(() => first.kill());
  const finished = once(first, 'exit');
  const ready = new Promise((resolve, reject) => {
    first.once('exit', () => reject(new Error('First fixture exited before reaching the add.')));
    let output = '';
    first.stdout.on('data', chunk => {
      output += chunk;
      if (output.includes('Fixture is waiting for release.')) resolve();
    });
  });
  await ready;
  const second = fakeCLI(root, ['YES'], {}, '--live');
  assert.equal(second.status, 1, second.stderr);
  assert.match(second.stderr, /another live run is active/i);
  first.stdin.end('release');
  assert.deepEqual(await finished, [0, null]);
  assert.equal(providerCalls(root).length, 1);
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
  assert.equal(fresh.status, 1);
  assert.match(fresh.stderr, /contacts already have run/);
  assert.equal(providerCalls(root).filter(call => call.kind === 'send').length, 1);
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
