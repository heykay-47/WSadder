const fs = require('node:fs');
const path = require('node:path');
const readline = require('node:readline');
const { addAbortListener } = require('node:events');
const { createHash } = require('node:crypto');
const { createSettingsStore, profileName, writeNew } = require('./lib/settings');
const { countryCode, exportLimitations, loadRows, readWorkbook, resultsBuffer, sheetHeaders } = require('./lib/workbook');
const { createRun, forAccount, forWorkbook, journal, listRuns, priorOutcomes, readRun, runReport } = require('./lib/run-log');
const { matchesRunWorkbook, openSourceWriter } = require('./lib/workbook-writeback');
const { MODES, actionsAllowed, maskPhone, processRows, renderInvite } = require('./lib/run');

const HELP = `WSadder
  npm run setup -- [--profile NAME]            Save a workbook mapping and event settings
  npm run list-groups -- [--profile NAME]      List groups and optionally save a selection
  npm run preview -- [--profile NAME]          Validate the workbook offline
  npm start -- --live [--profile NAME] [--mode add|fallback|invite-only]
  npm run profiles                            List local event profiles
  npm run history                             List prior runs
  npm run resume -- RUN_ID                    Review and continue a prior live run
  npm run follow-up -- RUN_ID [--output PATH]  Export rows that need attention
  node index.js --migrate-config              Copy legacy config.json into the default profile
`;

const COMMANDS = new Map([
  ['--setup', 'setup'], ['--list-groups', 'list-groups'], ['--preview', 'preview'],
  ['--profiles', 'profiles'], ['--history', 'history'], ['--resume', 'resume'],
  ['--follow-up', 'follow-up'], ['--migrate-config', 'migrate'], ['--help', 'help'], ['-h', 'help'],
]);

function parseArgs(argv) {
  const args = {};
  const keys = new Map([['--profile', 'profile'], ['--mode', 'mode'], ['--output', 'output']]);
  for (let i = 0; i < argv.length; i++) {
    const flag = argv[i];
    const value = () => {
      const next = argv[++i];
      if (!next || next.startsWith('-')) throw new Error(`${flag} needs a value.`);
      return next;
    };
    if (COMMANDS.has(flag)) {
      if (args.command) throw new Error('Choose one command. See --help.');
      args.command = COMMANDS.get(flag);
      if (args.command === 'resume' || args.command === 'follow-up') args.id = value();
    } else if (keys.has(flag)) {
      const key = keys.get(flag);
      if (args[key]) throw new Error(`${flag} can only be used once.`);
      args[key] = value();
    } else if (flag === '--live' && !args.live) {
      args.live = true;
    } else {
      throw new Error(`Unknown or repeated argument "${display(flag)}". See --help.`);
    }
  }
  args.command ??= 'start';
  if ((args.live || args.mode) && args.command !== 'start') throw new Error('--live and --mode are only for new live runs.');
  if (args.mode && !MODES.includes(args.mode)) throw new Error('--mode must be add, fallback or invite-only.');
  if (args.output && args.command !== 'follow-up') throw new Error('--output is only for --follow-up.');
  if (args.profile) {
    if (!['start', 'preview', 'setup', 'list-groups', 'resume'].includes(args.command)) {
      throw new Error(`--profile cannot be used with ${args.command}.`);
    }
    args.profile = profileName(args.profile);
  }
  return args;
}

function display(value) {
  return String(value ?? '').replace(/[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]/gu, ' ');
}

function createPrompter(input, output, signal) {
  let rl;
  let closed = false;
  function close() {
    closed = true;
    rl?.close();
  }
  return {
    close,
    ask(text, sessionSignal) {
      if (closed || signal?.aborted || sessionSignal?.aborted) return Promise.resolve(null);
      rl ??= readline.createInterface({ input, output, terminal: !!input.isTTY });
      rl.once('SIGINT', close);
      return new Promise(resolve => {
        const cleanup = () => {
          rl.removeListener('close', cancel);
          signal?.removeEventListener('abort', close);
          sessionSignal?.removeEventListener('abort', close);
          rl.removeListener('SIGINT', close);
        };
        const cancel = () => { cleanup(); resolve(null); };
        const finish = answer => {
          cleanup();
          resolve(answer.trim());
        };
        rl.once('close', cancel);
        signal?.addEventListener('abort', close, { once: true });
        sessionSignal?.addEventListener('abort', close, { once: true });
        rl.question(text, finish);
      });
    },
  };
}

async function chooseOption(options, current, { label, optional = false, show, ask }) {
  show(label);
  options.forEach((option, i) => show(`  ${i + 1}. ${display(option)}`));
  const suggested = current || (optional ? '' : options[0]);
  while (true) {
    const answer = await ask(`${suggested ? `Enter keeps "${display(suggested)}". ` : ''}${optional ? '0 clears. ' : ''}Pick a number: `);
    if (answer === null) throw new Error('Setup cancelled.');
    if (!answer && (suggested || optional)) return suggested;
    if (optional && answer === '0') return '';
    if (/^[1-9]\d*$/.test(answer) && options[Number(answer) - 1] !== undefined) return options[Number(answer) - 1];
    show('Choose a number from the list.');
  }
}

async function setup(ctx, settings) {
  if (!ctx.interactive) throw new Error('Setup needs an interactive terminal.');
  const field = async (label, existing) => {
    const answer = await ctx.ask(`${label}${existing ? ` [${display(existing)}]` : ''}: `);
    if (answer === null) throw new Error('Setup cancelled.');
    return answer || existing;
  };
  const next = { ...settings };
  next.excelFile = await field('Path to .xlsx workbook', next.excelFile);
  if (!next.excelFile) throw new Error('Choose a workbook to continue.');
  const source = readWorkbook(path.resolve(ctx.baseDir, next.excelFile));
  next.sheetName = await chooseOption(source.wb.SheetNames, source.wb.SheetNames.find(name => name === next.sheetName), {
    label: 'Sheet', ...ctx,
  });
  const headers = [...new Set(sheetHeaders(source, next.sheetName).map(header => header.name))];
  for (const [key, label, optional] of [
    ['phoneColumn', 'Phone column'], ['nameColumn', 'Name column'],
    ['addConsentColumn', 'Add consent column', true], ['inviteConsentColumn', 'Invite consent column', true],
  ]) {
    next[key] = await chooseOption(headers, headers.find(header => header === next[key]), { label, optional, ...ctx });
  }
  next.defaultCountryCode = await field('Default country code or country name', next.defaultCountryCode);
  if (!countryCode(next.defaultCountryCode)) throw new Error('Set a valid default country code.');
  next.eventName = await field('Event name', next.eventName);
  next.eventDate = await field('Event date', next.eventDate);
  loadRows(source, next);
  ctx.store.save(ctx.profile, next);
  ctx.show(`Saved local profile "${ctx.profile}". Run --preview to verify the mapping, or --list-groups to choose a group.`);
}

function workbookFor(ctx, settings) {
  if (!settings.excelFile) throw new Error('No workbook is configured. Run npm run setup.');
  return loadRows(readWorkbook(path.resolve(ctx.baseDir, settings.excelFile)), settings);
}

function printPreview(ctx, workbook) {
  const counts = {};
  for (const { kind } of workbook.rows) counts[kind] = (counts[kind] || 0) + 1;
  const eligible = workbook.rows.filter(row => row.kind === 'eligible');
  ctx.show(`Workbook: ${display(workbook.filePath)}\nSheet: ${display(workbook.sheetName)}`);
  ctx.show(`Columns: ${display(workbook.settings.phoneColumn)} (phone), ${display(workbook.settings.nameColumn)} (name)`);
  ctx.show(`Add consent column: ${workbook.columns.add === undefined ? 'not found or not mapped' : display(workbook.settings.addConsentColumn)}`);
  ctx.show(`Invite consent column: ${workbook.columns.invite === undefined ? 'not found or not mapped' : display(workbook.settings.inviteConsentColumn)}`);
  ctx.show(`Eligible: ${eligible.length}\nMissing phone: ${counts.missing || 0}\nInvalid phone: ${counts.invalid || 0}\nDuplicate: ${counts.duplicate || 0}`);
  ctx.show(`Consent to add: ${eligible.filter(row => row.consent.add).length}\nConsent to invite: ${eligible.filter(row => row.consent.invite).length}`);
  if (workbook.consentFormulas) ctx.show(`Consent formula cells ignored: ${workbook.consentFormulas}. Use literal values to record consent.`);
  for (const row of workbook.rows.slice(0, 8)) {
    ctx.show(`  Row ${row.number}: ${row.kind}${row.phone ? ` (${maskPhone(row.phone)})` : ''}`);
  }
  const limitation = exportLimitations(workbook);
  if (limitation) ctx.show(limitation);
  ctx.show('Offline preview only. WhatsApp account, group membership and phone registration were not checked.');
}

function printGroups(ctx, groups) {
  if (!groups.length) {
    ctx.show('No groups found on this WhatsApp account.');
  } else {
    groups.forEach(group => ctx.show(`${display(group.name)} [${display(group.id)}]`));
  }
}

async function pickGroup(ctx, session, selected) {
  const groups = await session.listGroups();
  if (!groups.length || !ctx.interactive) {
    printGroups(ctx, groups);
    return null;
  }
  let filter = '';
  let page = 0;
  while (true) {
    session.assertConnected();
    const matches = groups.filter(group => group.name.toLowerCase().includes(filter) || group.id.toLowerCase().includes(filter));
    const choices = matches.slice(page * 20, page * 20 + 20);
    ctx.show(`Groups ${choices.length ? page * 20 + 1 : 0}–${page * 20 + choices.length} of ${matches.length}:`);
    choices.forEach((group, i) => ctx.show(`  ${i + 1}. ${display(group.name)} [${display(group.id)}]${group.id === selected ? ' (saved)' : ''}`));
    const answer = await ctx.ask('Pick a number, enter a filter, use / to clear the filter, n/p for more, or Enter to cancel: ', session.signal);
    session.assertConnected();
    if (!answer) return null;
    if (/^[1-9]\d*$/.test(answer)) {
      if (choices[Number(answer) - 1]) return choices[Number(answer) - 1];
      ctx.show('Choose a number from the displayed list.');
    } else if (answer === 'n') {
      if ((page + 1) * 20 < matches.length) page++;
    } else if (answer === 'p') {
      if (page > 0) page--;
    } else {
      filter = answer === '/' ? '' : answer.toLowerCase();
      page = 0;
    }
  }
}

async function verifyGroup(ctx, session, settings, run) {
  const savedId = run?.meta.groupId ?? settings.groupId;
  if (savedId) {
    try {
      const group = await session.getGroup(savedId);
      if (group?.id === savedId) return group;
    } catch {
      session.assertConnected();
    }
    if (run) throw new Error('Cannot verify the exact group from the original run.');
    ctx.show('The saved group ID could not be verified. Choose the exact group again.');
  }
  const pick = await pickGroup(ctx, session, savedId);
  if (!pick) return null;
  const verified = await session.getGroup(pick.id);
  if (verified?.id !== pick.id) throw new Error('Could not verify the selected group ID.');
  return verified;
}

async function confirm(ctx, account, group, workbook, settings, mode, count, session) {
  const actions = {
    add: 'direct adds only', fallback: 'direct adds and eligible DM invitations', 'invite-only': 'DM invitations only',
  };
  ctx.show(`Account: ${display(account.name || 'Linked WhatsApp account')} (${maskPhone(account.id.split('@')[0])})`);
  ctx.show(`Group: ${display(group.name)} [${display(group.id)}]`);
  ctx.show(`Workbook: ${display(workbook.filePath)}\nSheet: ${display(workbook.sheetName)}\nRows to check: ${count}`);
  ctx.show(`Contact actions: ${actions[mode]}`);
  if (mode !== 'add') {
    ctx.show(`Example invite: ${display(renderInvite(settings, 'Example participant', '[group invite link]'))}`);
  }
  const limitation = exportLimitations(workbook);
  if (limitation) ctx.show(limitation);
  ctx.show('This run updates the WhatsApp Add Status column in the source workbook as each row finishes and saves a separate results copy.');
  ctx.show('Press Ctrl+C to stop after the current contact.');
  const answer = await ctx.ask('Type YES to confirm this group and these contact actions: ', session.signal);
  session.assertConnected();
  return answer === 'YES';
}

function mappingFingerprint(settings) {
  const relevant = [
    settings.phoneColumn, settings.nameColumn, settings.defaultCountryCode, settings.addConsentColumn,
    settings.inviteConsentColumn, settings.eventName, settings.eventDate, settings.inviteMessage,
  ];
  return createHash('sha256').update(JSON.stringify(relevant)).digest('hex');
}

function reportPath(run, name) {
  return path.join(path.dirname(run.file), name);
}

function exportResults(run, workbook, report) {
  const file = reportPath(run, `results-${run.events.length}.xlsx`);
  if (!fs.existsSync(file)) writeNew(file, resultsBuffer(workbook, report.rows.map(row => [row.row, row.status])));
  return file;
}

function verifyResume(run, workbook, settings) {
  const meta = run.meta;
  if (!matchesRunWorkbook(run, workbook) || meta.sheetName !== workbook.sheetName ||
      meta.mapping !== mappingFingerprint(settings)) {
    throw new Error('Workbook, sheet, or profile settings changed. Restore the original inputs before resuming.');
  }
}

function formatCounts(counts) {
  return Object.entries(counts).map(([status, count]) => `${status}: ${count}`).join(' | ') || 'No rows.';
}

const LIVE_LABELS = {
  'invite eligible': 'could not be added directly, sending an invite',
};

function liveLog(ctx, workbook, report) {
  const rows = new Map(workbook.rows.map(row => [row.number, row]));
  const total = report.rows.filter(row => row.status === 'not attempted').length;
  const started = new Set();
  return event => {
    if (event.kind === 'intent') return;
    const row = rows.get(event.row);
    started.add(event.row);
    const who = `Row ${event.row} ${display(row.name || '(no name)')} (${maskPhone(row.phone)})`;
    const status = LIVE_LABELS[event.status] ?? event.status;
    ctx.show(`[${started.size}/${total}] ${who}: ${status}${event.reason ? ` (${display(event.reason)})` : ''}`);
  };
}

async function executeBatch(ctx, session, group, account, workbook, settings, mode, previous) {
  const sourceFile = fs.realpathSync(workbook.filePath);
  return forAccount(ctx.home, account.id, () => forWorkbook(ctx.home, sourceFile, async () => {
    const source = openSourceWriter(workbook, sourceFile);
    let run = previous ? readRun(ctx.home, previous.meta.id) : null;
    run ??= createRun(ctx.home, {
      profile: ctx.profile, accountId: account.id, groupId: group.id, mode,
      fingerprint: workbook.fingerprint, sheetName: workbook.sheetName, mapping: mappingFingerprint(settings),
      rows: workbook.rows.map(({ number, kind }) => ({ number, kind })),
    });
    const prior = priorOutcomes(listRuns(ctx.home).filter(({ meta }) => meta.id !== run.meta.id), account.id, group.id);
    ctx.show(`Run ID: ${run.meta.id}`);
    const log = journal(run);
    const live = liveLog(ctx, workbook, runReport(run));
    let sourceProblem = null;
    const updateSource = rows => {
      if (sourceProblem) return;
      try {
        source.write(run, rows.map(({ row, status }) => [row, status]));
      } catch (error) {
        sourceProblem = error.message;
        ctx.show(`Warning: ${display(error.message)} WSadder will keep going but stops updating the source workbook. The results copy will have every status.`);
      }
    };
    updateSource(runReport(run).rows);
    let stopped;
    let userStopped = false;
    try {
      stopped = await processRows({
        session, group, settings, mode, rows: workbook.rows, events: run.events, signal: ctx.signal, prior,
        journal: {
          append(event) {
            log.append(event);
            live(event);
            if (event.kind === 'result' || event.kind === 'response') {
              updateSource(runReport(run).rows.filter(({ row }) => row === event.row));
            }
          },
        },
      });
    } catch (error) {
      const knownStops = new Map([
        ['WA_DISCONNECTED', 'The WhatsApp connection was lost.'],
        ['WA_LOGGED_OUT', 'WhatsApp logged this computer out.'],
        ['WA_MUTATION_TIMEOUT', 'A WhatsApp action timed out. Its outcome needs review.'],
        ['WA_MUTATION_UNCERTAIN', 'WhatsApp did not confirm an action. Its outcome needs review.'],
        ['WA_RATE_LIMITED', 'WhatsApp is limiting contact actions.'],
      ]);
      const reason = knownStops.get(error?.code);
      if (!reason && ctx.signal?.aborted) userStopped = true;
      else stopped = reason ?? 'The run was interrupted or could not record a result.';
    } finally {
      log.close();
    }
    const report = runReport(run);
    updateSource(report.rows);
    ctx.show(formatCounts(report.counts));
    try {
      ctx.show(`Results workbook: ${display(exportResults(run, workbook, report))}`);
    } catch {
      throw new Error(`Could not export the results workbook. The journal is available through --history and --resume ${run.meta.id}.`);
    }
    if (!sourceProblem && source.wrote()) {
      ctx.show(`The source workbook was updated as each row finished: ${display(workbook.filePath)}`);
    }
    const problems = [
      userStopped && `Stopped. Continue the rows not yet attempted with npm run resume -- ${run.meta.id}`,
      stopped && `${stopped} Review run ${run.meta.id} with --follow-up before resuming.`,
      sourceProblem && `The source workbook was not fully updated: ${sourceProblem} Use the results copy for every status.`,
    ].filter(Boolean);
    if (problems.length) throw new Error(problems.join('\n'));
    if (report.counts['needs review']) ctx.show('Review uncertain rows before contacting those people again.');
  }));
}

async function executeLive(ctx, args, settings, previous) {
  const workbook = workbookFor(ctx, settings);
  if (previous) verifyResume(previous, workbook, settings);
  const mode = previous?.meta.mode ?? args.mode ?? settings.contactMode;
  if (!MODES.includes(mode)) throw new Error('Contact mode must be add, fallback or invite-only. Check contactMode in your settings.');
  const ready = workbook.rows.filter(row => row.kind === 'eligible' && actionsAllowed(row, mode));
  const groupsOnly = !ready.length && args.command === 'start' && !args.live && !args.mode && ctx.interactive;
  if (!ready.length && !groupsOnly) {
    throw new Error('No valid rows consented to the enabled contact actions. Run --preview to review the workbook.');
  }
  if (mode !== 'add') renderInvite(settings, 'Example participant', '[group invite link]');
  if (!ctx.interactive) throw new Error('Live runs need an interactive terminal and confirmation.');
  if (groupsOnly) ctx.show('No valid rows consented to the enabled contact actions. Reading WhatsApp groups only.');
  // Ctrl+C closes WhatsApp at once until contacts are being processed. After
  // that it only stops the batch, so the action in progress can finish.
  const connection = new AbortController();
  const forwardStop = ctx.signal && addAbortListener(ctx.signal, () => connection.abort(ctx.signal.reason));
  const session = await ctx.connect({ authDir: ctx.store.authDir, output: ctx.output, signal: connection.signal });
  try {
    if (groupsOnly) {
      printGroups(ctx, await session.listGroups());
      return;
    }
    const account = await session.account();
    if (!account?.id) throw new Error('Could not verify the linked WhatsApp account.');
    if (previous && previous.meta.accountId !== account.id) throw new Error('The linked account does not match the original run.');
    const group = await verifyGroup(ctx, session, settings, previous);
    if (!group) {
      ctx.show('Cancelled. No contacts were changed.');
      return;
    }
    const remaining = new Set(previous ? runReport(previous).rows.filter(row => row.status === 'not attempted').map(row => row.row) : []);
    const count = previous ? ready.filter(row => remaining.has(row.number)).length : ready.length;
    if (!await confirm(ctx, account, group, workbook, settings, mode, count, session)) {
      ctx.show('Cancelled. No contacts were changed.');
      return;
    }
    ctx.signal?.throwIfAborted();
    session.assertConnected();
    forwardStop?.[Symbol.dispose]();
    await executeBatch(ctx, session, group, account, workbook, settings, mode, previous);
  } finally {
    forwardStop?.[Symbol.dispose]();
    await session.close();
  }
}

function printHistory(ctx) {
  const runs = listRuns(ctx.home);
  for (const run of runs) {
    ctx.show(`${run.meta.id}  ${run.meta.startedAt}  ${display(run.meta.profile)}  ${run.meta.mode}\n${formatCounts(runReport(run).counts)}`);
  }
  const legacy = path.join(ctx.baseDir, 'add_log.json');
  if (fs.existsSync(legacy)) {
    try {
      const log = JSON.parse(fs.readFileSync(legacy, 'utf8'));
      const fields = ['added', 'invited', 'skipped', 'notOnWhatsApp', 'failed'];
      ctx.show('Legacy add_log.json (summary only)');
      ctx.show(formatCounts(Object.fromEntries(fields.filter(field => Array.isArray(log[field])).map(field => [field, log[field].length]))));
    } catch {
      ctx.show('Could not read the legacy add_log.json summary.');
    }
  } else if (!runs.length) {
    ctx.show('No runs found.');
  }
}

function followUp(ctx, args) {
  const run = readRun(ctx.home, args.id);
  const { rows } = runReport(run);
  const report = {
    runId: run.meta.id, sheet: run.meta.sheetName,
    rows: rows.filter(row => !['added', 'invited', 'already in group'].includes(row.status)),
  };
  const file = args.output ? path.resolve(ctx.baseDir, args.output) : reportPath(run, 'follow-up.json');
  try {
    writeNew(file, JSON.stringify(report, null, 2) + '\n');
  } catch (error) {
    if (error.code === 'EEXIST') throw new Error('The follow-up file already exists. Use --output to choose a new path.');
    throw error;
  }
  ctx.show(`Follow-up saved: ${display(file)} (${report.rows.length} rows)`);
}

async function runCLI(argv, options = {}) {
  const args = parseArgs(argv);
  const input = options.input ?? process.stdin;
  const output = options.output ?? process.stdout;
  const baseDir = options.baseDir ?? process.cwd();
  const home = path.resolve(baseDir, options.home ?? process.env.WSADDER_HOME ?? '.wsadder');
  const prompts = createPrompter(input, output, options.signal);
  const ctx = {
    ask: options.ask ?? prompts.ask, interactive: options.interactive ?? !!input.isTTY,
    show: text => output.write(text + '\n'),
    connect: options.connect ?? (settings => require('./lib/whatsapp-client').connectWhatsApp(settings)),
    store: createSettingsStore(baseDir, home), baseDir, home, output, signal: options.signal,
  };
  try {
    if (args.command === 'help') return ctx.show(HELP.trimEnd());
    if (args.command === 'profiles') return ctx.show(ctx.store.list().join('\n'));
    if (args.command === 'history') return printHistory(ctx);
    if (args.command === 'follow-up') return followUp(ctx, args);
    if (args.command === 'migrate') {
      return ctx.show(ctx.store.migrate() ? 'Legacy settings copied to the default local profile.' : 'The default local profile already exists.');
    }
    const previous = args.command === 'resume' ? readRun(home, args.id) : null;
    ctx.profile = profileName(args.profile ?? previous?.meta.profile);
    if (previous && ctx.profile !== previous.meta.profile) throw new Error('Use the profile from the original run.');
    const settings = ctx.store.load(ctx.profile);
    if (args.command === 'setup') return await setup(ctx, settings);
    if (args.command === 'list-groups') {
      const session = await ctx.connect({ authDir: ctx.store.authDir, output, signal: ctx.signal });
      try {
        const group = await pickGroup(ctx, session, settings.groupId);
        if (group) {
          session.assertConnected();
          ctx.store.save(ctx.profile, { ...settings, groupId: group.id, groupName: group.name });
          ctx.show(`Saved "${display(group.name)}" [${display(group.id)}] to "${ctx.profile}".`);
        }
      } finally {
        await session.close();
      }
      return;
    }
    if (args.command === 'preview' || (args.command === 'start' && settings.dryRun && !args.live)) {
      if (args.mode) throw new Error('Use --live to select a contact mode for a new run.');
      return printPreview(ctx, { ...workbookFor(ctx, settings), settings });
    }
    await executeLive(ctx, args, settings, previous);
  } finally {
    prompts.close();
  }
}

// WSadder owns shutdown: the first signal lets the current contact finish and
// the run save its statuses. A second one exits at once, and Puppeteer's exit
// hook still closes Chrome.
const STOP_SIGNALS = ['SIGINT', 'SIGTERM', 'SIGHUP'];

function main(argv, options = {}) {
  const abort = new AbortController();
  const onSignal = () => {
    if (abort.signal.aborted) process.exit(130);
    process.stdout.write('Stopping after the current contact. Press Ctrl+C again to quit now.\n');
    abort.abort();
  };
  for (const name of STOP_SIGNALS) process.on(name, onSignal);
  return runCLI(argv, { ...options, signal: abort.signal })
    .catch(error => {
      console.error(display(error.message));
      process.exitCode = abort.signal.aborted ? 130 : 1;
    })
    .finally(() => {
      for (const name of STOP_SIGNALS) process.removeListener(name, onSignal);
    });
}

if (require.main === module) main(process.argv.slice(2));

module.exports = { main, runCLI };
