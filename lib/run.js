const { setTimeout: sleep } = require('node:timers/promises');
const { contactKey, reachableOutcome, rowProgress } = require('./run-log');

const MODES = ['add', 'fallback', 'invite-only'];
const TERMINAL_CODES = new Map([
  [200, 'added'],
  [404, 'not on WhatsApp'],
  [408, 'recently left'],
  [409, 'already in group'],
]);
const STOP_CODES = new Map([
  [401, 'WhatsApp denied the operation'],
  [419, 'Group is full'],
  [429, 'WhatsApp rate limit'],
]);
const STOP_STATUSES = new Map([
  ['forbidden', 'The WhatsApp account lacks permission'],
  ['group-full', 'Group is full'],
  ['rate-limited', 'WhatsApp rate limit'],
]);

function maskPhone(phone) {
  return phone ? `***${phone.slice(-4)}` : '';
}

function actionsAllowed(row, mode) {
  return (mode !== 'invite-only' && row.consent.add) ||
    (mode !== 'add' && row.consent.invite);
}

function renderInvite(settings, name, link) {
  const replacements = {
    name, link, eventName: settings.eventName, eventDate: settings.eventDate,
  };
  if (!settings.inviteMessage.includes('{link}')) throw new Error('The invite message must contain {link}.');
  if (/chat\.whatsapp\.com\/[a-z\d_-]+/i.test(settings.inviteMessage)) {
    throw new Error('Use {link} instead of putting a WhatsApp invite URL in the template.');
  }
  return settings.inviteMessage.replace(/\{([^{}]+)\}/g, (match, key) => {
    if (!Object.hasOwn(replacements, key)) throw new Error('The invite message contains an unknown placeholder.');
    if (['eventName', 'eventDate'].includes(key) && !replacements[key].trim()) {
      throw new Error(`Fill in ${key} before enabling invitations.`);
    }
    return replacements[key];
  });
}

function classifyAdd(reply) {
  const code = reply?.code;
  if (TERMINAL_CODES.has(code)) return { status: TERMINAL_CODES.get(code) };
  if (code === 403 || code === 417) return { status: 'invite eligible' };
  const reason = STOP_CODES.get(code) || STOP_STATUSES.get(reply?.status);
  // A null code means the stop was read from error text, not a WhatsApp code.
  if (reason) return { status: 'failed', reason, stop: true, code: Number.isInteger(code) ? code : null };
  if (reply?.status === 'unparsed') {
    return { status: 'needs review', reason: `WSadder could not read the WhatsApp reply (${reply.shape})` };
  }
  if (code === 400) return { status: 'needs review', reason: 'The add request failed before WhatsApp replied' };
  if (Number.isInteger(code)) return { status: 'not added', reason: `WhatsApp refused the add (code ${code})` };
  return { status: 'needs review', reason: 'WhatsApp add outcome unknown', stop: true };
}

function memberId(id) {
  return id.replace(/:\d+@/, '@');
}

async function processRows({ session, group, settings, mode, rows, events, journal, signal, prior = new Map() }) {
  const progress = rowProgress(events);
  const members = new Set(group.participantIds.map(memberId));
  const hasLinkedIds = group.participantIds.some(id => id.endsWith('@lid'));
  let inviteLink;
  let lastContact = 0;
  const assertConnected = () => {
    signal?.throwIfAborted();
    session.assertConnected();
  };
  for (const row of rows) {
    const state = progress.get(row.number) || {};
    if (row.kind !== 'eligible' || reachableOutcome(state)) continue;
    assertConnected();
    const record = (kind, outcome) => journal.append({ kind, row: row.number, ...outcome });
    if (!actionsAllowed(row, mode)) {
      record('result', { status: 'no consent', reason: 'No consent for the enabled actions' });
      continue;
    }
    const earlier = prior.get(contactKey(row.phone));
    if (earlier) {
      record('result', { status: earlier.status, reason: `Recorded in run ${earlier.runId}` });
      continue;
    }

    const wait = lastContact + settings.delayMsBetweenAdds - Date.now();
    if (wait > 0) await sleep(wait, undefined, { signal });
    assertConnected();
    const contactId = await session.lookup(row.phone);
    assertConnected();
    if (!contactId) {
      record('result', { status: 'not on WhatsApp' });
      continue;
    }
    if (members.has(memberId(contactId)) || members.has(`${row.phone}@c.us`)) {
      record('result', { status: 'already in group' });
      continue;
    }
    let add = state.add;
    if (!add && row.consent.add && mode !== 'invite-only') {
      record('intent', { action: 'add', contact: contactKey(row.phone) });
      assertConnected();
      lastContact = Date.now();
      add = classifyAdd(await session.add(group.id, contactId));
      record('response', { action: 'add', ...add });
      if (add.stop) return add.reason;
      if (add.status === 'added' || add.status === 'already in group') members.add(memberId(contactId));
      if (add.status !== 'invite eligible') continue;
    }

    if (mode === 'add' || !(row.consent.invite || row.consent.add)) {
      record('result', { status: 'invite not sent', reason: 'An invitation was not permitted for this row' });
      continue;
    }
    if (hasLinkedIds && !contactId.endsWith('@lid')) {
      const linkedId = await session.linkedId(contactId);
      if (!linkedId) {
        record('result', { status: 'invite not sent', reason: 'Could not check group membership for the linked ID' });
        continue;
      }
      if (members.has(memberId(linkedId))) {
        record('result', { status: 'already in group' });
        continue;
      }
    }
    if (!inviteLink) {
      try {
        const rawLink = await session.getInviteLink(group.id);
        if (!/^https:\/\/chat\.whatsapp\.com\/[A-Za-z0-9_-]+$/.test(rawLink)) throw new Error();
        inviteLink = rawLink;
      } catch {
        return 'Could not verify an invite link for this group';
      }
    }
    assertConnected();
    const message = renderInvite(settings, row.name, inviteLink);
    record('intent', { action: 'invite', contact: contactKey(row.phone) });
    assertConnected();
    lastContact = Date.now();
    await session.send(contactId, message);
    record('response', { action: 'invite', status: 'invited' });
  }
  return null;
}

module.exports = { MODES, actionsAllowed, maskPhone, processRows, renderInvite };
