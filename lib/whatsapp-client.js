'use strict';

const fs = require('node:fs');
const { addAbortListener, on } = require('node:events');
const { setTimeout: delay } = require('node:timers/promises');

class WhatsAppError extends Error {
  constructor(code, message) {
    super(message);
    this.name = 'WhatsAppError';
    this.code = code;
  }
}

function createBrowserClient({ authDir, signal, watchBrowser }) {
  const { Client, LocalAuth } = require('whatsapp-web.js');
  if (authDir) fs.mkdirSync(authDir, { recursive: true, mode: 0o700 });

  class ProfileAuth extends LocalAuth {
    async beforeBrowserInitialized() {
      // After a logout the library re-runs these hooks on the running browser, possibly after the attempt was stopped.
      if (this.loggedOut) return;
      signal.throwIfAborted();
      await super.beforeBrowserInitialized();
    }

    async afterBrowserInitialized() {
      if (this.loggedOut) return;
      watchBrowser();
      signal.throwIfAborted();
      await super.afterBrowserInitialized();
    }

    async logout() {
      // A provider logout must not remove the local profile directory.
      this.loggedOut = true;
    }
  }

  return new Client({
    authStrategy: new ProfileAuth({ dataPath: authDir }),
    authTimeoutMs: 60_000,
    // WSadder handles Ctrl+C itself and closes Chrome after saving the run.
    puppeteer: { headless: true, protocolTimeout: 60_000, handleSIGINT: false, handleSIGTERM: false, handleSIGHUP: false },
    webVersionCache: { type: 'none' },
  });
}

function printQr(qr, write) {
  require('qrcode-terminal').generate(qr, { small: true }, write);
}

async function withDeadline(task, timeoutMs, timeoutError, signal) {
  signal?.throwIfAborted();
  let timer;
  let subscription;
  const deadline = new Promise((_, reject) => {
    timer = setTimeout(() => reject(timeoutError()), timeoutMs);
    if (signal) subscription = addAbortListener(signal, () => reject(signal.reason));
  });
  try {
    return await Promise.race([deadline, Promise.resolve().then(() => {
      signal?.throwIfAborted();
      return task();
    })]);
  } finally {
    clearTimeout(timer);
    subscription?.[Symbol.dispose]();
  }
}

const SOCKET_CHECK_MS = 5_000;
const cancelled = () => new WhatsAppError('WA_ABORTED', 'WhatsApp operation cancelled.');
const disconnected = () => new WhatsAppError('WA_DISCONNECTED', 'WhatsApp connection was lost. Restart WSadder to reconnect.');
const loggedOut = () => new WhatsAppError('WA_LOGGED_OUT',
  'WhatsApp logged this computer out. Run npm start again and scan the QR code to link it.');

function startupFailure(stage, browser, error) {
  const message = typeof error === 'string' ? error : error?.message || '';
  if (/ready timeout/i.test(message) || (stage === 'syncing' && !error)) {
    return new WhatsAppError('WA_SYNC_TIMEOUT', 'WhatsApp authenticated but did not finish syncing.');
  }
  if (/auth timeout|Waiting failed: \d+ms exceeded/i.test(message) || (stage === 'qr' && !error)) {
    return new WhatsAppError('WA_AUTH_TIMEOUT', 'WhatsApp did not finish authentication. The saved profile was kept.');
  }
  if (stage === 'syncing') {
    return new WhatsAppError('WA_STARTUP_FAILED', 'WhatsApp could not finish syncing.');
  }
  if (!browser && !/net::ERR_/i.test(message)) {
    return new WhatsAppError('WA_BROWSER_LAUNCH', 'Chrome could not start. Check its installation, sandbox support, and whether the WhatsApp profile is already open.');
  }
  if (/net::ERR_NETWORK_CHANGED/i.test(message)) {
    return new WhatsAppError('WA_NETWORK_CHANGED', 'The network changed during WhatsApp startup. Check the network connection.');
  }
  return new WhatsAppError(error ? 'WA_STARTUP_FAILED' : 'WA_STARTUP_TIMEOUT',
    error ? 'WhatsApp Web could not start.' : 'WhatsApp Web did not finish loading. The saved profile was kept.');
}

function canRetryStartup(stage, error) {
  return stage === 'starting' && /auth timeout|Waiting failed: \d+ms exceeded|already running|destroyed|Target closed|Page closed|timed out|net::ERR_/i
    .test(typeof error === 'string' ? error : error?.message || '');
}

function serializedId(wid) {
  if (typeof wid === 'string') return wid;
  return wid?._serialized || wid?.$1 || (wid?.user && wid?.server ? `${wid.user}@${wid.server}` : undefined);
}

const isGroupId = (id) => typeof id === 'string' && /^[\w-]+@g\.us$/.test(id);
const isContactId = (id) => typeof id === 'string' && /^\d+(?::\d+)?@(?:c\.us|lid)$/.test(id);

function groupSummaries(chats) {
  const byId = new Map();
  for (const chat of chats) {
    const id = serializedId(chat?.id);
    if (chat?.isGroup === true && isGroupId(id) && !byId.has(id)) {
      byId.set(id, { id, name: chatName(chat, id) });
    }
  }
  return [...byId.values()].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
}

function chatName(chat, id) {
  return typeof chat.name === 'string' && chat.name.trim() ? chat.name : id;
}

// These functions are serialized into the page by Puppeteer.
function readGroupSummaries() {
  const toArray = (collection) => {
    if (Array.isArray(collection)) return collection;
    const models = collection?.models || collection?._models || collection?.getModelsArray?.() ||
      collection?.getModels?.();
    return Array.isArray(models) ? models : [];
  };
  const groups = new Map();
  function add(source) {
    for (const item of toArray(source)) {
      const wid = item?.id || item?.wid || item?.groupId;
      const id = typeof wid === 'string' ? wid : wid?._serialized || wid?.$1 ||
        (wid?.user && wid?.server ? `${wid.user}@${wid.server}` : null);
      if (typeof id !== 'string' || !/@g\.us$/.test(id)) continue;
      const name = item.name || item.formattedTitle || item.__x_formattedTitle ||
        item.subject || item.groupMetadata?.subject || item.groupMetadata?.name;
      if (!groups.has(id) || (!groups.get(id).name && name)) {
        groups.set(id, { id, name, isGroup: true });
      }
    }
  }

  let collections;
  try {
    collections = window.require?.('WAWebCollections');
  } catch {
    // Some older WhatsApp Web builds expose the collections on Store.
  }
  add(collections?.Chat || window.Store?.Chat);
  add(collections?.GroupMetadata || collections?.WAWebGroupMetadataCollection || window.Store?.GroupMetadata);
  add(collections?.Contact || window.Store?.Contact);
  return [...groups.values()];
}

function readSocketState() {
  return window.require('WAWebSocketModel').Socket.state;
}

async function readLazyInviteCode(id) {
  const moduleName = 'WAWebMexFetchGroupInviteCodeJob';
  let job;
  try {
    job = window.require(moduleName);
  } catch {
    // The invite drawer loads this module on demand.
  }
  if (!job?.fetchMexGroupInviteCode) {
    await window.require('JSResourceForInteraction')('WAWebGroupInviteLinkDrawer.react').load();
    job = window.require(moduleName);
  }
  const result = await job.fetchMexGroupInviteCode(id);
  return result?.code ?? result;
}

function addStatus(code, raw) {
  const reportedCode = code ?? raw?.code ?? raw?.status;
  if (reportedCode === 419 || reportedCode === '419') return 'group-full';
  if (reportedCode === 429 || reportedCode === '429') return 'rate-limited';
  const message = typeof raw === 'string' ? raw : raw?.message || '';
  if (/no admin rights|not (?:an? )?admin|admin rights (?:are )?required/i.test(message)) return 'forbidden';
  if (/group is full|group full/i.test(message)) return 'group-full';
  if (/rate[- ]?limit|too many requests/i.test(message)) return 'rate-limited';
  return undefined;
}

function addResult(raw, contactId) {
  const entry = raw && Object.hasOwn(raw, contactId) ? raw[contactId] : null;
  if (entry?.isInviteV4Sent === true) return { code: null, status: 'unknown' };
  if (typeof entry?.shape === 'string') return { code: null, status: 'unparsed', shape: entry.shape.slice(0, 300) };
  const value = entry?.code ?? entry?.status;
  const code = typeof value === 'string' && /^\d{3}$/.test(value) ? Number(value) : value;
  const providerCode = Number.isInteger(code) && code >= 100 && code <= 599 ? code : null;
  const status = addStatus(providerCode, entry ?? raw);
  if (status) return { code: [419, 429].includes(providerCode) ? providerCode : null, status };
  if (providerCode === 403 && entry?.canSendPrivateInvite === true) {
    return { code: 403, status: 'invite-eligible' };
  }
  if ([200, 404, 408, 409, 417].includes(providerCode)) return { code: providerCode };
  return { code: providerCode, status: 'unknown' };
}

async function sendConfirmed(client, contactId, text, signal) {
  const updates = on(client, 'message_ack', { signal });
  const confirmed = ack => Number.isInteger(ack) && ack > 0;
  try {
    const message = await client.sendMessage(contactId, text, { sendSeen: false, waitUntilMsgSent: true });
    if (confirmed(message?.ack)) return;
    const id = serializedId(message?.id);
    if (message?.ack === 0 && id) {
      for await (const [changed, ack] of updates) {
        if (serializedId(changed?.id) !== id) continue;
        if (confirmed(ack)) return;
        if (ack === -1) break;
      }
    }
    throw new WhatsAppError('WA_MUTATION_UNCERTAIN', 'Sending WhatsApp message did not return a confirmation.');
  } finally {
    await updates.return();
  }
}

function transportLost(error) {
  return /Target closed|Page closed|Session closed|browser (?:has )?disconnected|Execution context was destroyed|Connection closed/i
    .test(typeof error === 'string' ? error : error?.message || '');
}

function openAttempt({ authDir, output, signal }, options) {
  const lifetime = new AbortController();
  const groups = new Map();
  const listeners = [];
  let stage = 'starting';
  let closePromise;
  let watchedBrowser;
  let watchedPage;
  let destroyedBrowser;
  let destruction;
  let removeAbortListener;
  let retryable = false;
  const client = options.createClient({ authDir, signal: lifetime.signal, watchBrowser });

  function listen(emitter, name, listener) {
    emitter.on(name, listener);
    listeners.push(() => emitter.off(name, listener));
  }

  function destroy() {
    if (!destruction || (client.pupBrowser && client.pupBrowser !== destroyedBrowser)) {
      destroyedBrowser = client.pupBrowser;
      destruction = withDeadline(() => client.destroy(), options.cleanupTimeoutMs,
        () => new WhatsAppError('WA_CLOSE_TIMEOUT', 'Chrome did not close in time.'))
        .catch((error) => {
          if (client.pupBrowser?.connected === false) return;
          if (error instanceof WhatsAppError) throw error;
          throw new WhatsAppError('WA_CLOSE_FAILED', 'Chrome could not be closed.');
        });
    }
    return destruction;
  }

  function close(reason = new WhatsAppError('WA_CLOSED', 'The WhatsApp session is closed.')) {
    if (!closePromise) {
      closePromise = Promise.resolve().then(destroy);
      lifetime.abort(reason);
      removeAbortListener?.[Symbol.dispose]();
      for (const remove of listeners.splice(0)) remove();
      groups.clear();
    }
    return closePromise;
  }

  function stop(reason) {
    void close(reason).catch(() => {});
  }

  function onDisconnect() {
    stop(disconnected());
  }

  function watchBrowser() {
    if (lifetime.signal.aborted) {
      void destroy().catch(() => {});
      return;
    }
    if (client.pupBrowser?.on && watchedBrowser !== client.pupBrowser) {
      watchedBrowser = client.pupBrowser;
      listen(watchedBrowser, 'disconnected', onDisconnect);
      if (watchedBrowser.connected === false) onDisconnect();
    }
    if (!lifetime.signal.aborted && client.pupPage?.on && watchedPage !== client.pupPage) {
      watchedPage = client.pupPage;
      listen(watchedPage, 'close', onDisconnect);
      listen(watchedPage, 'error', onDisconnect);
      if (watchedPage.isClosed?.()) onDisconnect();
    }
  }

  function assertConnected() {
    lifetime.signal.throwIfAborted();
    if (client.pupBrowser?.connected === false || client.pupPage?.isClosed?.()) {
      onDisconnect();
      lifetime.signal.throwIfAborted();
    }
  }

  async function perform(label, task, { mutation = false, fallback } = {}) {
    assertConnected();
    const timeout = new WhatsAppError(mutation ? 'WA_MUTATION_TIMEOUT' : 'WA_READ_TIMEOUT',
      mutation ? `${label} timed out. WhatsApp may have completed it.` : `${label} timed out.`);
    try {
      const result = await withDeadline(task, options.operationTimeoutMs, () => timeout, lifetime.signal);
      assertConnected();
      return result;
    } catch (error) {
      assertConnected();
      if (mutation && (error === timeout || error?.name === 'TimeoutError' ||
        /timed out|\btimeout\b/i.test(error?.message || error))) {
        stop(timeout);
        throw timeout;
      }
      if (transportLost(error)) {
        onDisconnect();
        assertConnected();
      }
      if (fallback) return fallback(error);
      if (error instanceof WhatsAppError) throw error;
      throw new WhatsAppError(mutation ? 'WA_MUTATION_UNCERTAIN' : 'WA_READ_FAILED',
        mutation ? `${label} did not return a confirmation.` : `${label} failed.`);
    }
  }

  async function exactChat(id, refresh = false) {
    assertConnected();
    if (!isGroupId(id)) throw new WhatsAppError('WA_GROUP_UNVERIFIED', 'The WhatsApp group ID is invalid.');
    if (!refresh && groups.has(id)) return groups.get(id);
    groups.delete(id);
    const chat = await perform('Reading WhatsApp group', () => client.getChatById(id));
    if (chat?.isGroup !== true || serializedId(chat.id) !== id) {
      throw new WhatsAppError('WA_GROUP_UNVERIFIED', 'WhatsApp did not return the exact requested group.');
    }
    return chat;
  }

  const session = {
    signal: lifetime.signal,
    async listGroups() {
      output('Loading WhatsApp groups...');
      const chats = await perform('Listing WhatsApp chats', () => client.getChats(), { fallback: () => null });
      const summaries = Array.isArray(chats) ? groupSummaries(chats) : null;
      if (summaries?.length) return summaries;
      return perform('Listing WhatsApp groups', async () => {
        const internalChats = await client.pupPage.evaluate(readGroupSummaries);
        if (!Array.isArray(internalChats)) throw new Error();
        return groupSummaries(internalChats);
      }, { fallback: summaries ? () => summaries : undefined });
    },
    async account() {
      assertConnected();
      const id = serializedId(client.info?.wid ?? client.info?.me);
      if (!isContactId(id)) {
        throw new WhatsAppError('WA_ACCOUNT_UNVERIFIED', 'WhatsApp did not identify the signed-in account.');
      }
      const name = client.info?.pushname;
      return typeof name === 'string' && name.trim() ? { id, name } : { id };
    },
    async getGroup(id) {
      const chat = await exactChat(id, true);
      const participants = chat.participants;
      const participantIds = Array.isArray(participants) ? Array.from(participants, (p) => serializedId(p?.id)) : null;
      if (!participantIds || !participantIds.every(isContactId)) {
        throw new WhatsAppError('WA_GROUP_UNVERIFIED', 'WhatsApp did not return the group participant list.');
      }
      assertConnected();
      groups.set(id, chat);
      return { id, name: chatName(chat, id), participantIds: [...new Set(participantIds)] };
    },
    async lookup(phone) {
      assertConnected();
      if (typeof phone !== 'string' || !/^\+?[1-9]\d{7,14}$/.test(phone)) {
        throw new WhatsAppError('WA_PHONE_INVALID', 'WhatsApp lookup requires an international phone number.');
      }
      const wid = await perform('Looking up WhatsApp contact', () => client.getNumberId(phone.replace(/^\+/, '')));
      if (wid === null) return null;
      const id = serializedId(wid);
      if (!isContactId(id)) {
        throw new WhatsAppError('WA_READ_FAILED', 'WhatsApp returned an invalid contact ID.');
      }
      return id;
    },
    async linkedId(contactId) {
      if (!isContactId(contactId)) throw new WhatsAppError('WA_CONTACT_INVALID', 'The WhatsApp contact ID is invalid.');
      const matches = await perform('Checking linked WhatsApp ID', () => client.getContactLidAndPhone([contactId]));
      const entry = Array.isArray(matches) ? matches[0] : null;
      return entry?.pn === contactId && isContactId(entry.lid) && entry.lid.endsWith('@lid') ? entry.lid : null;
    },
    async add(groupId, contactId) {
      if (!isContactId(contactId)) throw new WhatsAppError('WA_CONTACT_INVALID', 'The WhatsApp contact ID is invalid.');
      const chat = await exactChat(groupId);
      if (typeof chat.addParticipants !== 'function') {
        throw new WhatsAppError('WA_GROUP_UNVERIFIED', 'WhatsApp did not return an addable group.');
      }
      return perform('Adding WhatsApp contact', async () => {
        const raw = await chat.addParticipants([contactId], { autoSendInviteV4: false });
        return addResult(raw, contactId);
      }, {
        mutation: true,
        fallback(error) {
          const status = addStatus(null, error);
          if (status) return { code: null, status };
          throw new WhatsAppError('WA_MUTATION_UNCERTAIN', 'Adding WhatsApp contact did not return a confirmation.');
        },
      });
    },
    async getInviteLink(groupId) {
      const chat = await exactChat(groupId);
      const code = await perform('Reading WhatsApp invite code', () => chat.getInviteCode(), {
        fallback(error) {
          if (error instanceof WhatsAppError) throw error;
          if (typeof chat.getInviteCode === 'function' &&
            !/WAWebMexFetchGroupInviteCodeJob|fetchMexGroupInviteCode/i.test(error?.message || error)) {
            throw new WhatsAppError('WA_READ_FAILED', 'Reading WhatsApp invite code failed.');
          }
          return perform('Reading WhatsApp invite code', () => client.pupPage.evaluate(readLazyInviteCode, groupId));
        },
      });
      if (typeof code !== 'string' || !/^[A-Za-z0-9_-]+$/.test(code.trim())) {
        throw new WhatsAppError('WA_INVITE_UNAVAILABLE', 'WhatsApp did not return an invite code for the group.');
      }
      return `https://chat.whatsapp.com/${code.trim()}`;
    },
    async send(contactId, text) {
      if (!isContactId(contactId)) throw new WhatsAppError('WA_CONTACT_INVALID', 'The WhatsApp contact ID is invalid.');
      if (typeof text !== 'string' || !text.trim()) throw new WhatsAppError('WA_MESSAGE_INVALID', 'The WhatsApp message is empty.');
      await perform('Sending WhatsApp message', () => sendConfirmed(client, contactId, text, lifetime.signal), {
        mutation: true,
        fallback(error) {
          if (addStatus(null, error) !== 'rate-limited') {
            throw new WhatsAppError('WA_MUTATION_UNCERTAIN', 'Sending WhatsApp message did not return a confirmation.');
          }
          const limited = new WhatsAppError('WA_RATE_LIMITED', 'WhatsApp is limiting messages. No further sends will be attempted.');
          stop(limited);
          throw limited;
        },
      });
    },
    assertConnected,
    close: () => close(),
  };

  async function start() {
    let declareReady;
    const ready = new Promise((resolve) => { declareReady = resolve; });
    listen(client, 'qr', (qr) => {
      if (stage === 'syncing' || stage === 'ready') return onDisconnect();
      stage = 'qr';
      output('Open WhatsApp on your phone, then choose Settings > Linked devices > Link a device.');
      options.printQr(qr, output);
    });
    listen(client, 'loading_screen', (percent) => {
      if (stage !== 'ready' && Number.isFinite(percent) && percent >= 0 && percent <= 100) {
        output(`Loading WhatsApp Web... ${Math.round(percent)}%`);
      }
    });
    listen(client, 'authenticated', () => {
      if (stage === 'syncing' || stage === 'ready') return;
      stage = 'syncing';
      output('WhatsApp authenticated. Waiting for sync...');
    });
    listen(client, 'ready', () => {
      if (stage === 'ready') return;
      watchBrowser();
      if (lifetime.signal.aborted) return;
      stage = 'ready';
      output('WhatsApp Web is ready.');
      declareReady();
    });
    listen(client, 'auth_failure', () => stop(stage === 'ready' ? disconnected() :
      new WhatsAppError('WA_AUTH_FAILED', 'WhatsApp rejected authentication. The saved profile was kept.')));
    listen(client, 'disconnected', (reason) => {
      if (reason !== 'LOGOUT') return onDisconnect();
      if (stage === 'ready') return stop(loggedOut());
      // A revoked saved session logs out on load; the library goes on to show a fresh QR code.
      stage = 'starting';
      output('WhatsApp logged this computer out. Waiting for a new QR code...');
    });
    listen(client, 'change_state', (state) => {
      if (stage === 'ready' && (state === 'TIMEOUT' || state === 'CONFLICT')) onDisconnect();
    });
    if (signal?.aborted) stop(cancelled());
    else if (signal) removeAbortListener = addAbortListener(signal, () => stop(cancelled()));

    try {
      await withDeadline(() => {
        Promise.resolve().then(() => {
          lifetime.signal.throwIfAborted();
          return client.initialize();
        }).then(watchBrowser, (error) => {
          if (lifetime.signal.aborted) return watchBrowser();
          retryable = canRetryStartup(stage, error);
          stop(stage === 'ready' ? disconnected() : startupFailure(stage, client.pupBrowser, error));
        });
        return ready;
      }, options.startupTimeoutMs, () => startupFailure(stage, client.pupBrowser), lifetime.signal);
    } catch (error) {
      if (error?.code !== 'WA_STARTUP_TIMEOUT') throw error;
      // A linked device can connect and then wait on the phone for history indefinitely.
      const socket = await withDeadline(() => client.pupPage.evaluate(readSocketState), SOCKET_CHECK_MS,
        () => null, lifetime.signal).catch(() => null);
      if (socket !== 'CONNECTED') throw error;
      throw new WhatsAppError('WA_PHONE_SYNC', 'WhatsApp is connected but is still waiting for messages from your phone. ' +
        'Open WhatsApp on your phone, keep it online, and run WSadder again. ' +
        'If this keeps happening, remove this computer under Linked devices and link it again.');
    }
    assertConnected();
    return session;
  }

  return { start, close, canRetry: () => retryable };
}

async function connectWhatsApp({ authDir, output = console.log, signal } = {}, dependencies = {}) {
  const write = typeof output === 'function' ? output : (line) => output.write(`${line}\n`);
  const options = {
    createClient: createBrowserClient,
    printQr,
    maxStartupAttempts: 3,
    retryDelayMs: 1_000,
    startupTimeoutMs: 180_000,
    operationTimeoutMs: 30_000,
    cleanupTimeoutMs: 10_000,
    ...dependencies,
  };

  for (let n = 1; n <= options.maxStartupAttempts; n++) {
    if (signal?.aborted) throw cancelled();
    write(`Starting WhatsApp Web (attempt ${n}/${options.maxStartupAttempts})...`);
    let attempt;
    try {
      attempt = openAttempt({ authDir, output: write, signal }, options);
    } catch (error) {
      throw startupFailure('starting', null, error);
    }
    try {
      return await attempt.start();
    } catch (error) {
      const closed = await attempt.close(error).then(() => true, () => false);
      if (signal?.aborted) throw cancelled();
      if (!closed || !attempt.canRetry() || n >= options.maxStartupAttempts) throw error;
      write('WhatsApp Web could not start. Retrying...');
      await delay(options.retryDelayMs, undefined, { signal }).catch(() => { throw cancelled(); });
    }
  }
  throw new WhatsAppError('WA_STARTUP_FAILED', 'WhatsApp Web could not start.');
}

module.exports = { connectWhatsApp, createBrowserClient };
