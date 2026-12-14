'use strict';

const assert = require('node:assert/strict');
const { EventEmitter, getEventListeners } = require('node:events');
const test = require('node:test');
const { Client } = require('whatsapp-web.js');
const { TargetCloseError } = require('puppeteer-core/internal/common/Errors.js');
const { connectWhatsApp, createBrowserClient } = require('../lib/whatsapp-client');

const groupId = '100000000000000001@g.us';
const otherGroupId = '100000000000000002@g.us';
const phone = '15550100123';
const contactId = '123456789012345@lid';
const otherContactId = '15550100124@c.us';
const fakeInvite = 'SyntheticInviteToken';
const privateError = `synthetic provider details https://chat.whatsapp.com/${fakeInvite}`;
const wid = (id) => ({ _serialized: id });
const ready = (client) => client.emit('ready');
const neverSettles = () => new Promise(() => {});

class FakeClient extends EventEmitter {
  constructor(start = ready) {
    super();
    this.start = start;
    this.info = { wid: wid('15550100100@c.us'), pushname: 'Test organizer' };
    this.group = { id: wid(groupId), name: 'Workshop', isGroup: true, participants: [{ id: wid(contactId) }] };
    this.pupBrowser = new EventEmitter();
    this.pupBrowser.connected = true;
    this.pupPage = new EventEmitter();
    this.pupPage.evaluate = async () => { throw new Error(privateError); };
    this.destroyCalls = 0;
  }

  initialize() { return this.start(this); }
  async destroy() { this.destroyCalls++; }
  async getChatById() { return this.group; }
  async getChats() { return [this.group]; }
}

function connect(client, { dependencies, ...options } = {}) {
  return connectWhatsApp({ output: () => {}, ...options }, {
    createClient: () => client,
    maxStartupAttempts: 1,
    startupTimeoutMs: 500,
    operationTimeoutMs: 500,
    ...dependencies,
  });
}

function expectCode(code) {
  return (error) => {
    assert.equal(error.code, code);
    assert.doesNotMatch(error.message, new RegExp(fakeInvite));
    assert.equal(error.cause, undefined);
    return true;
  };
}

function deferred() {
  let resolve;
  let reject;
  const promise = new Promise((res, rej) => { resolve = res; reject = rej; });
  return { promise, resolve, reject };
}

test('the navigation check ignores target-close errors and propagates unrelated errors', async (t) => {
  const frame = { parentFrame: () => null, url: () => 'https://web.whatsapp.com/' };

  await t.test('page closes during evaluate', async () => {
    const client = new Client();
    const page = new EventEmitter();
    page.closed = false;
    page.isClosed = () => page.closed;
    page.evaluate = async () => {
      page.closed = true;
      const error = new Error('Protocol error (Runtime.callFunctionOn): Target closed');
      error.name = 'TargetCloseError';
      throw error;
    };
    client.pupPage = page;
    client._registerFramenavigatedHandler();

    const [onFrameNavigated] = page.listeners('framenavigated');
    await assert.doesNotReject(onFrameNavigated(frame));
  });

  await t.test('browser disconnects while the page reports open', async () => {
    const client = new Client();
    const page = new EventEmitter();
    page.isClosed = () => false;
    page.evaluate = async () => {
      const error = new Error('Protocol error (Runtime.callFunctionOn): Target closed');
      error.name = 'TargetCloseError';
      throw error;
    };
    client.pupBrowser = { connected: false };
    client.pupPage = page;
    client._registerFramenavigatedHandler();

    const [onFrameNavigated] = page.listeners('framenavigated');
    await assert.doesNotReject(onFrameNavigated(frame));
  });

  await t.test('page remains open during evaluate', async () => {
    const client = new Client();
    const page = new EventEmitter();
    page.isClosed = () => false;
    const error = new Error('synthetic page evaluation failure');
    page.evaluate = async () => { throw error; };
    client.pupPage = page;
    client._registerFramenavigatedHandler();

    const [onFrameNavigated] = page.listeners('framenavigated');
    await assert.rejects(onFrameNavigated(frame), (actual) => actual === error);
  });
});

test('a target closing during navigation does not crash before connection state updates', async () => {
  const client = new Client();
  const page = new EventEmitter();
  const pending = deferred();
  page.isClosed = () => false;
  page.evaluate = () => pending.promise;
  client.pupPage = page;
  client.pupBrowser = { connected: true };
  client._registerFramenavigatedHandler();
  const handler = page.listeners('framenavigated')[0];
  const result = handler({ parentFrame: () => null, url: () => 'https://web.whatsapp.com/' });
  pending.reject(new TargetCloseError('Protocol error (Runtime.callFunctionOn): Target closed'));
  await assert.doesNotReject(result);
});

test('authenticated and ready events in either order produce one session without a pre-ready group query', async (t) => {
  for (const order of [
    ['authenticated', 'authenticated', 'ready', 'ready'],
    ['ready', 'authenticated', 'ready'],
  ]) {
    await t.test(order.join(', '), async () => {
      const lines = [];
      const startup = deferred();
      const client = new FakeClient(() => startup.promise);
      const controller = new AbortController();
      let groupReads = 0;
      client.getChats = async () => { groupReads++; return [client.group]; };
      const connection = connect(client, { output: (line) => lines.push(line), signal: controller.signal });
      for (const event of order) client.emit(event);
      assert.equal(groupReads, 0);
      startup.resolve();

      const session = await connection;
      assert.deepEqual(await session.listGroups(), [{ id: groupId, name: 'Workshop' }]);
      assert.equal(groupReads, 1);
      assert.equal(lines.filter((line) => line.includes('is ready')).length, 1);
      await Promise.all([session.close(), session.close()]);
      assert.equal(client.destroyCalls, 1);
      assert.equal(getEventListeners(controller.signal, 'abort').length, 0);
      assert.equal(client.listenerCount('ready'), 0);
      assert.equal(client.pupBrowser.listenerCount('disconnected'), 0);
      assert.throws(() => session.assertConnected(), expectCode('WA_CLOSED'));
    });
  }
});

test('only a live, ready session resolves startup', async (t) => {
  await t.test('same-tick ready then disconnect', async () => {
    const client = new FakeClient((instance) => {
      instance.emit('ready');
      instance.emit('disconnected', privateError);
    });
    await assert.rejects(connect(client), expectCode('WA_DISCONNECTED'));
    assert.equal(client.destroyCalls, 1);
  });

  await t.test('authentication failure wins over stale ready', async () => {
    const client = new FakeClient((instance) => {
      instance.emit('auth_failure', privateError);
      instance.emit('ready');
    });
    await assert.rejects(connect(client), expectCode('WA_AUTH_FAILED'));
    assert.equal(client.destroyCalls, 1);
  });

  await t.test('QR and authenticated without ready time out at the sync stage', async () => {
    const lines = [];
    const client = new FakeClient((instance) => {
      instance.emit('qr', 'synthetic-raw-qr');
      instance.emit('authenticated');
      instance.emit('loading_screen', 40, privateError);
    });
    await assert.rejects(connect(client, {
      output: (line) => lines.push(line),
      dependencies: { startupTimeoutMs: 20, printQr: (_, write) => write('[QR drawing]') },
    }), expectCode('WA_SYNC_TIMEOUT'));
    assert.ok(lines.includes('[QR drawing]'));
    assert.ok(lines.some((line) => line.includes('40%')));
    assert.ok(lines.every((line) => !line.includes('synthetic-raw-qr') && !line.includes(fakeInvite)));
    assert.equal(client.destroyCalls, 1);
  });

  await t.test('waiting for a QR scan has its own timeout', async () => {
    const client = new FakeClient((instance) => instance.emit('qr', 'synthetic-raw-qr'));
    await assert.rejects(connect(client, {
      dependencies: { startupTimeoutMs: 20, printQr: () => {} },
    }), expectCode('WA_AUTH_TIMEOUT'));
    assert.equal(client.destroyCalls, 1);
  });

  for (const [state, code] of [['CONNECTED', 'WA_PHONE_SYNC'], ['OPENING', 'WA_STARTUP_TIMEOUT']]) {
    await t.test(`a load timeout with the socket ${state} fails with ${code}`, async () => {
      const lines = [];
      const client = new FakeClient(neverSettles);
      const previous = globalThis.window;
      globalThis.window = { require: (name) => name === 'WAWebSocketModel' ? { Socket: { state } } : undefined };
      client.pupPage.evaluate = async (read, ...args) => read(...args);
      try {
        await assert.rejects(connect(client, {
          output: (line) => lines.push(line),
          dependencies: { startupTimeoutMs: 20, maxStartupAttempts: 2, retryDelayMs: 0 },
        }), (error) => {
          expectCode(code)(error);
          if (code === 'WA_PHONE_SYNC') assert.match(error.message, /waiting for messages from your phone/);
          return true;
        });
      } finally {
        globalThis.window = previous;
      }
      assert.equal(lines.filter((line) => line.startsWith('Starting WhatsApp Web')).length, 1);
      assert.equal(client.destroyCalls, 1);
    });
  }

  await t.test('a launch error is distinct from authentication failure', async () => {
    const client = new FakeClient(() => { throw new Error(privateError); });
    client.pupBrowser = null;
    await assert.rejects(connect(client), expectCode('WA_BROWSER_LAUNCH'));
    assert.equal(client.destroyCalls, 1);
  });
});

test('transient startup retries are bounded and teardown precedes the next attempt', async () => {
  const lines = [];
  const clients = [];
  await assert.rejects(connectWhatsApp({
    authDir: '/synthetic/whatsapp-profile',
    output: (line) => lines.push(line),
  }, {
    createClient({ authDir }) {
      assert.equal(authDir, '/synthetic/whatsapp-profile');
      assert.ok(clients.every((client) => client.destroyCalls === 1));
      const client = new FakeClient(() => { throw new Error(`net::ERR_NETWORK_CHANGED ${privateError}`); });
      clients.push(client);
      return client;
    },
    maxStartupAttempts: 3,
    retryDelayMs: 0,
  }), expectCode('WA_NETWORK_CHANGED'));
  assert.equal(clients.length, 3);
  assert.ok(clients.every((client) => client.destroyCalls === 1 && !client.listenerCount('ready')));
  assert.ok(lines.every((line) => !line.includes(fakeInvite)));
});

test('a successful startup retry ignores late events on the previous client', async () => {
  const failed = new FakeClient(() => { throw new Error('Waiting failed: 60000ms exceeded'); });
  const connected = new FakeClient((instance) => {
    failed.emit('ready');
    failed.emit('disconnected', privateError);
    instance.emit('ready');
  });
  const queue = [failed, connected];
  const session = await connectWhatsApp({ output: () => {} }, {
    createClient: () => queue.shift(),
    retryDelayMs: 0,
  });
  assert.deepEqual(await session.account(), { id: '15550100100@c.us', name: 'Test organizer' });
  assert.equal(failed.destroyCalls, 1);
  await session.close();
});

test('aborting startup does not retry and closes a browser that appears after cancellation', async () => {
  const controller = new AbortController();
  const launched = deferred();
  const began = deferred();
  const client = new FakeClient(async () => {
    began.resolve();
    await launched.promise;
    client.pupBrowser = new EventEmitter();
  });
  client.pupBrowser = null;
  const connection = connect(client, { signal: controller.signal });
  await began.promise;
  controller.abort(privateError);
  await assert.rejects(connection, expectCode('WA_ABORTED'));
  assert.equal(client.destroyCalls, 1);
  launched.resolve();
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(client.destroyCalls, 2);
  assert.equal(getEventListeners(controller.signal, 'abort').length, 0);
});

test('listGroups uses public results and its read-only fallback returns display summaries', async () => {
  const client = new FakeClient();
  let internalReads = 0;
  client.getChats = async () => [client.group, client.group, {
    id: wid(otherGroupId), name: 'Workshop', isGroup: true,
  }, { id: wid(contactId), name: 'Contact', isGroup: false }];
  client.pupPage.evaluate = async (read) => {
    internalReads++;
    const fakeWindow = {
      require: () => ({
        Chat: { models: [{ id: wid(groupId), formattedTitle: 'Workshop' }, { id: wid(contactId), name: 'Contact' }] },
        GroupMetadata: { getModelsArray: () => [{ id: wid(otherGroupId), subject: 'Workshop' }] },
      }),
    };
    return Function('window', `return (${read.toString()})();`)(fakeWindow);
  };
  const session = await connect(client);
  const summaries = [{ id: groupId, name: 'Workshop' }, { id: otherGroupId, name: 'Workshop' }];
  assert.deepEqual(await session.listGroups(), summaries);
  assert.equal(internalReads, 0);
  client.getChats = async () => { throw new Error(privateError); };
  assert.deepEqual(await session.listGroups(), summaries);
  assert.equal(internalReads, 1);
  client.getChats = async () => [];
  client.pupPage.evaluate = async () => [];
  assert.deepEqual(await session.listGroups(), []);
  await session.close();
});

test('account, getGroup and lookup return verified IDs or safe errors', async () => {
  const client = new FakeClient();
  client.getNumberId = async (number) => {
    assert.equal(number, phone);
    return { user: '123456789012345', server: 'lid' };
  };
  const session = await connect(client);
  assert.deepEqual(await session.account(), { id: '15550100100@c.us', name: 'Test organizer' });
  assert.deepEqual(await session.getGroup(groupId), { id: groupId, name: 'Workshop', participantIds: [contactId] });
  assert.equal(await session.lookup(`+${phone}`), contactId);
  client.getNumberId = async () => null;
  assert.equal(await session.lookup(phone), null);
  client.getNumberId = async () => ({ _serialized: groupId });
  await assert.rejects(session.lookup(phone), expectCode('WA_READ_FAILED'));
  await assert.rejects(session.getGroup(otherGroupId), expectCode('WA_GROUP_UNVERIFIED'));
  client.group.isGroup = false;
  await assert.rejects(session.getGroup(groupId), expectCode('WA_GROUP_UNVERIFIED'));
  client.group.isGroup = true;
  client.group.participants = undefined;
  await assert.rejects(session.getGroup(groupId), expectCode('WA_GROUP_UNVERIFIED'));
  client.info = {};
  await assert.rejects(session.account(), expectCode('WA_ACCOUNT_UNVERIFIED'));
  await session.close();
});

test('add disables provider invites and only trusts codes keyed by the exact contact', async () => {
  const client = new FakeClient();
  let response;
  client.group.addParticipants = async (ids, options) => {
    assert.deepEqual(ids, [contactId]);
    assert.equal(options.autoSendInviteV4, false);
    if (response instanceof Error) throw response;
    return response;
  };
  const session = await connect(client);

  for (const [raw, expected] of [
    [{ [contactId]: { code: 200, message: privateError } }, { code: 200 }],
    [{ [contactId]: { status: '409' } }, { code: 409 }],
    [{ [contactId]: { code: 403 } }, { code: 403, status: 'unknown' }],
    [{ [contactId]: { code: 403, canSendPrivateInvite: true } }, { code: 403, status: 'invite-eligible' }],
    [{ [contactId]: { code: 403, isInviteV4Sent: true } }, { code: null, status: 'unknown' }],
    [{ [contactId]: { code: 400 } }, { code: 400, status: 'unknown' }],
    [{ [otherContactId]: { code: 200 } }, { code: null, status: 'unknown' }],
    [{ code: 403 }, { code: null, status: 'unknown' }],
    [{ status: 429 }, { code: null, status: 'rate-limited' }],
    ['AddParticipantsError: You have no admin rights to add a participant to a group', { code: null, status: 'forbidden' }],
    [{ [contactId]: { code: 403, message: 'You are not an admin' } }, { code: null, status: 'forbidden' }],
    [{ [contactId]: { code: 419 } }, { code: 419, status: 'group-full' }],
    [{ [contactId]: { code: 429 } }, { code: 429, status: 'rate-limited' }],
    [new Error(`Too many requests: ${privateError}`), { code: null, status: 'rate-limited' }],
    [privateError, { code: null, status: 'unknown' }],
  ]) {
    response = raw;
    assert.deepEqual(await session.add(groupId, contactId), expected);
  }
  response = new Error(privateError);
  await assert.rejects(session.add(groupId, contactId), expectCode('WA_MUTATION_UNCERTAIN'));
  await assert.rejects(session.add(otherGroupId, contactId), expectCode('WA_GROUP_UNVERIFIED'));
  await session.close();
});

test('getInviteLink tries the lazy module only when the public module is unavailable', async () => {
  const client = new FakeClient();
  let drawerLoads = 0;
  const calls = [];
  client.group.getInviteCode = async () => fakeInvite;
  client.pupPage.evaluate = async (read, id) => {
    const fakeWindow = {
      require(name) {
        if (name === 'JSResourceForInteraction') {
          return () => ({ load: async () => { drawerLoads++; } });
        }
        if (!drawerLoads) throw new Error('module not ready');
        return { fetchMexGroupInviteCode: async (chatId) => {
          calls.push(chatId);
          return { code: fakeInvite };
        } };
      },
    };
    return Function('window', 'id', `return (${read.toString()})(id);`)(fakeWindow, id);
  };
  const session = await connect(client);
  assert.equal(await session.getInviteLink(groupId), `https://chat.whatsapp.com/${fakeInvite}`);
  assert.equal(drawerLoads, 0);
  client.group.getInviteCode = async () => { throw new Error('Unknown module WAWebMexFetchGroupInviteCodeJob'); };
  assert.equal(await session.getInviteLink(groupId), `https://chat.whatsapp.com/${fakeInvite}`);
  assert.equal(drawerLoads, 1);
  assert.deepEqual(calls, [groupId]);
  client.group.getInviteCode = async () => { throw new Error(privateError); };
  await assert.rejects(session.getInviteLink(groupId), expectCode('WA_READ_FAILED'));
  client.group.getInviteCode = async () => `https://example.invalid/${fakeInvite}`;
  await assert.rejects(session.getInviteLink(groupId), expectCode('WA_INVITE_UNAVAILABLE'));
  assert.deepEqual(calls, [groupId]);
  await session.close();
});

test('a disconnected browser invalidates pending writes and never retries them', async () => {
  const client = new FakeClient();
  const sent = deferred();
  let sends = 0;
  client.sendMessage = (id, text, options) => {
    sends++;
    assert.equal(id, contactId);
    assert.equal(text, 'Test invitation');
    assert.equal(options.waitUntilMsgSent, true);
    assert.equal(options.sendSeen, false);
    sent.resolve();
    return neverSettles();
  };
  const session = await connect(client);
  const write = session.send(contactId, 'Test invitation');
  await sent.promise;
  client.pupBrowser.emit('disconnected', privateError);
  await assert.rejects(write, expectCode('WA_DISCONNECTED'));
  assert.throws(() => session.assertConnected(), expectCode('WA_DISCONNECTED'));
  await assert.rejects(session.send(contactId, 'Test invitation'), expectCode('WA_DISCONNECTED'));
  await session.close();
  assert.equal(sends, 1);
  assert.equal(client.destroyCalls, 1);
});

test('add and send timeouts close the session without starting another write', async (t) => {
  for (const operation of ['add', 'send']) {
    await t.test(operation, async () => {
      const client = new FakeClient();
      let writes = 0;
      const mutate = () => {
        writes++;
        return neverSettles();
      };
      client.group.addParticipants = mutate;
      client.sendMessage = mutate;
      const session = await connect(client, { dependencies: { operationTimeoutMs: 20 } });
      const write = operation === 'add'
        ? () => session.add(groupId, contactId)
        : () => session.send(contactId, 'Test invitation');
      await assert.rejects(write(), expectCode('WA_MUTATION_TIMEOUT'));
      assert.throws(() => session.assertConnected(), expectCode('WA_MUTATION_TIMEOUT'));
      await assert.rejects(write(), expectCode('WA_MUTATION_TIMEOUT'));
      await session.close();
      assert.equal(writes, 1);
      assert.equal(client.destroyCalls, 1);
    });
  }
});

test('a provider-reported send timeout is fatal and cannot leak provider details', async () => {
  const client = new FakeClient();
  client.sendMessage = async () => { throw new Error(`Protocol timed out: ${privateError}`); };
  const session = await connect(client);
  await assert.rejects(session.send(contactId, 'Test invitation'), expectCode('WA_MUTATION_TIMEOUT'));
  assert.throws(() => session.assertConnected(), expectCode('WA_MUTATION_TIMEOUT'));
  await session.close();
  assert.equal(client.destroyCalls, 1);
});

test('a successful send resolves without exposing the provider response', async () => {
  const client = new FakeClient();
  client.sendMessage = async () => ({ ack: 1, rawData: privateError });
  const session = await connect(client);
  assert.equal(await session.send(contactId, 'Test invitation'), undefined);
  session.assertConnected();
  await session.close();
});

test('pending sends wait for the matching server acknowledgement', async () => {
  const client = new FakeClient();
  client.sendMessage = async () => {
    client.emit('message_ack', { id: 'different-message' }, 1);
    client.emit('message_ack', { id: 'our-message' }, 0);
    client.emit('message_ack', { id: 'our-message' }, 1);
    return { id: 'our-message', ack: 0 };
  };
  const session = await connect(client);
  assert.equal(await session.send(contactId, 'Test invitation'), undefined);
  assert.equal(client.listenerCount('message_ack'), 0);
  await session.close();
});

test('a pending or missing acknowledgement is never recorded as sent', async () => {
  for (const [message, code] of [[{ id: 'our-message', ack: 0 }, 'WA_MUTATION_TIMEOUT'], [{}, 'WA_MUTATION_UNCERTAIN']]) {
    const client = new FakeClient();
    client.sendMessage = async () => {
      client.emit('message_ack', { id: 'some-other-message' }, 1);
      return message;
    };
    const session = await connect(client, { dependencies: { operationTimeoutMs: 20 } });
    await assert.rejects(session.send(contactId, 'Test invitation'), expectCode(code));
    assert.equal(client.listenerCount('message_ack'), 0);
    await session.close();
  }
});

test('a main-frame route change keeps a ready session open', async () => {
  const client = new FakeClient();
  const session = await connect(client);
  client.pupPage.emit('framenavigated', { parentFrame: () => null, url: () => 'https://web.whatsapp.com/' });
  session.assertConnected();
  assert.equal(client.destroyCalls, 0);
  client.emit('disconnected', 'LOGOUT');
  assert.throws(() => session.assertConnected(), expectCode('WA_LOGGED_OUT'));
  await session.close();
});

test('a new QR, socket timeout, page crash, or cancellation closes a ready session', async (t) => {
  for (const cause of ['qr', 'change_state', 'crash', 'abort']) {
    await t.test(cause, async () => {
      const controller = new AbortController();
      const client = new FakeClient();
      const session = await connect(client, { signal: controller.signal });
      if (cause === 'abort') controller.abort(privateError);
      else if (cause === 'crash') client.pupPage.emit('error', new Error(privateError));
      else client.emit(cause, cause === 'change_state' ? 'TIMEOUT' : 'new-qr');
      assert.throws(() => session.assertConnected(), expectCode(cause === 'abort' ? 'WA_ABORTED' : 'WA_DISCONNECTED'));
      await session.close();
      assert.equal(client.destroyCalls, 1);
      assert.equal(getEventListeners(controller.signal, 'abort').length, 0);
    });
  }
});

test('the add reply parser finds the participant result under any wrapper key', async () => {
  const { LoadUtils } = require('whatsapp-web.js/src/util/Injected/Utils');
  let reply;
  const modules = {
    WAWebWidToJid: { widToGroupJid: (id) => id, widToUserJid: (id) => id },
    WASmaxGroupsAddParticipantsRPC: { sendAddParticipantsRPC: async () => reply },
  };
  const previous = globalThis.window;
  globalThis.window = { require: (name) => modules[name] ?? {} };
  try {
    LoadUtils();
    const parse = (value) => { reply = value; return window.WWebJS.getAddParticipantsRpcResult('group', 'user'); };
    const success = (key, mixins) => ({ name: 'AddParticipantsResponseSuccess', value: { addParticipant: [{ [key]: { value: { addParticipantsParticipantMixins: mixins } } }] } });
    const original = 'addParticipantsParticipantAddedOrNonRegisteredWaUserParticipantErrorLidResponseMixinGroup';
    assert.equal((await parse(success(original, { value: {} }))).code, 200);
    const added = await parse({ name: 'AddParticipantsResponseSuccess', value: { addParticipant: [{ [original]: {
      name: 'AddParticipantsParticipantAddedResponse',
      value: { jid: 'user', joinTime: 1, phoneNumberMixin: { phoneNumber: 'user' }, usernameAttMixin: null, addParticipantsParticipantMixins: null },
    } }] } });
    assert.equal(added.code, 200);
    assert.equal(added.shape, undefined);
    const refused = await parse(success('someOtherMixinGroup', { name: 'ParticipantRequestCodeCanBeSent', value: { error: '403', addRequestCode: 'c' } }));
    assert.equal(refused.code, 403);
    assert.equal(refused.name, 'ParticipantRequestCodeCanBeSent');
    const unknown = await parse({ name: 'AddParticipantsResponseSuccess', value: { addParticipant: [{ unexpectedKey: {} }] } });
    assert.equal(unknown.code, undefined);
    assert.equal(unknown.shape, 'AddParticipantsResponseSuccess:{unexpectedKey{}}');
    const nested = await parse({ name: 'AddParticipantsResponseSuccess', value: { addParticipant: [{ k: { name: 'Variant', value: { other: { error: '403' } } } }] } });
    assert.equal(nested.shape, 'AddParticipantsResponseSuccess:{k<Variant>{value{other{error}}}}');
    modules.WASmaxGroupsAddParticipantsRPC.sendAddParticipantsRPC = async () => { throw new Error('send failed'); };
    assert.equal((await parse(null)).code, 400);
  } finally {
    globalThis.window = previous;
  }
});

test('an unreadable add reply reaches the runner as unparsed, with its shape', async () => {
  const client = new FakeClient();
  client.group.addParticipants = async () => ({ [contactId]: { code: undefined, shape: 'AddParticipantsResponseSuccess:otherMixin' } });
  const session = await connect(client);
  assert.deepEqual(await session.add(groupId, contactId), { code: null, status: 'unparsed', shape: 'AddParticipantsResponseSuccess:otherMixin' });
  await session.close();
});

test('Chrome launches without Puppeteer signal handlers, so WSadder owns Ctrl+C', async (t) => {
  const fs = require('node:fs');
  const os = require('node:os');
  const path = require('node:path');
  const puppeteer = require('puppeteer');
  const authDir = fs.mkdtempSync(path.join(os.tmpdir(), 'wsadder-auth-'));
  const original = puppeteer.launch;
  t.after(() => {
    puppeteer.launch = original;
    fs.rmSync(authDir, { recursive: true, force: true });
  });
  let launched;
  const stopLaunch = new Error('launch stopped by test');
  puppeteer.launch = async (options) => {
    launched = options;
    throw stopLaunch;
  };
  const client = createBrowserClient({ authDir, signal: new AbortController().signal, watchBrowser: () => {} });
  await assert.rejects(client.initialize(), (error) => error === stopLaunch);
  assert.equal(launched.handleSIGINT, false);
  assert.equal(launched.handleSIGTERM, false);
  assert.equal(launched.handleSIGHUP, false);
});

test('a WhatsApp logout runs through the library handler without crashing', async (t) => {
  const fs = require('node:fs');
  const os = require('node:os');
  const path = require('node:path');
  const authDir = fs.mkdtempSync(path.join(os.tmpdir(), 'wsadder-auth-'));
  t.after(() => fs.rmSync(authDir, { recursive: true, force: true }));
  const unhandled = [];
  const onUnhandled = (reason) => unhandled.push(reason);
  process.on('unhandledRejection', onUnhandled);
  t.after(() => process.off('unhandledRejection', onUnhandled));
  const logoutFrame = { parentFrame: () => null, url: () => 'https://web.whatsapp.com/?post_logout=1' };
  const settle = () => new Promise((resolve) => setImmediate(resolve));

  function start({ onInitialized, onInject }) {
    const page = new EventEmitter();
    page.evaluate = async () => false;
    page.isClosed = () => false;
    let client;
    const lines = [];
    const connection = connectWhatsApp({ authDir, output: (line) => lines.push(line) }, {
      maxStartupAttempts: 1, startupTimeoutMs: 2_000, cleanupTimeoutMs: 500, printQr: () => {},
      createClient: (args) => {
        client = createBrowserClient({ ...args, authDir });
        client.destroy = async () => {};
        client.inject = async () => onInject(client);
        client.initialize = async () => {
          await client.authStrategy.beforeBrowserInitialized();
          client.pupBrowser = Object.assign(new EventEmitter(), { connected: true });
          client.pupPage = page;
          await client.authStrategy.afterBrowserInitialized();
          client._registerFramenavigatedHandler();
          onInitialized(client);
        };
        return client;
      },
    });
    return { connection, lines, logout: () => page.emit('framenavigated', logoutFrame) };
  }

  await t.test('before ready, the library goes on to a fresh QR code', async () => {
    let linked;
    const attempt = start({
      onInitialized: () => attempt.logout(),
      onInject: (client) => {
        client.emit('qr', 'fresh-qr');
        linked = () => client.emit('ready');
      },
    });
    await settle();
    assert.ok(attempt.lines.some((line) => /logged this computer out/i.test(line)));
    assert.ok(attempt.lines.some((line) => line.includes('Link a device')));
    linked();
    const session = await attempt.connection;
    session.assertConnected();
    await session.close();
    assert.deepEqual(unhandled, []);
  });

  await t.test('after ready, the session stops with a logout error', async () => {
    const attempt = start({ onInitialized: (client) => client.emit('ready'), onInject: () => {} });
    const session = await attempt.connection;
    attempt.logout();
    await settle();
    assert.throws(() => session.assertConnected(), (error) => error.code === 'WA_LOGGED_OUT' &&
      error.message === 'WhatsApp logged this computer out. Run npm start again and scan the QR code to link it.');
    await session.close();
    assert.deepEqual(unhandled, []);
  });
});
