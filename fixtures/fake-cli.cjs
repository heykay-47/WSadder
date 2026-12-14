const fs = require('node:fs');
const { runCLI } = require('../index');

const answers = JSON.parse(process.env.FIXTURE_ANSWERS || '[]');
const scenario = JSON.parse(process.env.FIXTURE_SCENARIO || '{}');
const groups = ['test-group@g.us', 'same-name@g.us'].map(id => ({
  id, name: 'Example group', participantIds: scenario.members || [],
}));

function record(kind, fields) {
  fs.appendFileSync('provider.jsonl', JSON.stringify({ kind, ...fields }) + '\n');
}

const session = {
  account: async () => ({ id: scenario.account || '12025559999@c.us', name: 'Fixture account' }),
  listGroups: async () => groups,
  async getGroup(id) {
    const match = groups.find(group => group.id === id);
    if (!match) throw new Error('Group not found.');
    return match;
  },
  lookup: async phone => `${phone}@c.us`,
  linkedId: async contact => scenario.links?.[contact] || null,
  async add(group, contact) {
    record('add', { group, contact });
    if (scenario.holdOnAdd) {
      process.stdout.write('Fixture is waiting for release.\n');
      await new Promise(resolve => process.stdin.once('data', resolve));
      process.stdin.pause();
    }
    const phone = contact.split('@')[0];
    if (scenario.noAnswer?.includes(phone)) return { code: null, status: 'unknown' };
    if (scenario.unparsed?.includes(phone)) return { code: null, status: 'unparsed', shape: 'AddParticipantsResponseSuccess:otherMixin' };
    return { code: scenario.codes?.[phone] ?? 200, status: scenario.inviteEligible?.includes(phone) ? 'invite-eligible' : undefined };
  },
  async getInviteLink(group) {
    record('invite-link', { group });
    return 'https://chat.whatsapp.com/FakeFixtureLink';
  },
  async send(contact, text) {
    record('send', { contact, text });
    if (scenario.crashOnSend) process.kill(process.pid, 'SIGKILL');
  },
  assertConnected() {},
  async close() {},
};

runCLI(process.argv.slice(2), {
  interactive: true,
  ask: async prompt => {
    process.stdout.write(prompt + '\n');
    return answers.shift() ?? null;
  },
  connect: async () => session,
}).catch(error => {
  console.error(error.message);
  process.exitCode = 1;
});
