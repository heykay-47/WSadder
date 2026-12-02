const fs = require('node:fs');
const path = require('node:path');
const { randomUUID } = require('node:crypto');
const example = require('../config.example.json');

function readJSON(file) {
  try {
    return JSON.parse(fs.readFileSync(file, 'utf8'));
  } catch (error) {
    if (error.code === 'ENOENT') return undefined;
    if (error instanceof SyntaxError) throw new Error(`Invalid JSON in ${path.basename(file)}.`);
    throw error;
  }
}

function writeNew(file, bytes) {
  fs.mkdirSync(path.dirname(file), { recursive: true, mode: 0o700 });
  const temp = `${file}.${randomUUID()}.tmp`;
  try {
    fs.writeFileSync(temp, bytes, { flag: 'wx', mode: 0o600, flush: true });
    fs.linkSync(temp, file);
  } finally {
    fs.rmSync(temp, { force: true });
  }
}

function writeSettings(file, settings) {
  fs.mkdirSync(path.dirname(file), { recursive: true, mode: 0o700 });
  const temp = `${file}.${randomUUID()}.tmp`;
  try {
    fs.writeFileSync(temp, JSON.stringify(settings, null, 2) + '\n', { mode: 0o600, flush: true });
    fs.renameSync(temp, file);
  } finally {
    fs.rmSync(temp, { force: true });
  }
}

function profileName(value = 'default') {
  if (!/^[a-z\d][a-z\d_-]{0,47}$/i.test(value)) {
    throw new Error('Use letters, numbers, underscores or hyphens for a profile name (up to 48 characters).');
  }
  return value.toLowerCase();
}

function validate(raw) {
  if (raw === null || Array.isArray(raw) || typeof raw !== 'object') {
    throw new Error('Settings must be a JSON object.');
  }
  const settings = {};
  for (const [key, fallback] of Object.entries(example)) {
    let value = raw[key] ?? fallback;
    if (key === 'defaultCountryCode' && Number.isInteger(value)) value = String(value);
    if (typeof value !== typeof fallback) throw new Error(`Invalid setting "${key}".`);
    settings[key] = value;
  }
  if (!Number.isSafeInteger(settings.delayMsBetweenAdds) ||
      settings.delayMsBetweenAdds < 0 || settings.delayMsBetweenAdds > 60000) {
    throw new Error('Set delayMsBetweenAdds to an integer between 0 and 60000.');
  }
  return settings;
}

function createSettingsStore(baseDir, home) {
  const profiles = path.join(home, 'profiles');
  const legacy = path.join(baseDir, 'config.json');
  const profilePath = name => path.join(profiles, `${profileName(name)}.json`);
  const legacyLogin = path.join(baseDir, '.wwebjs_auth');
  return {
    authDir: home === path.join(baseDir, '.wsadder') && fs.existsSync(legacyLogin)
      ? legacyLogin : path.join(home, 'auth'),
    load(name) {
      const local = readJSON(profilePath(name));
      const settings = local === undefined && name === 'default' ? readJSON(legacy) : local;
      return validate(settings === undefined ? example : settings);
    },
    save(name, settings) {
      writeSettings(profilePath(name), validate(settings));
    },
    migrate() {
      const file = profilePath('default');
      if (fs.existsSync(file)) return false;
      const raw = readJSON(legacy);
      if (raw === undefined) throw new Error('No legacy config.json was found.');
      try {
        writeNew(file, JSON.stringify(validate(raw), null, 2) + '\n');
        return true;
      } catch (error) {
        if (error.code === 'EEXIST') return false;
        throw error;
      }
    },
    list() {
      if (!fs.existsSync(profiles)) return ['default'];
      const names = fs.readdirSync(profiles, { withFileTypes: true })
        .filter(entry => entry.isFile() && /^[a-z\d][a-z\d_-]{0,47}\.json$/.test(entry.name))
        .map(entry => path.basename(entry.name, '.json'));
      return [...new Set(['default', ...names])].sort();
    },
  };
}

module.exports = { createSettingsStore, profileName, writeNew };
