// Tiny JSON-file persistence for the MSAL token cache, push subscriptions and VAPID keys.
const fs = require('fs');
const path = require('path');

const DATA_DIR = path.join(__dirname, '..', 'data');
fs.mkdirSync(DATA_DIR, { recursive: true });

function file(name) {
  return path.join(DATA_DIR, name);
}

function readJson(name, fallback) {
  try {
    return JSON.parse(fs.readFileSync(file(name), 'utf8'));
  } catch {
    return fallback;
  }
}

function writeJson(name, value) {
  const tmp = file(name + '.tmp');
  fs.writeFileSync(tmp, JSON.stringify(value, null, 2), { mode: 0o600 });
  fs.renameSync(tmp, file(name));
}

// MSAL cache plugin: keeps refresh tokens on disk so the daily job can run while you're away.
const tokenCachePlugin = {
  async beforeCacheAccess(ctx) {
    try {
      ctx.tokenCache.deserialize(fs.readFileSync(file('token-cache.json'), 'utf8'));
    } catch {
      /* no cache yet */
    }
  },
  async afterCacheAccess(ctx) {
    if (ctx.cacheHasChanged) {
      fs.writeFileSync(file('token-cache.json'), ctx.tokenCache.serialize(), { mode: 0o600 });
    }
  },
};

// Push subscriptions keyed by MSAL homeAccountId.
function getSubscriptions() {
  return readJson('subscriptions.json', {});
}

function addSubscription(accountId, sub) {
  const all = getSubscriptions();
  const list = (all[accountId] || []).filter((s) => s.endpoint !== sub.endpoint);
  list.push(sub);
  all[accountId] = list;
  writeJson('subscriptions.json', all);
}

function removeSubscription(accountId, endpoint) {
  const all = getSubscriptions();
  if (!all[accountId]) return;
  all[accountId] = all[accountId].filter((s) => s.endpoint !== endpoint);
  if (all[accountId].length === 0) delete all[accountId];
  writeJson('subscriptions.json', all);
}

function removeAccount(accountId) {
  const all = getSubscriptions();
  delete all[accountId];
  writeJson('subscriptions.json', all);
}

module.exports = {
  readJson,
  writeJson,
  tokenCachePlugin,
  getSubscriptions,
  addSubscription,
  removeSubscription,
  removeAccount,
};
