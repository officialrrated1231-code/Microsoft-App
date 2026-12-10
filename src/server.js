require('dotenv').config();
const path = require('path');
const crypto = require('crypto');
const express = require('express');
const session = require('express-session');
const cron = require('node-cron');
const webpush = require('web-push');
const msal = require('@azure/msal-node');

const store = require('./store');
const graph = require('./graph');

const {
  AZURE_CLIENT_ID,
  AZURE_CLIENT_SECRET,
  AZURE_TENANT_ID = 'common',
  BASE_URL = 'http://localhost:3000',
  PORT = 3000,
  SESSION_SECRET,
  REMINDER_TIME = '08:00',
  TZ,
  VAPID_SUBJECT = 'mailto:admin@example.com',
} = process.env;

if (!AZURE_CLIENT_ID || !AZURE_CLIENT_SECRET) {
  console.error('Missing AZURE_CLIENT_ID / AZURE_CLIENT_SECRET. Copy .env.example to .env and fill it in (see README).');
  process.exit(1);
}

const SCOPES = ['User.Read', 'Mail.ReadWrite', 'EduAssignments.Read', 'EduRoster.ReadBasic', 'offline_access'];
const REDIRECT_URI = `${BASE_URL}/auth/redirect`;

// ---------- MSAL (Microsoft sign-in) ----------
const msalClient = new msal.ConfidentialClientApplication({
  auth: {
    clientId: AZURE_CLIENT_ID,
    clientSecret: AZURE_CLIENT_SECRET,
    authority: `https://login.microsoftonline.com/${AZURE_TENANT_ID}`,
  },
  cache: { cachePlugin: store.tokenCachePlugin },
});

async function getToken(accountId) {
  const account = await msalClient.getTokenCache().getAccountByHomeId(accountId);
  if (!account) throw Object.assign(new Error('Not signed in'), { status: 401 });
  const result = await msalClient.acquireTokenSilent({ account, scopes: SCOPES });
  return result.accessToken;
}

// ---------- Web Push (VAPID keys generated once and saved) ----------
let vapid = store.readJson('vapid.json', null);
if (!vapid) {
  vapid = webpush.generateVAPIDKeys();
  store.writeJson('vapid.json', vapid);
}
webpush.setVapidDetails(VAPID_SUBJECT, vapid.publicKey, vapid.privateKey);

// ---------- Express ----------
const app = express();
app.set('trust proxy', 1);
app.use(express.json());
app.use(
  session({
    secret: SESSION_SECRET || crypto.randomBytes(32).toString('hex'),
    resave: false,
    saveUninitialized: false,
    cookie: {
      httpOnly: true,
      sameSite: 'lax',
      secure: BASE_URL.startsWith('https'),
      maxAge: 1000 * 60 * 60 * 24 * 30,
    },
  })
);
app.use(express.static(path.join(__dirname, '..', 'public')));

// ----- Auth -----
app.get('/auth/signin', async (req, res, next) => {
  try {
    req.session.authState = crypto.randomBytes(16).toString('hex');
    const url = await msalClient.getAuthCodeUrl({
      scopes: SCOPES,
      redirectUri: REDIRECT_URI,
      state: req.session.authState,
      prompt: 'select_account',
    });
    res.redirect(url);
  } catch (e) {
    next(e);
  }
});

app.get('/auth/redirect', async (req, res, next) => {
  try {
    if (!req.query.code || req.query.state !== req.session.authState) {
      return res.status(400).send(`Sign-in failed: ${req.query.error_description || 'invalid state'}`);
    }
    const result = await msalClient.acquireTokenByCode({
      code: req.query.code,
      scopes: SCOPES,
      redirectUri: REDIRECT_URI,
    });
    delete req.session.authState;
    req.session.accountId = result.account.homeAccountId;
    res.redirect('/');
  } catch (e) {
    next(e);
  }
});

app.get('/auth/signout', async (req, res) => {
  const id = req.session.accountId;
  if (id) {
    const cache = msalClient.getTokenCache();
    const account = await cache.getAccountByHomeId(id);
    if (account) await cache.removeAccount(account);
    store.removeAccount(id);
  }
  req.session.destroy(() => res.redirect('/'));
});

// ----- API -----
function requireAuth(req, res, next) {
  if (!req.session.accountId) return res.status(401).json({ error: 'Not signed in' });
  next();
}

const api = (fn) => async (req, res) => {
  try {
    const token = await getToken(req.session.accountId);
    res.json(await fn(token, req));
  } catch (e) {
    const status = e.status || (e instanceof msal.InteractionRequiredAuthError ? 401 : 500);
    if (status >= 500) console.error(e);
    res.status(status).json({ error: e.message });
  }
};

app.get('/api/me', requireAuth, api((t) => graph.getMe(t)));
app.get('/api/emails', requireAuth, api((t) => graph.getUnreadEmails(t)));
app.post('/api/emails/:id/read', requireAuth, api(async (t, req) => {
  await graph.markEmailRead(t, req.params.id);
  return { ok: true };
}));
app.get('/api/assignments', requireAuth, api((t) => graph.getOutstandingAssignments(t)));

app.get('/api/push/key', (req, res) => res.json({ publicKey: vapid.publicKey, reminderTime: REMINDER_TIME }));

app.post('/api/push/subscribe', requireAuth, (req, res) => {
  const sub = req.body;
  if (!sub?.endpoint || !sub?.keys) return res.status(400).json({ error: 'Bad subscription' });
  store.addSubscription(req.session.accountId, sub);
  res.json({ ok: true });
});

app.post('/api/push/unsubscribe', requireAuth, (req, res) => {
  store.removeSubscription(req.session.accountId, req.body?.endpoint);
  res.json({ ok: true });
});

app.post('/api/push/test', requireAuth, async (req, res) => {
  try {
    const sent = await sendReminder(req.session.accountId);
    res.json({ ok: true, sent });
  } catch (e) {
    res.status(500).json({ error: e.message });
  }
});

// ---------- Daily reminder ----------
function formatDue(iso) {
  if (!iso) return 'no due date';
  const d = new Date(iso);
  return 'due ' + d.toLocaleString('en-US', { weekday: 'short', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' });
}

async function sendReminder(accountId) {
  const subs = store.getSubscriptions()[accountId] || [];
  if (subs.length === 0) return 0;

  const token = await getToken(accountId);
  const assignments = await graph.getOutstandingAssignments(token);

  const payload =
    assignments.length === 0
      ? { title: 'All caught up 🎉', body: 'No outstanding Teams assignments today.' }
      : {
          title: `${assignments.length} assignment${assignments.length === 1 ? '' : 's'} to turn in`,
          body: assignments
            .slice(0, 4)
            .map((a) => `• ${a.title} — ${formatDue(a.due)}`)
            .join('\n') + (assignments.length > 4 ? `\n…and ${assignments.length - 4} more` : ''),
        };
  payload.url = '/';

  let sent = 0;
  for (const sub of subs) {
    try {
      await webpush.sendNotification(sub, JSON.stringify(payload));
      sent++;
    } catch (e) {
      // 404/410 = the browser dropped this subscription; forget it.
      if (e.statusCode === 404 || e.statusCode === 410) store.removeSubscription(accountId, sub.endpoint);
      else console.error('Push failed:', e.statusCode, e.body || e.message);
    }
  }
  return sent;
}

async function sendAllReminders() {
  for (const accountId of Object.keys(store.getSubscriptions())) {
    try {
      const n = await sendReminder(accountId);
      console.log(`Daily reminder sent to ${n} device(s) for ${accountId.slice(0, 8)}…`);
    } catch (e) {
      console.error(`Daily reminder failed for ${accountId.slice(0, 8)}…:`, e.message);
    }
  }
}

const [hh, mm] = REMINDER_TIME.split(':').map(Number);
cron.schedule(`${mm || 0} ${hh} * * *`, sendAllReminders, TZ ? { timezone: TZ } : {});

app.use((err, req, res, _next) => {
  console.error(err);
  res.status(500).send('Something went wrong: ' + err.message);
});

app.listen(PORT, () => {
  console.log(`Microsoft App running at ${BASE_URL} (port ${PORT})`);
  console.log(`Daily assignment reminder at ${REMINDER_TIME}${TZ ? ' ' + TZ : ''}`);
});
