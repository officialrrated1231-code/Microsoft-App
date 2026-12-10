/* global msal */
const $ = (id) => document.getElementById(id);
const CFG = window.APP_CONFIG || {};
const REFRESH_MS = 60_000; // re-check every minute so things read/turned in elsewhere vanish too
const SCOPES = ['User.Read', 'Mail.ReadWrite', 'EduAssignments.Read', 'EduRoster.ReadBasic'];
const GRAPH = 'https://graph.microsoft.com/v1.0';
const DONE_STATES = new Set(['submitted', 'returned', 'excused']);

let pca;
let account;

// ---------- Microsoft sign-in (runs entirely in the browser) ----------
async function initAuth() {
  pca = await msal.createStandardPublicClientApplication({
    auth: {
      clientId: CFG.clientId,
      authority: `https://login.microsoftonline.com/${CFG.tenant || 'organizations'}`,
      redirectUri: new URL('redirect.html', location.href).href,
    },
    cache: { cacheLocation: 'localStorage' },
  });
  const result = await pca.handleRedirectPromise();
  account = result?.account || pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (account) pca.setActiveAccount(account);
}

function signIn() {
  return pca.loginRedirect({ scopes: SCOPES, prompt: 'select_account', redirectStartPage: location.href });
}

async function signOut() {
  await idbSet('assignments', null);
  await pca.logoutRedirect({ account, postLogoutRedirectUri: new URL('./', location.href).href });
}

async function getToken() {
  try {
    const r = await pca.acquireTokenSilent({ scopes: SCOPES, account });
    return r.accessToken;
  } catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError) {
      await pca.acquireTokenRedirect({ scopes: SCOPES, account, redirectStartPage: location.href });
    }
    throw e;
  }
}

// ---------- Microsoft Graph ----------
async function graph(path, options = {}) {
  const token = await getToken();
  const res = await fetch(path.startsWith('http') ? path : GRAPH + path, {
    ...options,
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json', ...(options.headers || {}) },
  });
  if (!res.ok) {
    let msg = res.statusText;
    try {
      msg = (await res.json()).error?.message || msg;
    } catch { /* not JSON */ }
    throw Object.assign(new Error(msg), { status: res.status });
  }
  return res.status === 204 ? null : res.json();
}

// Unread inbox mail, newest first. Read mail drops out of this query by itself.
async function fetchUnreadEmails() {
  const q = new URLSearchParams({
    $filter: 'isRead eq false',
    $orderby: 'receivedDateTime desc',
    $top: '30',
    $select: 'id,subject,from,receivedDateTime,bodyPreview,webLink,importance',
  });
  const data = await graph(`/me/mailFolders/inbox/messages?${q}`);
  return data.value.map((m) => ({
    id: m.id,
    subject: m.subject || '(no subject)',
    from: m.from?.emailAddress?.name || m.from?.emailAddress?.address || 'Unknown sender',
    received: m.receivedDateTime,
    preview: m.bodyPreview,
    webLink: m.webLink,
    important: m.importance === 'high',
  }));
}

function markEmailRead(id) {
  return graph(`/me/messages/${encodeURIComponent(id)}`, { method: 'PATCH', body: JSON.stringify({ isRead: true }) });
}

// Published Teams assignments you haven't turned in, soonest due first.
async function fetchAssignments() {
  let url = '/education/me/assignments?$expand=submissions&$top=100';
  const all = [];
  while (url) {
    const data = await graph(url);
    all.push(...data.value);
    url = data['@odata.nextLink'];
  }
  const classes = await graph('/education/me/classes?$select=id,displayName')
    .then((d) => Object.fromEntries(d.value.map((c) => [c.id, c.displayName])))
    .catch(() => ({}));

  return all
    .filter((a) => a.status === 'assigned')
    .map((a) => ({
      id: a.id,
      title: a.displayName,
      className: classes[a.classId] || '',
      due: a.dueDateTime,
      assigned: a.assignedDateTime,
      webUrl: a.webUrl,
      submissionStatus: a.submissions?.[0]?.status || 'working',
    }))
    .filter((a) => !DONE_STATES.has(a.submissionStatus))
    .sort((x, y) => {
      const dx = x.due ? Date.parse(x.due) : Infinity;
      const dy = y.due ? Date.parse(y.due) : Infinity;
      return dx !== dy ? dx - dy : Date.parse(y.assigned || 0) - Date.parse(x.assigned || 0);
    });
}

// ---------- Small IndexedDB store shared with the service worker ----------
function idb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open('inbox-assignments', 1);
    req.onupgradeneeded = () => req.result.createObjectStore('kv');
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}
async function idbSet(key, value) {
  const db = await idb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction('kv', 'readwrite');
    tx.objectStore('kv').put(value, key);
    tx.oncomplete = resolve;
    tx.onerror = () => reject(tx.error);
  });
}

// ---------- UI helpers ----------
function toast(msg) {
  const t = $('toast');
  t.textContent = msg;
  t.hidden = false;
  clearTimeout(toast._t);
  toast._t = setTimeout(() => (t.hidden = true), 3500);
}

function esc(s) {
  return String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function relTime(iso) {
  const m = Math.round((Date.now() - Date.parse(iso)) / 60000);
  if (m < 1) return 'now';
  if (m < 60) return `${m}m`;
  const h = Math.round(m / 60);
  if (h < 24) return `${h}h`;
  const d = Math.round(h / 24);
  if (d < 7) return `${d}d`;
  return new Date(iso).toLocaleDateString(undefined, { month: 'short', day: 'numeric' });
}

function dueLabel(iso) {
  if (!iso) return { text: 'No due date', tag: '' };
  const due = new Date(iso);
  const hours = (due - Date.now()) / 3.6e6;
  const text = 'Due ' + due.toLocaleString(undefined, { weekday: 'short', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' });
  if (hours < 0) return { text, tag: '<span class="tag overdue">Overdue</span>' };
  if (hours < 48) return { text, tag: '<span class="tag soon">Soon</span>' };
  return { text, tag: '' };
}

function vanish(li, countEl, listEl, emptyText) {
  li.classList.add('leaving');
  setTimeout(() => {
    li.remove();
    const n = listEl.querySelectorAll('.item').length;
    countEl.textContent = n;
    if (n === 0) listEl.innerHTML = `<li class="empty ok">${emptyText}</li>`;
  }, 350);
}

// Only rebuild a list when its items changed, so refreshes don't flicker.
function render(listEl, countEl, items, build, emptyText) {
  countEl.textContent = items.length;
  const sig = items.map((i) => i.id).join('|');
  if (listEl.dataset.sig === sig) return;
  listEl.dataset.sig = sig;
  if (items.length === 0) {
    listEl.innerHTML = `<li class="empty ok">${emptyText}</li>`;
    return;
  }
  listEl.innerHTML = '';
  for (const item of items) listEl.appendChild(build(item));
}

// ---------- Assignments ----------
function buildAssignment(a) {
  const li = document.createElement('li');
  li.className = 'item';
  const due = dueLabel(a.due);
  li.innerHTML = `
    <div class="title">${esc(a.title)}${due.tag}</div>
    <div class="meta">${esc(due.text)}</div>
    <div class="sub">${esc(a.className || 'Teams')}${a.submissionStatus === 'reassigned' ? ' · Returned for revision' : ''}</div>`;
  li.title = 'Open in Teams';
  li.addEventListener('click', () => a.webUrl && window.open(a.webUrl, '_blank', 'noopener'));
  return li;
}

async function loadAssignments() {
  try {
    const items = await fetchAssignments();
    render($('assignments'), $('assignCount'), items, buildAssignment, 'Nothing left to turn in 🎉');
    // Saved for the daily notification, which the service worker builds from this list.
    idbSet('assignments', { items, savedAt: new Date().toISOString() }).catch(() => {});
  } catch (e) {
    $('assignments').dataset.sig = '';
    $('assignCount').textContent = '–';
    $('assignments').innerHTML = `<li class="empty">Couldn't load assignments: ${esc(e.message)}<br><small>Teams assignments need a school (Microsoft 365 Education) account.</small></li>`;
  }
}

// ---------- Email ----------
function buildEmail(m) {
  const li = document.createElement('li');
  li.className = 'item email';
  li.innerHTML = `
    <div class="title">${esc(m.from)}${m.important ? '<span class="tag high">!</span>' : ''}</div>
    <div class="meta">${relTime(m.received)}</div>
    <button class="done" title="Mark as read">✓ Read</button>
    <div class="sub"><strong>${esc(m.subject)}</strong> — ${esc(m.preview)}</div>`;

  const markRead = async () => {
    vanish(li, $('emailCount'), $('emails'), 'Inbox zero — no unread mail ✨');
    $('emails').dataset.sig = '';
    try {
      await markEmailRead(m.id);
    } catch (e) {
      toast("Couldn't mark as read: " + e.message);
      loadEmails();
    }
  };
  li.querySelector('.done').addEventListener('click', (ev) => {
    ev.stopPropagation();
    markRead();
  });
  // Opening an email in Outlook counts as reading it.
  li.addEventListener('click', () => {
    if (m.webLink) window.open(m.webLink, '_blank', 'noopener');
    markRead();
  });
  return li;
}

async function loadEmails() {
  try {
    render($('emails'), $('emailCount'), await fetchUnreadEmails(), buildEmail, 'Inbox zero — no unread mail ✨');
  } catch (e) {
    $('emails').dataset.sig = '';
    $('emailCount').textContent = '–';
    $('emails').innerHTML = `<li class="empty">Couldn't load email: ${esc(e.message)}</li>`;
  }
}

async function refresh() {
  await Promise.all([loadAssignments(), loadEmails()]);
  $('updated').textContent = 'Updated ' + new Date().toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
}

// ---------- Push notifications ----------
function urlBase64ToUint8Array(base64) {
  const pad = '='.repeat((4 - (base64.length % 4)) % 4);
  const raw = atob((base64 + pad).replace(/-/g, '+').replace(/_/g, '/'));
  return Uint8Array.from([...raw].map((c) => c.charCodeAt(0)));
}

async function setupPush() {
  const bar = $('notifyBar');
  bar.hidden = false;
  const reg = await navigator.serviceWorker.register('sw.js');

  if (!('PushManager' in window) || !('Notification' in window)) {
    $('notifyText').textContent =
      'This browser can’t receive push notifications. On iPhone/iPad: tap Share → Add to Home Screen, then open the app from there.';
    $('enablePush').hidden = true;
    return;
  }
  if (!CFG.vapidPublicKey) {
    $('notifyText').innerHTML = 'To turn this on, add a push key to <code>config.js</code> (see <a href="setup.html">setup</a>).';
    $('enablePush').hidden = true;
    return;
  }

  const update = async () => {
    const sub = await reg.pushManager.getSubscription();
    const on = !!sub && Notification.permission === 'granted';
    $('enablePush').hidden = on || Notification.permission === 'denied';
    for (const id of ['testPush', 'copySub', 'disablePush', 'subHelp']) $(id).hidden = !on;
    $('notifyText').textContent = on
      ? `On — one reminder every day at about ${CFG.reminderTimeLabel || '8:00 AM'}.`
      : Notification.permission === 'denied'
        ? 'Notifications are blocked for this site. Allow them in your browser settings, then reload.'
        : `Get one notification every day at about ${CFG.reminderTimeLabel || '8:00 AM'} listing what's still due.`;
  };

  $('enablePush').onclick = async () => {
    if ((await Notification.requestPermission()) !== 'granted') return update();
    await reg.pushManager.getSubscription() ||
      (await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: urlBase64ToUint8Array(CFG.vapidPublicKey) }));
    $('subHelp').open = true;
    toast('Notifications allowed. One more step below.');
    update();
  };

  $('copySub').onclick = async () => {
    const sub = await reg.pushManager.getSubscription();
    await navigator.clipboard.writeText(JSON.stringify(sub));
    toast('Device code copied. Paste it into the PUSH_SUBSCRIPTIONS secret.');
  };

  $('disablePush').onclick = async () => {
    const sub = await reg.pushManager.getSubscription();
    if (sub) await sub.unsubscribe();
    toast('Daily reminder turned off on this device');
    update();
  };

  // Shows the same notification the daily reminder will, right now, on this device.
  $('testPush').onclick = async () => {
    reg.active?.postMessage({ type: 'preview' });
    toast('Preview notification shown');
  };

  update();
}

// ---------- Boot ----------
function show(view) {
  for (const id of ['notConfigured', 'signedOut', 'signedIn']) $(id).hidden = id !== view;
  $('userActions').hidden = view !== 'signedIn';
}

async function boot() {
  if (!CFG.clientId) return show('notConfigured');
  $('signInBtn').onclick = () => signIn();
  $('signOutBtn').onclick = () => signOut();

  try {
    await initAuth();
  } catch (e) {
    show('signedOut');
    $('signInError').hidden = false;
    $('signInError').textContent = 'Sign-in problem: ' + e.message;
    return;
  }
  if (!account) return show('signedOut');

  show('signedIn');
  $('who').textContent = account.name || account.username || '';
  $('refreshBtn').onclick = () => refresh();
  refresh();
  setInterval(() => document.visibilityState === 'visible' && refresh(), REFRESH_MS);
  document.addEventListener('visibilitychange', () => document.visibilityState === 'visible' && refresh());
  if ('serviceWorker' in navigator) setupPush().catch((e) => console.warn('Push setup failed', e));
}

boot();
