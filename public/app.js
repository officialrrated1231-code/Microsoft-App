const $ = (id) => document.getElementById(id);
const REFRESH_MS = 60_000; // re-check every minute so things read/turned in elsewhere vanish too

let reminderTime = '08:00';

async function api(path, options) {
  const res = await fetch(path, { credentials: 'same-origin', ...options });
  if (res.status === 401) throw Object.assign(new Error('signed out'), { signedOut: true });
  const body = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(body.error || res.statusText);
  return body;
}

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
  const diff = Date.now() - Date.parse(iso);
  const m = Math.round(diff / 60000);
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

// Removes an item with a slide-out, then updates the counter.
function vanish(li, countEl, listEl, emptyText) {
  li.classList.add('leaving');
  setTimeout(() => {
    li.remove();
    const n = listEl.querySelectorAll('.item').length;
    countEl.textContent = n;
    if (n === 0) listEl.innerHTML = `<li class="empty ok">${emptyText}</li>`;
  }, 350);
}

// Only touch the DOM when the set of items changed, so the list doesn't flicker on refresh.
function render(listEl, countEl, items, key, build, emptyText) {
  const sig = items.map((i) => i.id).join('|');
  countEl.textContent = items.length;
  if (listEl.dataset.sig === sig && key !== 'force') return;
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
    const items = await api('/api/assignments');
    render($('assignments'), $('assignCount'), items, '', buildAssignment, 'Nothing left to turn in 🎉');
  } catch (e) {
    if (e.signedOut) throw e;
    $('assignments').dataset.sig = '';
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
      await api(`/api/emails/${encodeURIComponent(m.id)}/read`, { method: 'POST' });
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
    const items = await api('/api/emails');
    render($('emails'), $('emailCount'), items, '', buildEmail, 'Inbox zero — no unread mail ✨');
  } catch (e) {
    if (e.signedOut) throw e;
    $('emails').dataset.sig = '';
    $('emails').innerHTML = `<li class="empty">Couldn't load email: ${esc(e.message)}</li>`;
  }
}

async function refresh() {
  try {
    await Promise.all([loadAssignments(), loadEmails()]);
    $('updated').textContent = 'Updated ' + new Date().toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
  } catch (e) {
    if (e.signedOut) showSignedOut();
  }
}

// ---------- Push notifications ----------
function urlBase64ToUint8Array(base64) {
  const pad = '='.repeat((4 - (base64.length % 4)) % 4);
  const raw = atob((base64 + pad).replace(/-/g, '+').replace(/_/g, '/'));
  return Uint8Array.from([...raw].map((c) => c.charCodeAt(0)));
}

function prettyTime(hhmm) {
  const [h, m] = hhmm.split(':').map(Number);
  const d = new Date();
  d.setHours(h, m || 0);
  return d.toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' });
}

async function setupPush() {
  const bar = $('notifyBar');
  if (!('serviceWorker' in navigator) || !('PushManager' in window)) {
    bar.hidden = false;
    $('notifyText').textContent =
      'This browser can’t receive push notifications. On iPhone/iPad, tap Share → Add to Home Screen, then open the app from there.';
    $('enablePush').hidden = true;
    return;
  }
  const reg = await navigator.serviceWorker.register('/sw.js');
  const { publicKey, reminderTime: rt } = await api('/api/push/key');
  reminderTime = rt;
  bar.hidden = false;

  const update = async () => {
    const sub = await reg.pushManager.getSubscription();
    const on = !!sub && Notification.permission === 'granted';
    $('enablePush').hidden = on || Notification.permission === 'denied';
    $('testPush').hidden = !on;
    $('disablePush').hidden = !on;
    $('notifyText').textContent = on
      ? `On — you'll get one reminder every day at ${prettyTime(reminderTime)}.`
      : Notification.permission === 'denied'
        ? 'Notifications are blocked for this site. Allow them in your browser settings, then reload.'
        : `Get one notification every day at ${prettyTime(reminderTime)} listing what's still due.`;
    if (on) {
      // Keep the server's copy current (subscriptions can rotate).
      api('/api/push/subscribe', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(sub) }).catch(() => {});
    }
  };

  $('enablePush').onclick = async () => {
    const perm = await Notification.requestPermission();
    if (perm !== 'granted') return update();
    const sub =
      (await reg.pushManager.getSubscription()) ||
      (await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: urlBase64ToUint8Array(publicKey) }));
    await api('/api/push/subscribe', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(sub) });
    toast('Daily reminder turned on');
    update();
  };

  $('disablePush').onclick = async () => {
    const sub = await reg.pushManager.getSubscription();
    if (sub) {
      await api('/api/push/unsubscribe', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ endpoint: sub.endpoint }) });
      await sub.unsubscribe();
    }
    toast('Daily reminder turned off');
    update();
  };

  $('testPush').onclick = async () => {
    try {
      const r = await api('/api/push/test', { method: 'POST' });
      toast(r.sent ? 'Test notification sent' : 'No devices subscribed');
    } catch (e) {
      toast('Test failed: ' + e.message);
    }
  };

  update();
}

// ---------- Boot ----------
function showSignedOut() {
  $('signedIn').hidden = true;
  $('userActions').hidden = true;
  $('signedOut').hidden = false;
}

async function boot() {
  try {
    const me = await api('/api/me');
    $('who').textContent = me.displayName || me.mail || me.userPrincipalName || '';
    $('signedOut').hidden = true;
    $('signedIn').hidden = false;
    $('userActions').hidden = false;
  } catch {
    return showSignedOut();
  }

  $('refreshBtn').onclick = () => refresh();
  refresh();
  setInterval(() => document.visibilityState === 'visible' && refresh(), REFRESH_MS);
  document.addEventListener('visibilitychange', () => document.visibilityState === 'visible' && refresh());
  setupPush().catch((e) => console.warn('Push setup failed', e));
}

boot();
