// Service worker. GitHub Actions sends an empty "wake up" push once a day; this builds the
// notification from the assignment list the app saved the last time it was open.
self.addEventListener('install', () => self.skipWaiting());
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()));

function idbGet(key) {
  return new Promise((resolve) => {
    const req = indexedDB.open('inbox-assignments', 1);
    req.onupgradeneeded = () => req.result.createObjectStore('kv');
    req.onerror = () => resolve(null);
    req.onsuccess = () => {
      const get = req.result.transaction('kv').objectStore('kv').get(key);
      get.onsuccess = () => resolve(get.result || null);
      get.onerror = () => resolve(null);
    };
  });
}

function formatDue(iso) {
  if (!iso) return 'no due date';
  const d = new Date(iso);
  if (d < Date.now()) return 'overdue';
  return 'due ' + d.toLocaleString('en-US', { weekday: 'short', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' });
}

async function buildReminder() {
  const cached = await idbGet('assignments');
  if (!cached) {
    return { title: 'Check your assignments', body: 'Open the app to load your Teams assignments.' };
  }
  const items = cached.items || [];
  if (items.length === 0) {
    return { title: 'All caught up 🎉', body: 'No outstanding Teams assignments.' };
  }
  const lines = items.slice(0, 4).map((a) => `• ${a.title} — ${formatDue(a.due)}`);
  if (items.length > 4) lines.push(`…and ${items.length - 4} more`);
  return {
    title: `${items.length} assignment${items.length === 1 ? '' : 's'} to turn in`,
    body: lines.join('\n'),
  };
}

async function showReminder(override) {
  const r = override?.title ? override : await buildReminder();
  return self.registration.showNotification(r.title, {
    body: r.body || '',
    icon: 'icon-192.png',
    badge: 'icon-192.png',
    tag: 'daily-assignments',
    renotify: true,
    data: { url: self.registration.scope },
  });
}

self.addEventListener('push', (event) => {
  let payload = {};
  try {
    payload = event.data ? event.data.json() : {};
  } catch { /* empty or plain-text push */ }
  event.waitUntil(showReminder(payload));
});

self.addEventListener('message', (event) => {
  if (event.data?.type === 'preview') event.waitUntil(showReminder());
});

self.addEventListener('notificationclick', (event) => {
  event.notification.close();
  const url = event.notification.data?.url || self.registration.scope;
  event.waitUntil(
    self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then((wins) => {
      const win = wins.find((w) => w.url.startsWith(self.registration.scope));
      return win ? win.focus() : self.clients.openWindow(url);
    })
  );
});
