// Run once a day by .github/workflows/daily-reminder.yml.
// Sends a push to each saved device; the device's service worker fills in the assignment list.
const webpush = require('web-push');

const { VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY, PUSH_SUBSCRIPTIONS, VAPID_SUBJECT } = process.env;

if (!VAPID_PUBLIC_KEY || !VAPID_PRIVATE_KEY || !PUSH_SUBSCRIPTIONS) {
  console.log('Push secrets not set yet (VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY, PUSH_SUBSCRIPTIONS). Nothing to send.');
  process.exit(0);
}

// Accepts one subscription, a JSON array of them, or one per line.
function parseSubscriptions(raw) {
  const text = raw.trim();
  try {
    const parsed = JSON.parse(text);
    return Array.isArray(parsed) ? parsed : [parsed];
  } catch {
    return text.split(/\r?\n/).filter((l) => l.trim()).map((l) => JSON.parse(l));
  }
}

(async () => {
  webpush.setVapidDetails(VAPID_SUBJECT || 'mailto:noreply@example.com', VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY);
  const subs = parseSubscriptions(PUSH_SUBSCRIPTIONS);
  let ok = 0;
  for (const [i, sub] of subs.entries()) {
    try {
      await webpush.sendNotification(sub, '', { TTL: 60 * 60 * 12, urgency: 'normal' });
      ok++;
    } catch (e) {
      const gone = e.statusCode === 404 || e.statusCode === 410;
      console.error(`Device ${i + 1}: ${gone ? 'no longer subscribed; remove it from PUSH_SUBSCRIPTIONS' : `failed (${e.statusCode || e.message})`}`);
    }
  }
  console.log(`Reminder sent to ${ok} of ${subs.length} device(s).`);
  if (ok === 0) process.exit(1);
})();
