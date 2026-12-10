// Fill these in after registering the app in Azure (see README).
window.APP_CONFIG = {
  // Application (client) ID from the Azure app registration
  clientId: '',
  // "organizations" for any school/work account, or your school's tenant ID
  tenant: 'organizations',
  // Public VAPID key for push notifications (make one on setup.html)
  vapidPublicKey: '',
  // Shown in the app only. The real send time is the cron line in .github/workflows/daily-reminder.yml
  reminderTimeLabel: '8:00 AM',
};
