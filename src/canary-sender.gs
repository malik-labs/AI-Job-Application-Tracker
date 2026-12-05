/**
 * JOB TRACKER: FORWARDING TEST SENDER
 * -------------------------------------
 * Paste this into a NEW Apps Script project while signed in to a DIFFERENT
 * Google account from the tracker (NOT the tracker's Gmail). Gmail silently drops
 * emails that leave an account and come back to it, so the test has to start
 * somewhere else.
 *
 * Every 3 hours it emails your job inbox. Outlook forwards it to the tracker's
 * Gmail. If a test stops arriving, the tracker knows forwarding has paused and
 * alerts you on Discord (only between 09:30 and midnight).
 *
 * Setup: paste, save, choose `setupCanary` in the function picker, click Run,
 * and allow the permissions. That's it.
 */
const JOB_INBOX = 'your-job-inbox@hotmail.com';   // your job email address
const TAG = '[JT-CANARY]';                  // must match CANARY_TAG in the tracker
const EVERY_HOURS = 3;                      // must match CANARY_EVERY_HOURS in the tracker

function sendCanary() {
  const when = Utilities.formatDate(new Date(), 'Europe/London', 'EEE d MMM, HH:mm');
  GmailApp.sendEmail(JOB_INBOX, TAG + ' Forwarding check ' + when,
    'Automatic forwarding test from your job tracker (' + when + ').\n' +
    'Safe to ignore or delete. The tracker bins its copy automatically.');
  // keep this account's Sent folder tidy: bin old test emails
  GmailApp.search('in:sent subject:"' + TAG + '" older_than:2d', 0, 100).forEach(t => t.moveToTrash());
}

function setupCanary() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'sendCanary') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendCanary').timeBased().everyHours(EVERY_HOURS).create();
  sendCanary();   // send the first one straight away
  Logger.log('Forwarding test is set up: one email now, then every ' + EVERY_HOURS + ' hours.');
}
