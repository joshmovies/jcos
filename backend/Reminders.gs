/**
 * Reminders for JCOS (added 18 Dec 2026). This file loads after Code.gs and hooks into it,
 * so Code.gs stays unchanged. Set a reminder in JCOS (Add › Reminder, Ask or a Talk call) and
 * JCOS alerts the phone at that time, repeating every 2 minutes (up to 5 times) until tapped.
 */
var LAST_REMINDERS = [];

// ---------- Reminders: JCOS's own alert at the time he sets ----------
/** Set from Add › Reminder, the chat or a Talk call. Saved in Script properties (REMINDERS); a one-off timer fires at the
 *  earliest one, the alert repeats every 2 minutes (up to 5 times) until he taps it, and talkCheckins re-checks every 15 minutes. */
function remList_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('REMINDERS') || '[]'); } catch (e) { return []; } }
function remSave_(list) {
  var open = list.filter(function (r) { return r.status === 'Open' || r.status === 'Sent'; });
  var closed = list.filter(function (r) { return r.status !== 'Open' && r.status !== 'Sent'; }).slice(-20);
  PropertiesService.getScriptProperties().setProperty('REMINDERS', JSON.stringify(open.concat(closed)));
}
function reminderGet_(id) { return remList_().filter(function (r) { return r.id === id; })[0] || null; }
function reminderAdd_(title, start) {
  var st = Utilities.parseDate(String(start).slice(0, 16), TZ, "yyyy-MM-dd'T'HH:mm"), now = Date.now();
  if (isNaN(st.getTime())) throw new Error('the time was not clear');
  if (st.getTime() < now - 5 * 60000) throw new Error('that time has already passed');
  var r = {id: 'r' + now.toString(36) + Math.floor(Math.random() * 1296).toString(36), title: String(title).split('\n')[0].trim().slice(0, 120),
    due: st.getTime(), start: Utilities.formatDate(st, TZ, "yyyy-MM-dd'T'HH:mm"), when: Utilities.formatDate(st, TZ, 'EEE d MMM, h:mm a'), status: 'Open', tries: 0};
  var list = remList_(); list.push(r); remSave_(list);
  try { // also on his calendar as a record, with no calendar alert (the JCOS alert is the one that rings)
    var ev = CalendarApp.getDefaultCalendar().createEvent('Reminder: ' + r.title, st, new Date(st.getTime() + 10 * 60000), {description: 'Set in JCOS. The JCOS alert rings at this time.'});
    ev.removeAllReminders();
  } catch (e) { Logger.log('Reminder calendar copy: ' + e); }
  reminderSchedule_();
  return r;
}
function reminderSchedule_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'reminderFire') ScriptApp.deleteTrigger(t); });
  var next = remList_().filter(function (r) { return r.status === 'Open'; }).map(function (r) { return r.due; }).sort(function (a, b) { return a - b; })[0];
  if (next) ScriptApp.newTrigger('reminderFire').timeBased().at(new Date(Math.max(next, Date.now() + 60000))).create();
}
/** Runs at each reminder's time (one-off timer). Sends every reminder that is due, then sets the timer for the next one. */
function reminderFire() {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var list = remList_(), now = Date.now();
    list.forEach(function (r) {
      if (r.status !== 'Open' || r.due > now + 60000) return;
      var link = JCOS_URL + '?remind=' + r.id, body = r.title + ' (' + r.when.replace(/^.*, /, '') + '). Tap to stop the alert.';
      if (push_('⏰ Reminder', body, link, 'rem-' + r.id) > 0) {
        r.status = 'Sent'; r.sent = now;
        checkinRepeatStart_('rem-' + r.id, '⏰ Reminder', body, link);
      } else {
        r.tries = (r.tries || 0) + 1; // tried again by the 15-minute check
        if (r.tries >= 4) r.status = 'Failed';
        Logger.log('Reminder ' + r.id + ' not delivered (try ' + r.tries + ')');
      }
    });
    remSave_(list);
  } finally { lock.releaseLock(); }
  reminderSchedule_();
}
function reminderSweep_() {
  var now = Date.now();
  if (remList_().some(function (r) { return r.status === 'Open' && r.due <= now; })) reminderFire();
}
function reminderClose_(id, status) {
  if (!id) return {ok: false, error: 'not_found'};
  var lock = LockService.getScriptLock(), hit = null; lock.waitLock(10000);
  try {
    var list = remList_();
    list.forEach(function (r) { if (r.id === id && (r.status === 'Open' || r.status === 'Sent')) { r.status = status; hit = r; } });
    if (!hit) { var old = list.filter(function (r) { return r.id === id; })[0]; return old ? {ok: true, reminder: old} : {ok: false, error: 'not_found'}; }
    remSave_(list);
  } finally { lock.releaseLock(); }
  checkinAck_('rem-' + id);
  if (status === 'Cancelled') reminderSchedule_();
  return {ok: true, reminder: hit};
}
function reminderUpcoming_() {
  return remList_().filter(function (r) { return r.status === 'Open' || r.status === 'Sent'; }).sort(function (a, b) { return a.due - b.due; })
    .map(function (r) { return {id: r.id, title: r.title, start: r.start, when: r.when, status: r.status}; });
}
/** Editor test: sets a reminder 2 minutes from now. Lock your phone and wait. */
function testReminder() {
  var r = reminderAdd_('TEST: JCOS reminder works', Utilities.formatDate(new Date(Date.now() + 2 * 60000), TZ, "yyyy-MM-dd'T'HH:mm"));
  Logger.log('Set for ' + r.when + '. Lock your phone and wait.');
}

// ---------- Hooks into Code.gs ----------
EXTRA_.reminder = function (d) {
  if (!String(d.title || '').trim() || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(d.start || '')) return {ok: false, error: 'empty'};
  return lockRun_(function () { return {ok: true, reminder: reminderAdd_(d.title, d.start)}; });
};
EXTRA_.reminders = function () { return {ok: true, reminders: reminderUpcoming_()}; };
EXTRA_.reminderAck = function (d) { return reminderClose_(String(d.id || ''), 'Done'); };
EXTRA_.reminderCancel = function (d) { return reminderClose_(String(d.id || ''), 'Cancelled'); };

// "remind" actions from Ask and Talk become JCOS alerts (not calendar pop-ups); everything else runs as before.
var doActionsBase_ = doActions_;
doActions_ = function (actions) {
  var rest = [], done = [];
  (actions || []).slice(0, 5).forEach(function (a) {
    if (a && a.type === 'remind' && a.title && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(a.start || '')) {
      try {
        var r = lockRun_(function () { return {ok: true, reminder: reminderAdd_(a.title, a.start)}; });
        if (!r.ok) throw new Error(r.error);
        LAST_REMINDERS.push(r.reminder); done.push('Reminder set: ' + r.reminder.title + ', ' + r.reminder.when);
      } catch (e) { done.push('Could not set that reminder: ' + (e.message || e)); }
    } else rest.push(a);
  });
  return done.concat(rest.length ? doActionsBase_(rest) : []);
};
// Ask and Talk replies carry the reminders set, so the app can offer "Add to iPhone Reminders".
var chatBase_ = chat_;
chat_ = function (d) { LAST_REMINDERS = []; var r = chatBase_(d); if (r && r.ok) r.reminders = LAST_REMINDERS; return r; };
var talkToolBase_ = talkTool_;
talkTool_ = function (d) { LAST_REMINDERS = []; var r = talkToolBase_(d); if (r) r.reminders = LAST_REMINDERS; return r; };
// The check-in repeater keeps ringing a reminder while it is "Sent" (not yet tapped).
var promiseGetBase_ = promiseGet_;
promiseGet_ = function (id) {
  if (String(id).indexOf('rem-') === 0) { var r = reminderGet_(String(id).slice(4)); return r ? {id: id, status: r.status === 'Sent' ? 'Open' : 'Closed'} : null; }
  return promiseGetBase_(id);
};
// Safety net: the 15-minute check-in run also sends any reminder whose timer was missed.
var talkCheckinsBase_ = talkCheckins;
talkCheckins = function () { try { reminderSweep_(); } catch (e) { Logger.log('Reminder sweep: ' + e); } return talkCheckinsBase_.apply(this, arguments); };
