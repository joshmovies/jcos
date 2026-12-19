/**
 * JCOS backend upgrades (19 Dec 2026). Upgrades.gs: keep this file last, after Code.gs and Reminders.gs.
 * It extends them without changing them. Run testUpgrades from the editor to check everything.
 *
 * Adds: target and period set from chat or a call (no code change), 10 more chat and Talk actions
 * (payments, posts, drafted posts, decisions, follow-ups, opportunities, moving tasks, cancelling
 * events, new target, plan changes written to Priorities & Goals), report text for chat, a Siri route,
 * one-tap blog post or lesson video from a music idea, and the Gemini key kept in Script properties.
 */
var UPGRADES_V = '2026-12-19a';

// ---------- Gemini key: kept in Script properties, not in the code ----------
(function () {
  var p = PropertiesService.getScriptProperties(), k = p.getProperty('GEMINI_KEY');
  if (k) GEMINI_KEY = k; else if (GEMINI_KEY) p.setProperty('GEMINI_KEY', GEMINI_KEY);
})();

// ---------- Small helpers ----------
function up_iso_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')) ? String(s) : ''; }
function up_naira_(n) { return '₦' + Math.round(Number(n) || 0).toLocaleString('en-GB'); }
function up_day_(iso) { return Utilities.formatDate(Utilities.parseDate(iso, TZ, 'yyyy-MM-dd'), TZ, 'd MMM'); }
/** Finds a row by name in column A: exact first, then case-insensitive, then a single partial match. */
function up_find_(sh, cols, name) {
  var v = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), cols).getDisplayValues(), n = String(name || '').trim().toLowerCase(), hits = [];
  if (!n) return -1;
  for (var i = 1; i < v.length; i++) if (v[i][0] === name) return i;
  for (i = 1; i < v.length; i++) if (String(v[i][0]).trim().toLowerCase() === n) return i;
  for (i = 1; i < v.length; i++) if (String(v[i][0]).toLowerCase().indexOf(n) >= 0) hits.push(i);
  return hits.length === 1 ? hits[0] : -1;
}
function up_refresh_() { try { contextClear_(); talkPromptClear_(); } catch (e) {} }

// ---------- Target and period (fix 1) ----------
// Stored in the Income tracker summary (H2:I7) plus Script property TARGET, so the app, chat and calls all agree.
function target_() {
  var t = {}; try { t = JSON.parse(PropertiesService.getScriptProperties().getProperty('TARGET') || '{}'); } catch (e) {}
  return t.goal ? t : {goal: 500000, start: '2026-12-14', end: '2026-12-22', from: '2026-12-02'};
}
function setTarget_(goal, end, start) {
  goal = Math.round(Number(String(goal).replace(/[^0-9.]/g, '')) || 0);
  end = up_iso_(end); start = up_iso_(start) || today_();
  if (goal <= 0) throw new Error('the target amount was not clear');
  if (!end) throw new Error('the end date was not clear');
  if (end < start) throw new Error('the end date is before the start');
  var sh = sheet_('income'), v = sh.getRange('H1:I12').getDisplayValues();
  for (var i = 0; i < v.length; i++) {
    if (/^Target/i.test(v[i][0])) { sh.getRange(i + 1, 8).setValue('Target (' + up_day_(start) + ' – ' + up_day_(end) + ')'); sh.getRange(i + 1, 9).setValue(goal); }
    if (/^Period ends/i.test(v[i][0])) sh.getRange(i + 1, 9).setValue(Utilities.parseDate(end, TZ, 'yyyy-MM-dd'));
  }
  var t = {goal: goal, start: start, end: end, from: start, set: today_()};
  PropertiesService.getScriptProperties().setProperty('TARGET', JSON.stringify(t));
  up_refresh_();
  return t;
}

// ---------- Priorities & Goals doc (fix 3) ----------
/** Adds a dated line to the end of Priorities & Goals under "Changes made from JCOS". */
function planNote_(text) {
  var id = KNOWLEDGE_DOCS['Priorities & Goals'], tok = ScriptApp.getOAuthToken();
  var cur = docText_(id), stamp = Utilities.formatDate(new Date(), TZ, 'EEE d MMM yyyy, HH:mm');
  var line = (cur.indexOf('Changes made from JCOS') < 0 ? '\nChanges made from JCOS (newest last; the Chief of Staff folds these into the sections above at its next run)\n' : '\n') +
    stamp + ': ' + String(text).replace(/\s+/g, ' ').trim();
  var res = UrlFetchApp.fetch('https://docs.googleapis.com/v1/documents/' + id + ':batchUpdate', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: {Authorization: 'Bearer ' + tok},
    payload: JSON.stringify({requests: [{insertText: {endOfSegmentLocation: {}, text: line}}]})
  });
  try { CacheService.getScriptCache().remove('DOC_' + id); } catch (e) {}
  up_refresh_();
  if (res.getResponseCode() !== 200) { Logger.log('Plan note ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300)); return false; }
  return true;
}
/** Doc note, Decisions row, and a job for the full Chief of Staff to fold the change into the doc and JCOS properly. */
function planChange_(change, venture, why) {
  var ok = planNote_(change);
  append_('decisions', [today_(), String(change).slice(0, 300), why || 'Changed from JCOS', venture || 'All', '']);
  var job = 'Plan change from JCOS: ' + change + '\nUpdate Priorities & Goals properly (fold in the note under "Changes made from JCOS"), the trackers and anything in JCOS that depends on it. Change nothing else.';
  append_('instructions', [Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), job, 'Instruction', 'Normal', 'New', '', '', 'Plan change']);
  var fired = false; try { fired = fireRoutine_(job); } catch (e) {}
  return (ok ? 'Plan updated in Priorities & Goals' : 'Plan change logged (the doc note failed; your Chief of Staff will add it)') +
    (fired ? '; your Chief of Staff is tidying the doc now' : '; your Chief of Staff will tidy the doc at the next run') + ': ' + String(change).slice(0, 90);
}

// ---------- Latest report text for chat (fix 5) ----------
function latestReportsText_() {
  var want = {'Daily briefing': 3500, 'Weekly review': 1500, 'Applications': 1500}, out = [];
  Object.keys(REPORT_FOLDERS).forEach(function (fid) {
    var kind = REPORT_FOLDERS[fid]; if (!want[kind]) return;
    try {
      var it = DriveApp.getFolderById(fid).getFiles(), best = null, t = 0, n = 0;
      while (it.hasNext() && n < 60) { var f = it.next(); n++; if (f.isTrashed()) continue; var u = f.getLastUpdated().getTime(); if (u > t) { t = u; best = f; } }
      if (!best) return;
      var mt = best.getMimeType(), txt = '';
      if (mt === 'application/vnd.google-apps.document') txt = docText_(best.getId());
      else if (/^text\//.test(mt) || /markdown/.test(mt)) txt = best.getBlob().getDataAsString();
      if (!txt) return;
      out.push('### ' + kind + ': ' + best.getName() + ' (' + Utilities.formatDate(new Date(t), TZ, 'd MMM HH:mm') + ')\n' + txt.slice(0, want[kind]));
    } catch (e) { Logger.log('Report text ' + kind + ': ' + e); }
  });
  return out.join('\n\n');
}
var up_ctxBuild_ = contextBuild_;
contextBuild_ = function () {
  var t = target_();
  return up_ctxBuild_() + '\n\nCURRENT TARGET: ' + up_naira_(t.goal) + ' from ' + t.start + ' to ' + t.end +
    '\n\nLATEST REPORT TEXT (opening of each):\n' + (latestReportsText_() || 'none');
};

// ---------- More actions for chat and Talk (fixes 2 to 4) ----------
var MORE_ = {
  log_payment: function (a) {
    var amt = Number(String(a.amount || '').replace(/[^0-9.]/g, ''));
    if (!(amt > 0)) throw new Error('the amount was not clear');
    append_('income', [up_iso_(a.date) || today_(), a.product || 'Other', a.venture || 'Other', a.customer || '', amt, 'Logged from JCOS chat']);
    up_refresh_();
    return 'Payment logged: ' + up_naira_(amt) + (a.customer ? ' from ' + a.customer : '') + (a.product ? ' (' + a.product + ')' : '');
  },
  log_post: function (a) {
    if (!a.hook) throw new Error('the post title or hook was missing');
    append_('content', [up_iso_(a.date) || today_(), '', a.brand || '', a.platforms || '', '', '', a.format || '', String(a.hook).slice(0, 200), 'Posted', a.link || '']);
    up_refresh_();
    return 'Post logged: ' + String(a.hook).slice(0, 80);
  },
  draft_post: function (a) {
    if (!a.hook && !a.caption) throw new Error('there was no post to save');
    var sh = sheet_('content');
    if (!sh.getRange('K1').getDisplayValue()) sh.getRange('K1').setValue('Caption / draft');
    append_('content', [up_iso_(a.date) || 'TBC', '', a.brand || '', a.platforms || '', '', '', a.format || '', String(a.hook || String(a.caption).split('\n')[0]).slice(0, 200), 'Drafted', '', String(a.caption || '').slice(0, 5000)]);
    up_refresh_();
    return 'Draft saved to your Content Calendar: ' + String(a.hook || a.caption).split('\n')[0].slice(0, 80);
  },
  log_decision: function (a) {
    if (!a.decision) throw new Error('the decision was missing');
    append_('decisions', [today_(), String(a.decision).slice(0, 300), a.why || '', a.venture || 'All', up_iso_(a.revisit)]);
    up_refresh_();
    return 'Decision logged: ' + String(a.decision).slice(0, 80);
  },
  add_follow_up: function (a) {
    if (!a.name) throw new Error('the name was missing');
    var sh = sheet_('people'), i = up_find_(sh, 9, a.name), nd = up_iso_(a.next_date);
    if (i >= 0) {
      if (a.next_action) sh.getRange(i + 1, 7).setValue(a.next_action);
      if (nd) sh.getRange(i + 1, 8).setValue(nd);
      if (a.status) sh.getRange(i + 1, 5).setValue(a.status);
      if (a.contacted) sh.getRange(i + 1, 6).setValue(today_());
      up_refresh_();
      return 'Follow-up updated: ' + sh.getRange(i + 1, 1).getDisplayValue() + (nd ? ', next on ' + nd : '');
    }
    append_('people', [String(a.name).slice(0, 80), a.relationship || '', a.venture || '', a.channel || '', a.status || 'Not contacted', a.contacted ? today_() : '', a.next_action || '', nd || 'TO CONFIRM', 'Added from JCOS']);
    up_refresh_();
    return 'Follow-up added: ' + a.name + (nd ? ', next on ' + nd : '');
  },
  add_opportunity: function (a) {
    if (!a.opportunity) throw new Error('the opportunity was missing');
    append_('opps', [today_(), String(a.opportunity).slice(0, 200), a.kind || a.type_of || '', a.venture || '', a.link || '', a.value || '', a.fit || '', 'New – added from JCOS', a.next_action || '', '']);
    up_refresh_();
    return 'Opportunity added: ' + String(a.opportunity).slice(0, 80);
  },
  move_task: function (a) {
    var due = up_iso_(a.due); if (!due) throw new Error('the new date was not clear');
    var sh = sheet_('tasks'), i = up_find_(sh, 7, a.task);
    if (i < 0) throw new Error('no single task matched "' + String(a.task || '').slice(0, 40) + '"');
    sh.getRange(i + 1, 4).setValue(due); up_refresh_();
    return 'Task moved: ' + sh.getRange(i + 1, 1).getDisplayValue() + ' to ' + due;
  },
  cancel_event: function (a) {
    var d = up_iso_(a.date); if (!d || !a.title) throw new Error('give the event name and its date');
    var n = String(a.title).toLowerCase(), evs = CalendarApp.getDefaultCalendar().getEventsForDay(Utilities.parseDate(d, TZ, 'yyyy-MM-dd'))
      .filter(function (e) { return e.getTitle().toLowerCase().indexOf(n) >= 0; });
    if (evs.length !== 1) throw new Error(evs.length ? evs.length + ' events matched, so nothing was removed. Name it more exactly' : 'no event on ' + d + ' matched');
    var t = evs[0].getTitle(); evs[0].deleteEvent();
    return 'Removed from your calendar: ' + t + ' (' + d + ')';
  },
  set_target: function (a) {
    var t = setTarget_(a.goal, a.end, a.start);
    var msg = 'Target set: ' + up_naira_(t.goal) + ' from ' + t.start + ' to ' + t.end;
    if (!a.quiet) planChange_('Income target set to ' + up_naira_(t.goal) + ' for ' + t.start + ' to ' + t.end + '.', 'All', 'Set from JCOS');
    return msg;
  },
  update_plan: function (a) {
    if (!a.change) throw new Error('the change was missing');
    return planChange_(a.change, a.venture, a.why);
  }
};
var up_doActions_ = doActions_;
doActions_ = function (actions) {
  var done = [], rest = [];
  (actions || []).slice(0, 6).forEach(function (a) {
    if (!a || !MORE_[a.type]) { rest.push(a); return; }
    var lock = LockService.getScriptLock();
    try { lock.waitLock(10000); done.push(MORE_[a.type](a)); }
    catch (e) { done.push('Could not complete that ' + a.type.replace(/_/g, ' ') + ': ' + String(e.message || e).slice(0, 100)); }
    finally { try { lock.releaseLock(); } catch (x) {} }
  });
  return rest.length ? done.concat(up_doActions_(rest)) : done;
};

// The fields every action may use, in one place for the chat schema and the call tools.
var MORE_FIELDS = {
  amount: ['NUMBER', 'Naira amount, digits only'], product: ['STRING', 'What was sold'], customer: ['STRING', 'Who paid'], date: ['STRING', 'YYYY-MM-DD'],
  hook: ['STRING', 'Post title or hook'], caption: ['STRING', 'Full post text in his voice'], brand: ['STRING', 'Music (JEMI) or Business (JEMS)'],
  platforms: ['STRING', 'e.g. FB + IG + TikTok'], format: ['STRING', 'e.g. Talking-head video, Carousel'], link: ['STRING', 'URL'],
  decision: ['STRING', 'The decision in one line'], why: ['STRING', 'Reason'], revisit: ['STRING', 'YYYY-MM-DD'],
  name: ['STRING', 'Person'], relationship: ['STRING', 'e.g. DFY lead'], channel: ['STRING', 'e.g. WhatsApp, call'], status: ['STRING', 'e.g. Contacted, Demo booked'],
  next_action: ['STRING', 'Next step'], next_date: ['STRING', 'YYYY-MM-DD'], contacted: ['BOOLEAN', 'True if he has just contacted them'],
  opportunity: ['STRING', 'Opportunity name'], kind: ['STRING', 'Job, gig, grant...'], value: ['STRING', 'Pay or value'], fit: ['STRING', '1 to 5'],
  goal: ['NUMBER', 'Target in naira'], end: ['STRING', 'Period end YYYY-MM-DD'], change: ['STRING', 'The plan change in one clear sentence']
};
var MORE_TOOLS = {
  log_payment: ['Log money he received in his Income tracker.', ['amount']],
  log_post: ['Log a post he has published.', ['hook']],
  draft_post: ['Save a social post you drafted for him to his Content Calendar as Drafted.', ['hook', 'caption']],
  log_decision: ['Record a decision he made.', ['decision']],
  add_follow_up: ['Add a person to follow up, or update an existing one (next step, date, status).', ['name']],
  add_opportunity: ['Add a job, gig, grant or lead he found to the Opportunities tracker.', ['opportunity']],
  move_task: ['Move a task to a new due date. Use the task name from TRACKERS.', ['task', 'due']],
  cancel_event: ['Remove one event from his Google Calendar, only when he asks. Needs its name and date.', ['title', 'date']],
  set_target: ['Set a new income target and period. Use with update_plan only if he changes other plans too.', ['goal', 'end']],
  update_plan: ['Write a change to his plans, dates, prices or decisions into Priorities & Goals and the Decisions log.', ['change']]
};

// ---------- Chat: the new actions in the reply schema and the rules ----------
CHAT_RULES = CHAT_RULES.replace('You cannot read his email contents, calendar, or the contents of his reports; you only see',
  'You cannot read his email contents or calendar. You do see the opening of his latest briefing, weekly review and applications report under LATEST REPORT TEXT. For email you only see') +
  '\n\nMORE ACTIONS you may list in "actions" (same rule: only when he clearly asks, then confirm in one line): ' +
  'log_payment (amount, product, venture, customer, date) when he says he was paid; log_post (hook, brand, platforms, format, link, date) for a post he published; ' +
  'draft_post (hook, caption, brand, platforms, format, date) to save a post you wrote for him (write the full post in your reply too, in his voice); ' +
  'log_decision (decision, why, venture); add_follow_up (name, relationship, venture, channel, status, next_action, next_date, contacted) to add or update a person; ' +
  'add_opportunity (opportunity, kind, venture, link, value, fit, next_action); move_task (task, due); cancel_event (title, date) to remove a calendar event he names; ' +
  'set_target (goal, end, start) for a new income target or period; update_plan (change) whenever he changes a plan, launch date, price or priority, so Priorities & Goals stays current. ' +
  'Up to 6 actions per reply.';

gemini_ = function (contents, pick) {
  var props = {type: {type: 'STRING', enum: ['add_task', 'mark_done', 'schedule', 'remind', 'handoff', 'draft_email'].concat(Object.keys(MORE_))},
    to: {type: 'STRING'}, subject: {type: 'STRING'}, body: {type: 'STRING'}, task: {type: 'STRING'}, venture: {type: 'STRING'},
    priority: {type: 'INTEGER'}, due: {type: 'STRING'}, title: {type: 'STRING'}, start: {type: 'STRING'}, minutes: {type: 'INTEGER'}, remind: {type: 'INTEGER'}, text: {type: 'STRING'}};
  Object.keys(MORE_FIELDS).forEach(function (k) { if (!props[k]) props[k] = {type: MORE_FIELDS[k][0]}; });
  var body = {
    systemInstruction: {parts: [{text: CHAT_RULES + '\n\n' + ADVISER_MODE + '\n\nADVISER CORE BELIEFS\n' + adviserCore_() + '\n\n' + FOLDER_MAP + '\n\n' + SCHEDULE + '\n\nSYSTEM DOCS\n' + knowledge_() + '\n\nTRACKERS\n' + context_()}]},
    contents: contents,
    generationConfig: {temperature: 0.4, maxOutputTokens: 6000, responseMimeType: 'application/json', thinkingConfig: {thinkingBudget: 512},
      responseSchema: {type: 'OBJECT', properties: {reply: {type: 'STRING'}, actions: {type: 'ARRAY', items: {type: 'OBJECT', properties: props, required: ['type']}}}, required: ['reply']}}
  };
  var lastErr = '', CM = pick === 'smart' ? ['gemini-flash-latest', 'gemini-flash-lite-latest'] : ['gemini-flash-lite-latest', 'gemini-flash-latest'];
  for (var i = 0; i < CM.length; i++) {
    var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + CM[i] + ':generateContent', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: {'x-goog-api-key': GEMINI_KEY}, payload: JSON.stringify(body)});
    var code = res.getResponseCode();
    if (code === 200) {
      var j = JSON.parse(res.getContentText()), parts = (((j.candidates || [])[0] || {}).content || {}).parts, txt = parts && parts[0] && parts[0].text;
      if (!txt) throw new Error('empty_reply');
      return JSON.parse(txt);
    }
    Logger.log(CM[i] + ' -> ' + code + ' ' + res.getContentText().slice(0, 200));
    if (code === 400 && /thinking/i.test(res.getContentText()) && body.generationConfig.thinkingConfig) { delete body.generationConfig.thinkingConfig; i--; continue; }
    if ((code === 400 || code === 403) && /API key/i.test(res.getContentText())) throw new Error('bad_gemini_key');
    lastErr = (code === 429 || code === 503 || code === 500) ? 'rate_limited' : 'gemini_' + code;
  }
  throw new Error(lastErr || 'gemini_failed');
};

// ---------- Talk calls: the same actions as tools ----------
var up_talkTools_ = talkTools_;
talkTools_ = function () {
  var list = up_talkTools_();
  Object.keys(MORE_TOOLS).forEach(function (name) {
    var props = {};
    var need = MORE_TOOLS[name][1];
    var fields = {
      log_payment: ['amount', 'product', 'customer', 'date'], log_post: ['hook', 'brand', 'platforms', 'format', 'link', 'date'],
      draft_post: ['hook', 'caption', 'brand', 'platforms', 'format', 'date'], log_decision: ['decision', 'why', 'revisit'],
      add_follow_up: ['name', 'relationship', 'channel', 'status', 'next_action', 'next_date', 'contacted'],
      add_opportunity: ['opportunity', 'kind', 'link', 'value', 'fit', 'next_action'], move_task: [], cancel_event: ['date'],
      set_target: ['goal', 'end'], update_plan: ['change', 'why']
    }[name];
    fields.forEach(function (f) { props[f] = {type: MORE_FIELDS[f][0].toLowerCase(), description: MORE_FIELDS[f][1]}; });
    if (name === 'move_task') { props.task = {type: 'string', description: 'Task name'}; props.due = {type: 'string', description: 'YYYY-MM-DD'}; }
    if (name === 'cancel_event') props.title = {type: 'string', description: 'Event name'};
    if (name === 'set_target') props.start = {type: 'string', description: 'Period start YYYY-MM-DD, default today'};
    if (['log_payment', 'log_decision', 'add_follow_up', 'add_opportunity', 'update_plan'].indexOf(name) >= 0) props.venture = {type: 'string', enum: VENTURES};
    list.push({type: 'function', name: name, description: MORE_TOOLS[name][0], parameters: {type: 'object', properties: props, required: need}});
  });
  return list;
};
var up_talkTool_ = talkTool_;
talkTool_ = function (d) {
  var name = String(d.name || '');
  if (!MORE_[name]) return up_talkTool_(d);
  var a = d.args || {}; a.type = name;
  var done = doActions_([a]), failed = done.length && /^Could not/.test(done[0]);
  return {ok: !failed && done.length > 0, message: done[0] || 'Nothing was done: a detail was missing.'};
};
var up_talkPromptBuild_ = talkPromptBuild_;
talkPromptBuild_ = function () {
  return up_talkPromptBuild_().replace('You can act: add_task, mark_done, add_calendar_event, set_reminder, hand_off.',
    'You can act: add_task, mark_done, move_task, add_calendar_event, cancel_event, set_reminder, draft_email, log_payment, log_post, draft_post, log_decision, add_follow_up, add_opportunity, set_target, update_plan, hand_off. When he changes a plan, date, price or priority, call update_plan.');
};

// ---------- App data: the current target rides along with the normal refresh ----------
var up_doGet_ = doGet;
doGet = function (e) {
  var out = up_doGet_(e), p = (e && e.parameter) || {};
  if (p.feed) return out;
  try { var o = JSON.parse(out.getContent()); if (o && o.ok) { o.target = target_(); o.upgrades = UPGRADES_V; return json_(o); } } catch (x) {}
  return out;
};

// ---------- New routes ----------
/** Siri / Shortcuts: send what he said, get back one line to speak. */
EXTRA_.siri = function (d) {
  var r = chat_({text: String(d.text || ''), history: [], model: 'fast'});
  if (!r.ok) return {ok: false, reply: 'Your Chief of Staff could not answer: ' + r.error, error: r.error};
  return {ok: true, reply: String(r.reply || '') + (r.done && r.done.length ? ' Done: ' + r.done.join('. ') + '.' : ''), done: r.done};
};
EXTRA_.target = function () { return {ok: true, target: target_()}; };
EXTRA_.setTarget = function (d) {
  try { var msg = MORE_.set_target({goal: d.goal, end: d.end, start: d.start}); return {ok: true, message: msg, target: target_()}; }
  catch (e) { return {ok: false, error: String(e.message || e)}; }
};
/** Music idea › blog post or lesson video. The full Chief of Staff starts on it at once (instant runs) or at its next run. */
EXTRA_.develop = function (d) {
  var hook = String(d.hook || '').trim(), kind = d.kind === 'video' ? 'video' : 'blog';
  if (!hook) return {ok: false, error: 'empty'};
  var job = kind === 'blog'
    ? 'Write and publish a MusicMentor blog post from this music content idea in the Content Calendar: "' + hook + '". Run the BLOG WRITER job: follow the Blog Writer playbook, his voice and all his blog rules (research the singing terms against standard voice pedagogy, a few key points, light humour, up to 5 minimalist cartoon illustrations), pass it through the Content Supervisor, then publish it yourself (trigger the blog sync; he asked for it outside the schedule). Update the idea row in the Content Calendar: Status "Blog posted" and the post link.'
    : 'Make a MusicMentor singing lesson video from this music content idea in the Content Calendar: "' + hook + '". Use his own video tools and skills (never a from-scratch build), research the technique against standard voice pedagogy, pass the script through the Content Supervisor, check the finished video, save it with its editable source in Drive, and update the idea row in the Content Calendar: Status "Video ready" and the Drive link. Do not post it anywhere.';
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    append_('instructions', [Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'), job, 'Instruction', 'Normal', 'New', '', '', 'Music idea button']);
    var sh = sheet_('content'), v = sh.getRange(1, 1, sh.getLastRow(), 10).getDisplayValues();
    for (var i = 1; i < v.length; i++) if (v[i][7] === hook) { sh.getRange(i + 1, 9).setValue(kind === 'blog' ? 'Blog requested' : 'Video requested'); break; }
  } finally { lock.releaseLock(); }
  up_refresh_();
  var instant = false; try { instant = fireRoutine_(job); } catch (e) {}
  return {ok: true, instant: instant};
};

// ---------- Editor test: run testUpgrades ----------
// Writes test rows marked "JCOS TEST" and removes them again. Logs one line per check.
function upgradesTest_() {
  var log = ['Upgrades ' + UPGRADES_V], ok = function (name, fn) { try { log.push('PASS ' + name + ': ' + fn()); } catch (e) { log.push('FAIL ' + name + ': ' + (e.message || e)); } };
  var clean = function (name, col, cols) {
    var sh = sheet_(name), v = sh.getRange(1, 1, sh.getLastRow(), cols).getDisplayValues();
    for (var i = v.length - 1; i >= 1; i--) if (String(v[i][col]).indexOf('JCOS TEST') >= 0) sh.deleteRow(i + 1);
  };
  ok('gemini key in properties', function () { return !!PropertiesService.getScriptProperties().getProperty('GEMINI_KEY'); });
  ok('target', function () { return JSON.stringify(target_()); });
  ok('decision', function () { var r = doActions_([{type: 'log_decision', decision: 'JCOS TEST decision'}])[0]; clean('decisions', 1, 5); return r; });
  ok('follow-up add + update', function () {
    var r1 = doActions_([{type: 'add_follow_up', name: 'JCOS TEST person', next_date: '2026-12-30'}])[0];
    var r2 = doActions_([{type: 'add_follow_up', name: 'jcos test person', status: 'Contacted', contacted: true}])[0];
    clean('people', 0, 9); return r1 + ' | ' + r2;
  });
  ok('opportunity', function () { var r = doActions_([{type: 'add_opportunity', opportunity: 'JCOS TEST opportunity'}])[0]; clean('opps', 1, 10); return r; });
  ok('draft post', function () { var r = doActions_([{type: 'draft_post', hook: 'JCOS TEST hook', caption: 'Test caption'}])[0]; clean('content', 7, 11); return r; });
  ok('log post', function () { var r = doActions_([{type: 'log_post', hook: 'JCOS TEST posted'}])[0]; clean('content', 7, 11); return r; });
  ok('payment', function () { var r = doActions_([{type: 'log_payment', amount: 1, customer: 'JCOS TEST'}])[0]; clean('income', 3, 6); return r; });
  ok('move task', function () {
    append_('tasks', ['JCOS TEST task', 'Personal', 3, '2026-12-31', 'Not started', '', '']);
    var r = doActions_([{type: 'move_task', task: 'jcos test task', due: '2027-01-02'}])[0]; clean('tasks', 0, 7); return r;
  });
  ok('cancel event', function () {
    var st = new Date(Date.now() + 2 * 864e5); CalendarApp.getDefaultCalendar().createEvent('JCOS TEST event', st, new Date(st.getTime() + 600000)).removeAllReminders();
    return doActions_([{type: 'cancel_event', title: 'JCOS TEST event', date: Utilities.formatDate(st, TZ, 'yyyy-MM-dd')}])[0];
  });
  ok('docs api reachable', function () {
    var r = UrlFetchApp.fetch('https://docs.googleapis.com/v1/documents/' + KNOWLEDGE_DOCS['Priorities & Goals'] + '?fields=title', {headers: {Authorization: 'Bearer ' + ScriptApp.getOAuthToken()}, muteHttpExceptions: true});
    if (r.getResponseCode() !== 200) throw new Error(r.getResponseCode() + ' ' + r.getContentText().slice(0, 200)); return r.getContentText();
  });
  ok('report text', function () { return latestReportsText_().length + ' chars'; });
  ok('call tools', function () { var t = talkTools_(); geminiTools_(); return t.length + ' tools'; });
  ok('chat schema', function () { var r = gemini_([{role: 'user', parts: [{text: 'Reply with the single word OK. Take no actions.'}]}], 'fast'); return JSON.stringify(r).slice(0, 80); });
  ok('chat reads report', function () { contextClear_(); return context_().indexOf('LATEST REPORT TEXT') >= 0; });
  ok('doGet adds target', function () { var o = JSON.parse(doGet({parameter: {token: PropertiesService.getScriptProperties().getProperty('TOKEN')}}).getContent()); return o.ok + ' ' + JSON.stringify(o.target); });
  return log.join('\n');
}

function testUpgrades() { Logger.log(upgradesTest_()); }
