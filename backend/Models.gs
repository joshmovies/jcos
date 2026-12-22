/**
 * JCOS free model router (23 Dec 2026). Models.gs: keep this file LAST, after Upgrades2.gs.
 * Chat answers come from Gemini first. When Gemini is busy, out of quota or fails, the next free
 * model takes over, so chat keeps working. "Best" mode asks the strongest models first.
 * Keys live in Script properties: GROQ_API_KEY, OPENROUTER_API_KEY (SAMBANOVA_API_KEY and DEEPSEEK_API_KEY are saved but need credit).
 * Run testModels from the editor to check every model.
 */
var MODELS_V = '2026-12-23a';

// Each provider speaks the OpenAI chat format.
var MODEL_HOSTS_ = {
  groq: {name: 'Groq', url: 'https://api.groq.com/openai/v1/chat/completions', key: 'GROQ_API_KEY'},
  openrouter: {name: 'OpenRouter', url: 'https://openrouter.ai/api/v1/chat/completions', key: 'OPENROUTER_API_KEY',
    headers: {'HTTP-Referer': 'https://jcos.joshuaediale.com', 'X-Title': 'JCOS'}},
  sambanova: {name: 'SambaNova', url: 'https://api.sambanova.ai/v1/chat/completions', key: 'SAMBANOVA_API_KEY'},
  deepseek: {name: 'DeepSeek', url: 'https://api.deepseek.com/chat/completions', key: 'DEEPSEEK_API_KEY'}
};
// Order tried for each mode. 'gemini' runs the existing Gemini code (it tries its own two models).
// Tested 23 Dec 2026: Groq and OpenRouter free models answer. SambaNova and DeepSeek accounts exist and keys are saved,
// but both refuse calls until credit is bought (402), so they are left out of the routes.
// Nemotron Ultra answered the full prompt in about 8s, GLM 5.3 in 20 to 28s, so Nemotron goes first.
var MODEL_ROUTES_ = {
  fast: [['gemini', 'fast'], ['groq', 'openai/gpt-oss-120b'], ['openrouter', 'openrouter/free'], ['groq', 'qwen/qwen3.8-27b'], ['groq', 'openai/gpt-oss-20b']],
  smart: [['gemini', 'smart'], ['openrouter', 'nvidia/nemotron-3-ultra-550b-a55b:free'], ['openrouter', 'z-ai/glm-5.3:free'], ['groq', 'openai/gpt-oss-120b'], ['openrouter', 'openrouter/free']],
  best: [['openrouter', 'nvidia/nemotron-3-ultra-550b-a55b:free'], ['openrouter', 'z-ai/glm-5.3:free'], ['gemini', 'smart'], ['groq', 'openai/gpt-oss-120b'], ['openrouter', 'openrouter/free']]
};
var MODEL_PICK_ = '', MODEL_USED_ = '';
// With backup models behind Gemini, chat no longer stops at Gemini's old 200-a-day guard.
CHAT_DAILY_CAP = 1000;

function mdl_key_(prov) { return PropertiesService.getScriptProperties().getProperty(MODEL_HOSTS_[prov].key) || ''; }

/** Counts answers per model per day, so the app can show what each one did. */
function mdl_count_(label) {
  var p = PropertiesService.getScriptProperties(), today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), o = {};
  try { o = JSON.parse(p.getProperty('MODELS_DAY') || '{}'); } catch (e) {}
  if (o.date !== today) o = {date: today, counts: {}};
  o.counts[label] = (o.counts[label] || 0) + 1;
  p.setProperty('MODELS_DAY', JSON.stringify(o));
}
function mdl_today_() {
  var o = {}; try { o = JSON.parse(PropertiesService.getScriptProperties().getProperty('MODELS_DAY') || '{}'); } catch (e) {}
  return o.date === Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') ? (o.counts || {}) : {};
}

/** The same instructions Gemini gets, plus the reply format spelled out (other models have no schema setting). */
function mdl_system_(lite) {
  var types = ['add_task', 'mark_done', 'schedule', 'remind', 'handoff', 'draft_email'].concat(Object.keys(MORE_));
  var fields = ['to', 'subject', 'body', 'task', 'venture', 'priority', 'due', 'title', 'start', 'minutes', 'remind', 'text'];
  Object.keys(MORE_FIELDS).forEach(function (k) { if (fields.indexOf(k) < 0) fields.push(k); });
  var fmt = '\n\nREPLY FORMAT: answer with ONE JSON object and nothing else, no code fences: {"reply": "your message to Joshua", "actions": []}. ' +
    '"actions" is a list (empty unless he clearly asked you to do something); each action is an object with "type" (one of: ' + types.join(', ') +
    ') plus only the fields it needs from: ' + fields.join(', ') + '. Dates are YYYY-MM-DD, times HH:MM.';
  // Groq's free tier takes about 8,000 tokens a minute, so it gets the rules and trackers only, trimmed.
  if (lite) return String(CHAT_RULES).slice(0, 7000) + '\n\nTRACKERS (trimmed)\n' + String(context_()).slice(0, 7000) + fmt;
  return CHAT_RULES + '\n\n' + ADVISER_MODE + '\n\nADVISER CORE BELIEFS\n' + adviserCore_() + '\n\n' + FOLDER_MAP + '\n\n' + SCHEDULE +
    '\n\nSYSTEM DOCS\n' + knowledge_() + '\n\nTRACKERS\n' + context_() + fmt;
}

/** Gemini chat history (role user/model, parts) → OpenAI messages. */
function mdl_messages_(contents, lite) {
  var out = [{role: 'system', content: mdl_system_(lite)}];
  (contents || []).forEach(function (c) {
    var t = (c.parts || []).map(function (p) { return p.text || ''; }).join('\n').trim();
    if (t) out.push({role: c.role === 'model' ? 'assistant' : 'user', content: t});
  });
  return out;
}

/** Pulls the JSON reply out of a model's text, even when it adds fences or a sentence around it. */
function mdl_parse_(txt) {
  txt = String(txt || '').replace(/<think>[\s\S]*?<\/think>/g, '').replace(/```(?:json)?/g, '').trim();
  var a = txt.indexOf('{'), b = txt.lastIndexOf('}');
  if (a >= 0 && b > a) { try { var o = JSON.parse(txt.slice(a, b + 1)); if (o && typeof o.reply === 'string') { o.actions = Array.isArray(o.actions) ? o.actions : []; return o; } } catch (e) {} }
  if (txt && txt.charAt(0) !== '{') return {reply: txt, actions: []};
  throw new Error('bad_json');
}

/** One call to one OpenAI-style provider. Returns {reply, actions} or throws. */
function mdl_call_(prov, model, messages) {
  var h = MODEL_HOSTS_[prov], key = mdl_key_(prov);
  if (!key) throw new Error('no_key');
  var headers = {Authorization: 'Bearer ' + key};
  Object.keys(h.headers || {}).forEach(function (k) { headers[k] = h.headers[k]; });
  var body = {model: model, messages: messages, temperature: 0.4, max_tokens: prov === 'groq' ? 1500 : 4000, response_format: {type: 'json_object'}};
  for (var tries = 0; tries < 2; tries++) {
    var res = UrlFetchApp.fetch(h.url, {method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: headers, payload: JSON.stringify(body)});
    var code = res.getResponseCode(), txt = res.getContentText();
    if (code === 200) {
      var j = JSON.parse(txt), m = ((j.choices || [])[0] || {}).message || {};
      return mdl_parse_(m.content || '');
    }
    // Some models refuse the JSON setting: ask again without it (the prompt still asks for JSON).
    if (code === 400 && body.response_format && /response_format|json/i.test(txt)) { delete body.response_format; continue; }
    throw new Error(h.name + ' ' + code + ' ' + txt.slice(0, 160));
  }
  throw new Error(h.name + ' failed');
}

var up_gemini_ = gemini_;
gemini_ = function (contents, pick) {
  var mode = MODEL_PICK_ || (pick === 'smart' ? 'smart' : 'fast'), route = MODEL_ROUTES_[mode], errs = [], msgs = {}, t0 = Date.now();
  for (var i = 0; i < route.length; i++) {
    if (i > 0 && Date.now() - t0 > 75000) { errs.push('out of time'); break; } // the phone should not wait for ever
    var prov = route[i][0], model = route[i][1], label = prov === 'gemini' ? 'Gemini' : MODEL_HOSTS_[prov].name;
    if (prov !== 'gemini' && !mdl_key_(prov)) continue;
    try {
      var r;
      if (prov === 'gemini') r = up_gemini_(contents, model);
      else { var lite = prov === 'groq'; msgs[lite] = msgs[lite] || mdl_messages_(contents, lite); r = mdl_call_(prov, model, msgs[lite]); }
      MODEL_USED_ = label; try { mdl_count_(label); } catch (x) {}
      return r;
    } catch (e) {
      errs.push(label + ': ' + (e.message || e)); Logger.log('Model ' + label + ' ' + model + ' failed: ' + (e.message || e));
    }
  }
  Logger.log('All models failed: ' + errs.join(' | '));
  throw new Error('rate_limited');
};

// Chat: "best" picks the strongest-first route, and the reply says which model answered.
var up_chat_ = chat_;
chat_ = function (d) {
  MODEL_PICK_ = d && d.model === 'best' ? 'best' : ''; MODEL_USED_ = '';
  try {
    var r = up_chat_(d && d.model === 'best' ? Object.assign({}, d, {model: 'smart'}) : d);
    if (r && r.ok && MODEL_USED_) r.model = MODEL_USED_;
    return r;
  } finally { MODEL_PICK_ = ''; }
};

// App data: today's answers per model ride along with the normal refresh (Settings shows them).
var mdl_doGet_ = doGet;
doGet = function (e) {
  var out = mdl_doGet_(e), p = (e && e.parameter) || {};
  if (p.feed) return out;
  try { var o = JSON.parse(out.getContent()); if (o && o.ok) { o.models = mdl_today_(); o.modelsV = MODELS_V; return json_(o); } } catch (x) {}
  return out;
};

// ---------- Editor tests ----------
// testModels: every model, tiny prompt (one line each, logged as it goes).
// testModelsFull: the backups with the full Chief of Staff instructions, then the three chat routes.
function mdl_log_(line) { Logger.log(line); console.log(line); }
function testModels() {
  mdl_log_('Models ' + MODELS_V);
  var seen = {};
  Object.keys(MODEL_ROUTES_).forEach(function (mode) {
    MODEL_ROUTES_[mode].forEach(function (step) {
      var id = step.join(':'); if (seen[id] || step[0] === 'gemini') return; seen[id] = 1;
      var t = Date.now();
      try {
        var r = mdl_call_(step[0], step[1], [{role: 'system', content: 'Answer with one JSON object: {"reply": "...", "actions": []}.'}, {role: 'user', content: 'Reply with the single word OK.'}]);
        mdl_log_('PASS ' + id + ' (' + (Date.now() - t) + ' ms): ' + String(r.reply).slice(0, 40));
      } catch (e) { mdl_log_('FAIL ' + id + ' (' + (Date.now() - t) + ' ms): ' + String(e.message || e).slice(0, 200)); }
    });
  });
}
function testModelsFull() {
  var t = Date.now(), full = mdl_messages_([{role: 'user', parts: [{text: 'In one short sentence, what is my top task today? Take no actions.'}]}]);
  var lite = mdl_messages_([{role: 'user', parts: [{text: 'In one short sentence, what is my top task today? Take no actions.'}]}], true);
  mdl_log_('Prompt built in ' + (Date.now() - t) + ' ms, ' + full[0].content.length + ' characters (Groq version ' + lite[0].content.length + ')');
  [['groq', 'openai/gpt-oss-120b'], ['openrouter', 'z-ai/glm-5.3:free'], ['openrouter', 'nvidia/nemotron-3-ultra-550b-a55b:free']].forEach(function (step) {
    var t1 = Date.now();
    try { var r = mdl_call_(step[0], step[1], step[0] === 'groq' ? lite : full); mdl_log_('PASS backup ' + step.join(':') + ' (' + (Date.now() - t1) + ' ms): ' + String(r.reply).slice(0, 100)); }
    catch (e) { mdl_log_('FAIL backup ' + step.join(':') + ' (' + (Date.now() - t1) + ' ms): ' + String(e.message || e).slice(0, 200)); }
  });
}
function testRoutes() {
  ['fast', 'best'].forEach(function (mode) {
    var t = Date.now();
    try { MODEL_PICK_ = mode; var r = gemini_([{role: 'user', parts: [{text: 'In one short sentence, what is my top task today? Take no actions.'}]}], mode); mdl_log_('PASS chat ' + mode + ' via ' + MODEL_USED_ + ' (' + (Date.now() - t) + ' ms): ' + String(r.reply).slice(0, 100)); }
    catch (e) { mdl_log_('FAIL chat ' + mode + ' (' + (Date.now() - t) + ' ms): ' + (e.message || e)); }
    finally { MODEL_PICK_ = ''; }
  });
}
function listFreeModels() {
  var g = JSON.parse(UrlFetchApp.fetch('https://api.groq.com/openai/v1/models', {headers: {Authorization: 'Bearer ' + mdl_key_('groq')}, muteHttpExceptions: true}).getContentText());
  mdl_log_('GROQ: ' + (g.data || []).map(function (m) { return m.id + '(' + (m.context_window || '') + ')'; }).join(', '));
  var o = JSON.parse(UrlFetchApp.fetch('https://openrouter.ai/api/v1/models', {muteHttpExceptions: true}).getContentText());
  var free = (o.data || []).filter(function (m) { return /:free$/.test(m.id); }).map(function (m) { return m.id + '(' + m.context_length + ')'; });
  mdl_log_('OPENROUTER FREE: ' + free.join(', '));
}
