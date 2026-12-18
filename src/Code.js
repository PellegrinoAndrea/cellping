/**
 * CellPing — Google Sheets add-on glue (Apps Script services).
 * Rules logic lives in Rules.js; this file only reads the sheet, stores settings and sends alerts.
 */

var TRIAL_DAYS = 14;
// 'addon' = Marketplace freemium (14-day Pro trial, then Free unless licensed).
// 'template' = sold once as a Sheets template (Gumroad/Etsy): always Pro.
var EDITION = 'addon';

function onInstall(e) { onOpen(e); }

function onOpen() {
  SpreadsheetApp.getUi().createAddonMenu()
    .addItem('Open CellPing', 'showSidebar')
    .addItem('Check now', 'checkNowFromMenu')
    .addToUi();
}

function showSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('CellPing');
  SpreadsheetApp.getUi().showSidebar(html);
}

// ---------- settings ----------

function userProps_() { return PropertiesService.getUserProperties(); }

// Settings live in UserProperties keyed by spreadsheet id, because time-driven
// add-on triggers run without an active document.
function activeId_() { return SpreadsheetApp.getActiveSpreadsheet().getId(); }
function watched_() { return JSON.parse(userProps_().getProperty('watched') || '[]'); }
function watch_(id) {
  var w = watched_();
  if (w.indexOf(id) < 0) { w.push(id); userProps_().setProperty('watched', JSON.stringify(w)); }
}
function getRules_(id) { return JSON.parse(userProps_().getProperty('rules:' + (id || activeId_())) || '[]'); }
function setRules_(rules, id) { userProps_().setProperty('rules:' + (id || activeId_()), JSON.stringify(rules)); }
function getState_(id) { return JSON.parse(userProps_().getProperty('state:' + (id || activeId_())) || '{}'); }
function setState_(s, id) { userProps_().setProperty('state:' + (id || activeId_()), JSON.stringify(s)); }

function getPlan() {
  if (EDITION === 'template') return 'pro';
  var p = userProps_();
  if (p.getProperty('license') === 'pro') return 'pro';
  var started = Number(p.getProperty('trialStart') || 0);
  if (!started) { started = Date.now(); p.setProperty('trialStart', String(started)); }
  return (Date.now() - started) < TRIAL_DAYS * 86400000 ? 'pro' : 'free';
}

function getSidebarData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var plan = getPlan();
  return {
    plan: plan,
    rules: getRules_().map(function (r) { r.text = describe(r); return r; }),
    sheets: ss.getSheets().map(function (s) { return s.getName(); }),
    email: Session.getEffectiveUser().getEmail(),
    telegramReady: !!(userProps_().getProperty('tgToken') && userProps_().getProperty('tgChat')),
    ops: OPS
  };
}

function saveRule(rule) {
  var rules = getRules_();
  var errors = validateRule(rule, getPlan(), rules.length);
  if (errors.length) return { ok: false, errors: errors };
  if (rule.id) {
    rules = rules.map(function (r) { return r.id === rule.id ? rule : r; });
  } else {
    rule.id = Utilities.getUuid();
    rules.push(rule);
  }
  setRules_(rules);
  watch_(activeId_());
  ensureTriggers_();
  return { ok: true, rules: rules };
}

function deleteRule(id) {
  setRules_(getRules_().filter(function (r) { return r.id !== id; }));
  var s = getState_(); delete s[id]; setState_(s);
  return { ok: true };
}

function saveTelegram(token, chatId) {
  if (getPlan() !== 'pro') return { ok: false, errors: ['Telegram alerts are a Pro feature'] };
  if (!/^\d+:[\w-]{30,}$/.test(String(token || ''))) return { ok: false, errors: ['That does not look like a bot token from @BotFather'] };
  if (!/^-?\d+$/.test(String(chatId || ''))) return { ok: false, errors: ['Chat id must be a number'] };
  userProps_().setProperties({ tgToken: token, tgChat: String(chatId) });
  var sent = sendTelegram_('CellPing is connected. Alerts will arrive here.');
  return sent ? { ok: true } : { ok: false, errors: ['Telegram refused the message: check token and chat id'] };
}

// ---------- triggers ----------

function ensureTriggers_() {
  var have = {};
  ScriptApp.getProjectTriggers().forEach(function (t) { have[t.getHandlerFunction()] = true; });
  // Add-on time triggers can run at most once per hour.
  if (!have.runInstant) ScriptApp.newTrigger('runInstant').timeBased().everyHours(1).create();
  if (!have.runDigest) ScriptApp.newTrigger('runDigest').timeBased().atHour(8).everyDays(1).create();
}

function runInstant() { return runAll_('instant'); }
function runDigest() { return runAll_('digest'); }
function runAll_(mode) {
  var total = { sent: false, rows: 0 };
  watched_().forEach(function (id) {
    try {
      var r = run_(mode, SpreadsheetApp.openById(id));
      total.sent = total.sent || r.sent; total.rows += r.rows;
    } catch (e) { console.warn('CellPing: cannot open ' + id + ': ' + e.message); }
  });
  return total;
}
function checkNowFromMenu() {
  var res = run_('all', SpreadsheetApp.getActiveSpreadsheet());
  SpreadsheetApp.getActiveSpreadsheet().toast(res.sent ? 'Alert sent (' + res.rows + ' row(s))' : 'No new matching rows', 'CellPing');
}

/** mode: 'instant' | 'digest' | 'all' */
function run_(mode, ss) {
  var lock = LockService.getUserLock();
  if (!lock.tryLock(20000)) return { sent: false, rows: 0, skipped: 'busy' };
  try {
    var plan = getPlan();
    var today = new Date();
    var id = ss.getId();
    var state = getState_(id);
    var byChannel = { email: [], telegram: [] };
    getRules_(id).forEach(function (rule) {
      var ruleMode = PLANS[plan].digest ? (rule.mode || 'instant') : 'instant';
      if (mode !== 'all' && ruleMode !== mode) return;
      var sh = ss.getSheetByName(rule.sheet);
      if (!sh) return;
      var found = evaluate(rule, sh.getDataRange().getValues(), today);
      var picked;
      if (ruleMode === 'digest') { picked = found; } // a digest lists everything that matches today
      else { var nm = newMatches(rule.id, found, state); state = nm.state; picked = nm.fresh; }
      var ch = (rule.channel === 'telegram' && PLANS[plan].telegram) ? 'telegram' : 'email';
      byChannel[ch].push({ rule: rule, matches: picked });
    });
    setState_(state, id);
    var kind = mode === 'digest' ? 'digest' : 'alert';
    var sent = false, rows = 0;
    ['email', 'telegram'].forEach(function (ch) {
      var msg = buildMessage(ss.getName(), ss.getUrl(), byChannel[ch], kind);
      if (!msg) return;
      rows += byChannel[ch].reduce(function (s, r) { return s + r.matches.length; }, 0);
      if (ch === 'email') { MailApp.sendEmail(Session.getEffectiveUser().getEmail(), msg.subject, msg.text); sent = true; }
      else if (sendTelegram_(msg.text)) sent = true;
    });
    return { sent: sent, rows: rows };
  } finally {
    lock.releaseLock();
  }
}

function sendTelegram_(text) {
  var p = userProps_();
  var token = p.getProperty('tgToken'), chat = p.getProperty('tgChat');
  if (!token || !chat) return false;
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ chat_id: chat, text: String(text).slice(0, 4000), disable_web_page_preview: true }),
    muteHttpExceptions: true
  });
  return res.getResponseCode() === 200;
}
