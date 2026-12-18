/**
 * CellPing — rules engine (pure functions, no Google services).
 * Loaded by Apps Script as a .gs file and by Node tests through vm.
 */

var PLANS = {
  free: { maxRules: 1, digest: false, telegram: false },
  pro: { maxRules: 50, digest: true, telegram: true }
};

var OPS = {
  gt: 'is greater than',
  lt: 'is less than',
  eq: 'equals',
  contains: 'contains',
  empty: 'is empty',
  not_empty: 'is not empty',
  due_within: 'is a date within N days (or overdue)'
};

function colIndex(letters) {
  var s = String(letters || '').trim().toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(s)) throw new Error('Column must be a letter like A or AB, got "' + letters + '"');
  var n = 0;
  for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
  return n - 1;
}

function validateRule(rule, plan, existingCount) {
  var errors = [];
  var p = PLANS[plan] || PLANS.free;
  if (!rule || typeof rule !== 'object') return ['Rule is missing'];
  if (!rule.sheet) errors.push('Choose a sheet');
  try { colIndex(rule.column); } catch (e) { errors.push(e.message); }
  if (!OPS[rule.op]) errors.push('Unknown condition "' + rule.op + '"');
  var needsValue = ['gt', 'lt', 'eq', 'contains', 'due_within'].indexOf(rule.op) >= 0;
  if (needsValue && (rule.value === undefined || rule.value === null || String(rule.value).trim() === '')) errors.push('This condition needs a value');
  if ((rule.op === 'gt' || rule.op === 'lt' || rule.op === 'due_within') && rule.value !== undefined && isNaN(Number(rule.value))) errors.push('Value must be a number');
  if (rule.mode === 'digest' && !p.digest) errors.push('Daily digest is a Pro feature');
  if (rule.channel === 'telegram' && !p.telegram) errors.push('Telegram alerts are a Pro feature');
  if (!rule.id && existingCount >= p.maxRules) errors.push('Your plan allows ' + p.maxRules + ' rule(s). Upgrade to Pro for more.');
  return errors;
}

function toNumber(v) {
  if (typeof v === 'number') return v;
  if (v === null || v === undefined || v === '') return NaN;
  var s = String(v).replace(/[€$£\s]/g, '');
  if (/^-?\d{1,3}(\.\d{3})*(,\d+)?$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
  else s = s.replace(/,/g, '');
  return Number(s);
}

function toDate(v) {
  if (v instanceof Date) return v;
  if (v === null || v === undefined || v === '') return null;
  var d = new Date(v);
  return isNaN(d.getTime()) ? null : d;
}

function dayDiff(a, b) {
  var ua = Date.UTC(a.getFullYear(), a.getMonth(), a.getDate());
  var ub = Date.UTC(b.getFullYear(), b.getMonth(), b.getDate());
  return Math.round((ua - ub) / 86400000);
}

function matches(rule, cell, today) {
  var isEmpty = cell === null || cell === undefined || String(cell).trim() === '';
  switch (rule.op) {
    case 'empty': return isEmpty;
    case 'not_empty': return !isEmpty;
    case 'gt': return !isEmpty && toNumber(cell) > Number(rule.value);
    case 'lt': return !isEmpty && toNumber(cell) < Number(rule.value);
    case 'eq': return !isEmpty && String(cell).trim().toLowerCase() === String(rule.value).trim().toLowerCase();
    case 'contains': return !isEmpty && String(cell).toLowerCase().indexOf(String(rule.value).toLowerCase()) >= 0;
    case 'due_within': {
      var d = toDate(cell);
      if (!d) return false;
      return dayDiff(d, today) <= Number(rule.value);
    }
    default: return false;
  }
}

/**
 * rows: 2D array of the sheet values, first row = header.
 * Returns [{row (1-based sheet row), value, label}] where label is the first non-empty cell of the row.
 */
function evaluate(rule, rows, today) {
  var c = colIndex(rule.column);
  var out = [];
  for (var r = 1; r < rows.length; r++) {
    var row = rows[r] || [];
    if (row.every(function (x) { return x === '' || x === null || x === undefined; })) continue;
    if (matches(rule, row[c], today)) {
      var label = '';
      for (var i = 0; i < row.length; i++) { if (String(row[i]).trim() !== '') { label = String(row[i]); break; } }
      out.push({ row: r + 1, value: row[c], label: label });
    }
  }
  return out;
}

/**
 * Only notify rows that newly match (no repeat every run).
 * A row that stops matching is forgotten, so it can alert again later.
 * state: { [ruleId]: [rowKey,...] }
 */
function rowKey(m) { return m.row + '|' + String(m.label).slice(0, 40); }

function newMatches(ruleId, found, state) {
  var before = {};
  (state[ruleId] || []).forEach(function (k) { before[k] = true; });
  var fresh = found.filter(function (m) { return !before[rowKey(m)]; });
  var next = {};
  Object.keys(state).forEach(function (k) { next[k] = state[k]; });
  next[ruleId] = found.map(rowKey);
  return { fresh: fresh, state: next };
}

function describe(rule) {
  var v = (rule.op === 'empty' || rule.op === 'not_empty') ? '' : ' ' + rule.value;
  if (rule.op === 'due_within') return 'Column ' + rule.column + ' due within ' + rule.value + ' day(s)';
  return 'Column ' + rule.column + ' ' + OPS[rule.op] + v;
}

function formatValue(v) {
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  return String(v);
}

/** results: [{rule, matches}] → {subject, text} ; returns null when nothing to send */
function buildMessage(fileName, url, results, kind) {
  var withHits = results.filter(function (r) { return r.matches.length > 0; });
  if (!withHits.length) return null;
  var total = withHits.reduce(function (s, r) { return s + r.matches.length; }, 0);
  var lines = [];
  withHits.forEach(function (r) {
    lines.push('• ' + (r.rule.name || describe(r.rule)) + ' — sheet "' + r.rule.sheet + '" (' + r.matches.length + ')');
    r.matches.slice(0, 20).forEach(function (m) {
      lines.push('   row ' + m.row + ': ' + m.label + ' → ' + formatValue(m.value));
    });
    if (r.matches.length > 20) lines.push('   …and ' + (r.matches.length - 20) + ' more');
  });
  var subject = (kind === 'digest' ? 'Daily digest' : 'Alert') + ': ' + total + ' row(s) in "' + fileName + '"';
  return { subject: subject, text: subject + '\n\n' + lines.join('\n') + '\n\nOpen the sheet: ' + url + '\n\n— CellPing' };
}

if (typeof module !== 'undefined') {
  module.exports = { PLANS: PLANS, OPS: OPS, colIndex: colIndex, validateRule: validateRule, toNumber: toNumber, matches: matches, evaluate: evaluate, newMatches: newMatches, describe: describe, buildMessage: buildMessage, rowKey: rowKey };
}
