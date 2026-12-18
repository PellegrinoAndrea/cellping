// End-to-end test of Code.js with fake Apps Script services.
const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function makeEnv({ rows, trialStart, now = Date.now(), edition }) {
  const props = new Map();
  if (trialStart !== undefined) props.set('trialStart', String(trialStart));
  const mails = [];
  const telegrams = [];
  const triggers = [];
  const toasts = [];
  const sheet = { getDataRange: () => ({ getValues: () => rows.value }) };
  const ss = {
    getId: () => 'SS1', getName: () => 'Stock', getUrl: () => 'https://docs.google.com/spreadsheets/d/SS1',
    getSheets: () => [{ getName: () => 'Inventory' }],
    getSheetByName: n => (n === 'Inventory' ? sheet : null),
    toast: (t) => toasts.push(t),
  };
  let uuid = 0;
  const ctx = {
    console,
    Date: class extends Date { static now() { return now; } },
    JSON, Math, String, Number, Object, Array, Error, isNaN,
    PropertiesService: {
      getUserProperties: () => ({
        getProperty: k => (props.has(k) ? props.get(k) : null),
        setProperty: (k, v) => props.set(k, v),
        setProperties: o => Object.entries(o).forEach(([k, v]) => props.set(k, v)),
      }),
    },
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, openById: id => { if (id !== 'SS1') throw new Error('no access'); return ss; } },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'owner@example.com' }) },
    MailApp: { sendEmail: (to, subject, body) => mails.push({ to, subject, body }) },
    UrlFetchApp: { fetch: (url, opt) => { telegrams.push({ url, body: JSON.parse(opt.payload) }); return { getResponseCode: () => 200 }; } },
    Utilities: { getUuid: () => 'rule-' + (++uuid) },
    LockService: { getUserLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    ScriptApp: {
      getProjectTriggers: () => triggers.map(h => ({ getHandlerFunction: () => h })),
      newTrigger: h => { const b = { timeBased: () => b, everyHours: () => b, atHour: () => b, everyDays: () => b, create: () => triggers.push(h) }; return b; },
    },
  };
  vm.createContext(ctx);
  for (const f of ['Rules.js', 'Code.js']) vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'src', f), 'utf8'), ctx, { filename: f });
  if (edition) vm.runInContext("EDITION = '" + edition + "'", ctx);
  return { ctx, props, mails, telegrams, triggers, toasts };
}

const header = ['Item', 'Owner', 'Stock'];

test('free plan after trial: one rule, hourly email only once per new row, triggers created once', () => {
  const rows = { value: [header, ['Blue mug', 'Ann', 3], ['Red mug', 'Bob', 12]] };
  const env = makeEnv({ rows, trialStart: Date.now() - 30 * 86400000 });
  const { ctx } = env;
  assert.strictEqual(ctx.getPlan(), 'free');
  const r = ctx.saveRule({ name: 'Low stock', sheet: 'Inventory', column: 'C', op: 'lt', value: '5' });
  assert.ok(r.ok, JSON.stringify(r));
  assert.deepStrictEqual(env.triggers.sort(), ['runDigest', 'runInstant']);
  const second = ctx.saveRule({ sheet: 'Inventory', column: 'C', op: 'gt', value: '100' });
  assert.ok(!second.ok && /allows 1 rule/.test(second.errors.join()));

  ctx.runInstant();
  assert.strictEqual(env.mails.length, 1);
  assert.match(env.mails[0].subject, /Alert: 1 row\(s\) in "Stock"/);
  assert.match(env.mails[0].body, /row 2: Blue mug → 3/);

  ctx.runInstant();
  assert.strictEqual(env.mails.length, 1, 'same row must not alert twice');

  rows.value.push(['Green mug', 'Cy', 1]);
  ctx.runInstant();
  assert.strictEqual(env.mails.length, 2);
  assert.match(env.mails[1].body, /Green mug/);
  assert.doesNotMatch(env.mails[1].body, /Blue mug/);

  ctx.saveRule(Object.assign({}, JSON.parse(env.props.get('rules:SS1'))[0]));
  assert.strictEqual(env.triggers.length, 2, 'no duplicate triggers');
});

test('pro trial: daily digest and Telegram channel', () => {
  const rows = { value: [header, ['Blue mug', 'Ann', 3], ['Red mug', '', 12]] };
  const env = makeEnv({ rows });
  const { ctx } = env;
  assert.strictEqual(ctx.getPlan(), 'pro', 'new users start a 14-day trial');
  const tg = ctx.saveTelegram('123456:' + 'A'.repeat(35), '987');
  assert.ok(tg.ok, JSON.stringify(tg));
  assert.strictEqual(env.telegrams.length, 1, 'connection test message');
  assert.ok(ctx.saveRule({ sheet: 'Inventory', column: 'B', op: 'empty', mode: 'digest', channel: 'telegram' }).ok);
  assert.ok(ctx.saveRule({ sheet: 'Inventory', column: 'C', op: 'lt', value: 5 }).ok);

  ctx.runInstant(); // only the instant email rule fires
  assert.strictEqual(env.mails.length, 1);
  assert.strictEqual(env.telegrams.length, 1);

  ctx.runDigest();
  ctx.runDigest(); // a digest repeats every day by design
  assert.strictEqual(env.telegrams.length, 3);
  assert.match(env.telegrams[1].body.text, /^Daily digest: 1 row\(s\)/);
  assert.match(env.telegrams[1].body.text, /row 3: Red mug/);
  assert.strictEqual(env.telegrams[1].body.chat_id, '987');
});

test('rejects bad Telegram token and missing sheet does not crash', () => {
  const rows = { value: [header] };
  const env = makeEnv({ rows });
  assert.ok(!env.ctx.saveTelegram('nope', '1').ok);
  env.props.set('rules:SS1', JSON.stringify([{ id: 'x', sheet: 'Gone', column: 'A', op: 'not_empty' }]));
  env.props.set('watched', JSON.stringify(['SS1', 'LOST']));
  const res = env.ctx.runInstant();
  assert.deepStrictEqual({ sent: res.sent, rows: res.rows }, { sent: false, rows: 0 });
});

test('check now from menu shows a toast', () => {
  const rows = { value: [header, ['Blue mug', 'Ann', 3]] };
  const env = makeEnv({ rows });
  env.ctx.saveRule({ sheet: 'Inventory', column: 'C', op: 'lt', value: 5 });
  env.ctx.checkNowFromMenu();
  assert.match(env.toasts[0], /Alert sent \(1 row/);
});

test('template edition is always Pro, even after the trial', () => {
  const env = makeEnv({ rows: { value: [header] }, trialStart: 1, edition: 'template' });
  assert.strictEqual(env.ctx.getPlan(), 'pro');
});

test('addon edition falls back to Free after an old trial', () => {
  const env = makeEnv({ rows: { value: [header] }, trialStart: 1 });
  assert.strictEqual(env.ctx.getPlan(), 'free');
});
