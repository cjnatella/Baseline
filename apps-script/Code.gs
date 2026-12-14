/**
 * Baseline: the feed between the app and your sheets.
 * Version 2 (December 2026): Clear Mornings sends its last-drink time and a backup of its record.
 *
 * Paste this into Extensions > Apps Script in the "Baseline" sheet, then:
 *  1. Choose "setup" in the function menu and click Run once. Allow access when Google asks.
 *     It creates the app token and writes it to the Settings tab (cell B2).
 *  2. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone. Deploy, then copy the web app URL.
 *  3. In Baseline on your phone, open Settings and paste the URL and the token.
 *
 * It only reads The Season and the Final Budget sheet. It writes only to this sheet: the Journal tab, and the Clear Mornings tab when Clear Mornings is linked.
 * After changing this script later, use Deploy > Manage deployments > Edit > New version, so the URL stays the same.
 */

const JOURNAL_HEAD = ['Date', 'No alcohol', 'Movement', 'Protein', 'Bed on time', 'Rating (1 to 5)', 'Line', 'Tomorrow', 'Anything harder', 'Saved at'];
const JOURNAL_KEYS = ['date', 'noAlcohol', 'movement', 'protein', 'bed', 'rating', 'line', 'tomorrow', 'harder', 'savedAt'];

/* ---------- setup and requests ---------- */

function setup() {
  const ss = SpreadsheetApp.getActive();
  ensureJournal_(ss);
  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty('TOKEN');
  if (!token) { token = Utilities.getUuid().replace(/-/g, ''); props.setProperty('TOKEN', token); }
  ss.getSheetByName('Settings').getRange('A2:B2').setValues([['App token', token]]);
  // open both sheets now, so Google asks for access during setup rather than on the phone
  SpreadsheetApp.openById(setting_('The Season sheet')).getName();
  SpreadsheetApp.openById(setting_('Final Budget sheet')).getName();
  Logger.log('Setup done. The token is in Settings!B2.');
}

function doGet(e) {
  if (!authorised_(e && e.parameter && e.parameter.token)) return json_({ ok: false, error: 'The token does not match. Check it in Baseline\'s settings.' });
  return json_({ ok: true, data: feed_() });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'The request could not be read.' }); }
  if (!authorised_(body.token)) return json_({ ok: false, error: 'The token does not match. Check it in Baseline\'s settings.' });
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (body.action === 'cm') { saveClearMornings_(body); SpreadsheetApp.flush(); return json_({ ok: true, data: { received: true } }); }
    if (body.action === 'journal') saveJournal_(body.entry || {});
    else return json_({ ok: false, error: 'Unknown action: ' + body.action });
    SpreadsheetApp.flush();
    return json_({ ok: true, data: { journal: journal_(90) } });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function authorised_(token) {
  const saved = PropertiesService.getScriptProperties().getProperty('TOKEN');
  return !!saved && token === saved;
}

function feed_() {
  const out = { generated: new Date().toISOString(), errors: {} };
  try { out.training = training_(); } catch (err) { out.errors.training = String(err && err.message || err); }
  try { out.money = money_(); } catch (err) { out.errors.money = String(err && err.message || err); }
  try { out.journal = journal_(90); } catch (err) { out.errors.journal = String(err && err.message || err); }
  try { out.sobriety = sobriety_(); } catch (err) { out.errors.sobriety = String(err && err.message || err); }
  return out;
}

/* ---------- The Season (read only) ---------- */

function training_() {
  const ss = SpreadsheetApp.openById(setting_('The Season sheet'));
  const tz = tz_();
  const settings = labelled_(ss.getSheetByName('Settings').getRange('A5:B30').getDisplayValues());
  const daily = parseDaily_(ss.getSheetByName('Daily Log').getDataRange().getValues(), function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); });
  const club = ss.getSheetByName('Club');
  let game = null;
  if (club && club.getLastRow() >= 2) {
    const json = club.getRange(2, 1, club.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }).join('');
    try { game = JSON.parse(json); } catch (err) { game = null; }
  }
  return {
    proteinTarget: num_(settings['Daily protein target (g)']),
    stepTarget: num_(settings['Daily step target']),
    bedBy: settings['In bed by'] || '',
    kickoff: settings['Kick-off date'] || '',
    startWeight: num_(settings['Starting weight (kg)']),
    goalWeight: num_(settings['Goal weight (kg)']),
    days: daily,
    season: parseGame_(game)
  };
}

/* Daily Log: header in row 1. Keeps the last 84 days up to today. */
function parseDaily_(values, fmt) {
  const head = values[0].map(String);
  const col = function (name) { return head.indexOf(name); };
  const c = {
    date: col('Date'), steps: col('Steps'), walk: col('Evening walk'), protein: col('Protein target hit'),
    bed: col('In bed on time'), cooked: col('Cooked dinner at home'), mood: col('Mood (1–5)'), energy: col('Energy (1–5)'),
    proteinG: col('Protein logged (g)'), weight: col('Weight (kg)'), basics: col('Basics hit (of 4)')
  };
  const today = fmt(new Date());
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    const raw = r[c.date];
    if (!raw) continue;
    const date = Object.prototype.toString.call(raw) === '[object Date]' ? fmt(raw) : String(raw);
    if (!/^\d{4}-\d\d-\d\d$/.test(date) || date > today) continue;
    const pick = function (k) { return c[k] < 0 ? '' : r[c[k]]; };
    out.push({
      date: date, steps: numOrNull_(pick('steps')), walk: pick('walk') === true, protein: pick('protein') === true,
      bed: pick('bed') === true, cooked: pick('cooked') === true, mood: numOrNull_(pick('mood')), energy: numOrNull_(pick('energy')),
      proteinG: numOrNull_(pick('proteinG')), weight: numOrNull_(pick('weight')), basics: numOrNull_(pick('basics'))
    });
  }
  return out.slice(-84);
}

/* The game save: the current season's dated matches, played or booked. */
function parseGame_(game) {
  if (!game || !game.seasons || !game.seasons.length) return null;
  const s = game.seasons[game.seasons.length - 1];
  const all = (s.matches || []).concat(s.po && s.po.matches ? s.po.matches : []);
  const matches = all.filter(function (m) { return m.date || (m.result && m.result.date); }).map(function (m) {
    const r = m.result;
    return { date: r && r.date ? r.date : m.date, workout: m.workout || '', played: !!r, outcome: r ? r.outcome || '' : '', position: r && r.posAfter ? r.posAfter : null };
  }).sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  const played = all.filter(function (m) { return m.result; }).length;
  const measures = (game.measures || []).filter(function (x) { return x.weight; }).map(function (x) { return { date: x.date, weight: Number(x.weight) }; });
  return { number: s.n || game.seasons.length, status: s.status || '', played: played, total: all.length, matches: matches, measures: measures.slice(-12) };
}

/* ---------- Final Budget (read only, from the Dashboard tab) ---------- */

function money_() {
  const sh = SpreadsheetApp.openById(setting_('Final Budget sheet')).getSheetByName('Dashboard');
  const rows = Math.min(sh.getLastRow(), 120);
  return parseDashboard_(sh.getRange(1, 1, rows, 14).getDisplayValues());
}

function parseDashboard_(v) {
  const cell = function (r, c) { return v[r] && v[r][c] != null ? String(v[r][c]).trim() : ''; };
  const find = function (label) {
    for (let r = 0; r < v.length; r++) for (let c = 0; c < v[r].length; c++) if (cell(r, c) === label) return { r: r, c: c };
    return null;
  };
  const card = function (label) {
    const at = find(label);
    return at ? { value: cell(at.r + 1, at.c), note: cell(at.r + 2, at.c) } : { value: '', note: '' };
  };
  const out = {
    cycle: cell(1, 1),
    todayLine: cell(2, 1),
    takeHome: card('Take-home pay'), committed: card('Committed spending'), debtPayments: card('Debt payments this cycle'),
    allowance: card('Left for other spending'), spent: card('Spent so far'), left: card('Left to spend'),
    perDay: card('Safe to spend per day'), pace: card('Spending pace'), debt: card('Debt now (all debt)'),
    repaid: card('Repaid so far'), debtFree: card('Debt-free date'), food: card('Food shopping so far'),
    sideIncome: card('Side income this cycle'), saving: card('Saving this cycle'), cardsCleared: card('Cards cleared'),
    daysToPay: null, nextPay: '', foodLeft: '', foodBudget: '', accounts: [], upcoming: []
  };
  const pay = /Next pay day: ([^(]+?) \((\d+) days? away\)/.exec(out.todayLine);
  if (pay) { out.nextPay = pay[1].trim(); out.daysToPay = Number(pay[2]); }
  const d2p = find('Days to next pay day');
  if (d2p) for (let c = d2p.c + 1; c < v[d2p.r].length; c++) if (/^\d+$/.test(cell(d2p.r, c))) { out.daysToPay = Number(cell(d2p.r, c)); break; }
  const food = /of (£[\d,.]+) food budget, (£[\d,.]+) left/.exec(out.food.note);
  if (food) { out.foodBudget = food[1]; out.foodLeft = food[2]; }
  const acc = find('Debt by account');
  if (acc) {
    for (let r = acc.r + 2; r < v.length; r++) {
      const name = cell(r, acc.c);
      if (!name) break;
      out.accounts.push({ name: name, balance: cell(r, acc.c + 1), clearedBy: cell(r, acc.c + 2) });
    }
  }
  const up = find('Coming up in the next 7 days');
  if (up) {
    for (let r = up.r + 2; r < v.length; r++) {
      const date = cell(r, up.c);
      if (!date) break;
      out.upcoming.push({ date: date, amount: cell(r, up.c + 1), what: cell(r, up.c + 2) });
    }
  }
  return out;
}

/* ---------- Journal (this sheet) ---------- */

function ensureJournal_(ss) {
  let sh = ss.getSheetByName('Journal');
  if (!sh) sh = ss.insertSheet('Journal', 0);
  if (sh.getLastRow() < 1 || String(sh.getRange(1, 1).getValue()) !== 'Date') sh.getRange(1, 1, 1, JOURNAL_HEAD.length).setValues([JOURNAL_HEAD]).setFontWeight('bold');
  sh.getRange('A:A').setNumberFormat('@');
  sh.setFrozenRows(1);
  return sh;
}

function journal_(limit) {
  const sh = ensureJournal_(SpreadsheetApp.getActive());
  if (sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, JOURNAL_HEAD.length).getValues();
  return values.filter(function (r) { return r[0]; }).map(function (r) {
    const o = {};
    JOURNAL_KEYS.forEach(function (k, i) { o[k] = cellOut_(r[i]); });
    o.date = String(o.date);
    return o;
  }).sort(function (a, b) { return a.date < b.date ? -1 : 1; }).slice(-limit);
}

function saveJournal_(entry) {
  const date = String(entry.date || '');
  if (!/^\d{4}-\d\d-\d\d$/.test(date)) throw new Error('The entry has no date.');
  const sh = ensureJournal_(SpreadsheetApp.getActive());
  const row = [date, !!entry.noAlcohol, !!entry.movement, !!entry.protein, !!entry.bed,
    entry.rating ? Number(entry.rating) : '', String(entry.line || '').slice(0, 2000), String(entry.tomorrow || ''),
    String(entry.harder || '').slice(0, 2000), Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm')];
  const last = sh.getLastRow();
  const dates = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  const at = dates.indexOf(date);
  if (at >= 0) sh.getRange(at + 2, 1, 1, row.length).setValues([row]);
  else sh.getRange(last + 1, 1, 1, row.length).setValues([row]);
}

/* ---------- Clear Mornings (this sheet's Clear Mornings tab) ---------- */

function saveClearMornings_(body) {
  const last = Number(body.lastDrink);
  if (!last || isNaN(last)) throw new Error('No last-drink time was sent.');
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Clear Mornings');
  if (!sh) sh = ss.insertSheet('Clear Mornings');
  sh.clear();
  const tz = tz_();
  sh.getRange(1, 1, 5, 2).setValues([
    ['Sent by Clear Mornings. Do not edit: it is rewritten after each change in the app.', ''],
    ['Last drink', Utilities.formatDate(new Date(last), tz, 'yyyy-MM-dd HH:mm')],
    ['Last drink (ms)', String(last)],
    ['Urges logged', body.urges == null ? '' : Number(body.urges)],
    ['Sent at', Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm')]
  ]);
  sh.getRange('B2:B3').setNumberFormat('@');
  const record = String(body.record || '');
  if (record) {
    sh.getRange(7, 1).setValue('Backup of the Clear Mornings record (restore it from the app if ever needed):');
    const chunks = [];
    for (let i = 0; i < record.length; i += 40000) chunks.push([record.slice(i, i + 40000)]);
    sh.getRange(8, 1, chunks.length, 1).setNumberFormat('@').setValues(chunks);
  }
}

function sobriety_() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Clear Mornings');
  if (!sh || sh.getLastRow() < 5) return null;
  const v = sh.getRange(1, 1, 5, 2).getDisplayValues();
  const last = Number(v[2][1]);
  if (!last) return null;
  return { lastDrink: last, sentAt: v[4][1] };
}

/* ---------- helpers ---------- */

function setting_(label) {
  const v = SpreadsheetApp.getActive().getSheetByName('Settings').getRange('A1:B20').getDisplayValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]).trim() === label) return String(v[i][1]).trim();
  throw new Error('Settings has no "' + label + '" row.');
}
function labelled_(rows) { const o = {}; rows.forEach(function (r) { if (r[0]) o[String(r[0]).trim()] = String(r[1]).trim(); }); return o; }
function num_(s) { const n = Number(String(s || '').replace(/[£,%\s]/g, '')); return isNaN(n) ? null : n; }
function numOrNull_(v) { if (v === '' || v == null) return null; const n = Number(v); return isNaN(n) ? null : n; }
function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }
function cellOut_(v) { return Object.prototype.toString.call(v) === '[object Date]' ? Utilities.formatDate(v, tz_(), 'yyyy-MM-dd HH:mm') : v; }
function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

/* Run from the editor to see what the app will receive, without the token. */
function checkFeed() {
  const f = feed_();
  Logger.log(JSON.stringify({ errors: f.errors, money: f.money && { left: f.money.left, perDay: f.money.perDay, daysToPay: f.money.daysToPay, foodLeft: f.money.foodLeft, debt: f.money.debt, debtFree: f.money.debtFree, upcoming: f.money.upcoming }, training: f.training && { proteinTarget: f.training.proteinTarget, days: f.training.days.slice(-3), season: f.training.season && { number: f.training.season.number, played: f.training.season.played, matches: f.training.season.matches.slice(0, 6), measures: f.training.season.measures } }, journal: (f.journal || []).length }));
}
