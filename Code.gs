/**
 * Money tracker <-> Google Sheet (two-way sync)
 * -------------------------------------------------------------
 * The app copies everything into this spreadsheet after each change:
 * Summary, Transactions, Expenses, Income, Monthly, By category,
 * Budgets, EMI loans, EMI schedule, Part payments, Lending,
 * Repayments, Accounts, Goals and Recurring.
 *
 * You can edit these tabs here and the app picks the changes up
 * while it is open (checked every 15 seconds):
 *   Transactions, EMI loans, Part payments, Lending
 * Add a row with the ID cell left empty to create something new;
 * delete a row to delete it. Other tabs are rebuilt by the app.
 * File > Download > Microsoft Excel gives you an .xlsx copy any time.
 *
 * SETUP
 *  1. In the app: More > Excel & Google Sheets > Generate. Copy the secret.
 *  2. Paste it between the quotes on the SECRET line below, then Save.
 *  3. Deploy > New deployment > gear icon > Web app.
 *     Execute as: Me.  Who has access: Anyone.  Deploy.
 *     Approve access (Advanced > Go to project > Allow).
 *  4. Copy the Web app URL into the app and tap "Save & test".
 *  5. Optional: choose setupDailyEmail in the function list at the top
 *     and press Run. You'll get a morning email when money is due back,
 *     an EMI or bill is due, or a spending limit is crossed.
 *
 * If you change this script later, use Deploy > Manage deployments >
 * edit (pencil) > Version: New version, so the URL stays the same.
 * -------------------------------------------------------------
 */
const SECRET = 'PASTE-YOUR-SECRET-HERE';
const EDITABLE = ['Transactions', 'EMI loans', 'Part payments', 'Lending'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!okToken_(p.token)) return out_({ok: false, error: 'Wrong secret'});
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meta = meta_(ss);
  if (p.action === 'pull') return out_({ok: true, savedAt: meta.savedAt, data: loadSnapshot_(ss)});
  if (p.action === 'edits') return out_({ok: true, savedAt: meta.savedAt, editedAt: meta.editedAt, sheets: readEditable_(ss)});
  return out_({ok: true, sheet: ss.getName(), savedAt: meta.savedAt, editedAt: meta.editedAt, now: Date.now()});
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ok: false, error: 'Bad request'}); }
  if (!okToken_(body.token)) return out_({ok: false, error: 'Wrong secret'});
  const lock = LockService.getScriptLock();
  try { lock.waitLock(30000); } catch (err) { return out_({ok: false, error: 'Sheet is busy, try again'}); }
  try {
    if (body.action !== 'push') return out_({ok: false, error: 'Unknown action'});
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const tables = body.tables || [];
    tables.forEach((t, i) => writeTable_(ss, t, body.money || '#,##0.00', i, (body.editable || EDITABLE).indexOf(t.name) >= 0));
    const s1 = ss.getSheetByName('Sheet1');
    if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
    saveSnapshot_(ss, body.data || {});
    const now = Date.now();
    setMeta_(ss, now, null, body.tz || '');
    return out_({ok: true, savedAt: now});
  } catch (err) {
    return out_({ok: false, error: String(err && err.message || err)});
  } finally {
    lock.releaseLock();
  }
}

/* Runs by itself whenever you type in the sheet. */
function onEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (EDITABLE.indexOf(sh.getName()) < 0 || e.range.getRow() < 2) return;
    setMeta_(e.source, null, Date.now(), null);
  } catch (err) { /* ignore */ }
}

function okToken_(t) { return SECRET && SECRET !== 'PASTE-YOUR-SECRET-HERE' && String(t || '') === SECRET; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function metaSheet_(ss) {
  let sh = ss.getSheetByName('_meta');
  if (!sh) { sh = ss.insertSheet('_meta'); sh.getRange('A1:C1').setValues([['savedAt', 'editedAt', 'timezone']]); sh.hideSheet(); }
  return sh;
}
function meta_(ss) {
  const v = metaSheet_(ss).getRange('A2:C2').getValues()[0];
  return {savedAt: Number(v[0]) || 0, editedAt: Number(v[1]) || 0, tz: String(v[2] || '')};
}
function setMeta_(ss, savedAt, editedAt, tz) {
  const sh = metaSheet_(ss), cur = meta_(ss);
  sh.getRange('A2:C2').setValues([[savedAt === null ? cur.savedAt : savedAt, editedAt === null ? cur.editedAt : editedAt, tz === null || tz === '' ? cur.tz : tz]]);
}

function writeTable_(ss, t, money, index, editable) {
  let sh = ss.getSheetByName(t.name);
  if (!sh) sh = ss.insertSheet(t.name, Math.min(index, ss.getNumSheets()));
  const f = sh.getFilter(); if (f) f.remove();
  sh.clear();
  const cols = t.cols || [], nc = cols.length, rows = t.rows || [];
  if (!nc) return;
  const vals = [cols.map(c => c.h)], fmts = [cols.map(() => '@')], wts = [cols.map(() => 'bold')], bgs = [cols.map(() => editable ? '#0a7a45' : '#1240e0')], fcs = [cols.map(() => '#ffffff')];
  rows.forEach(r => {
    const v = [], fm = [], w = [], bg = [], fc = [];
    for (let i = 0; i < nc; i++) {
      const c = r[i];
      const o = (c !== null && typeof c === 'object') ? c : {v: c};
      const ty = o.t || cols[i].t || 's';
      let val = o.f ? '=' + o.f : (o.v === null || o.v === undefined ? '' : o.v);
      let nf = '@';
      if (o.f || typeof o.v === 'number') nf = ty === 'm' ? money : ty === 'p' ? '0%' : ty === 'd' ? 'dd mmm yyyy' : ty === 'n2' ? '0.00' : '#,##0';
      else if (ty === 'd' && /^\d{4}-\d{2}-\d{2}$/.test(String(o.v))) nf = 'dd mmm yyyy';
      else if (typeof val === 'string' && val === '' && (ty === 'm' || ty === 'n' || ty === 'n2' || ty === 'd' || ty === 'p')) nf = ty === 'm' ? money : ty === 'd' ? 'dd mmm yyyy' : ty === 'p' ? '0%' : '0.##';
      v.push(val); fm.push(nf); w.push(o.b || o.sec ? 'bold' : 'normal'); bg.push(o.sec ? '#eef2ff' : null); fc.push(null);
    }
    vals.push(v); fmts.push(fm); wts.push(w); bgs.push(bg); fcs.push(fc);
  });
  const rg = sh.getRange(1, 1, vals.length, nc);
  rg.setNumberFormats(fmts);
  rg.setValues(vals);
  rg.setFontWeights(wts); rg.setBackgrounds(bgs); rg.setFontColors(fcs);
  if (editable) {
    // give new rows the right formats too
    const extra = sh.getRange(vals.length + 1, 1, 200, nc);
    extra.setNumberFormats(Array.from({length: 200}, () => cols.map(c => c.t === 'm' ? money : c.t === 'd' ? 'dd mmm yyyy' : (c.t === 'n' || c.t === 'n2') ? '0.##' : '@')));
    sh.getRange(1, 1, Math.max(1, vals.length + 200), 1).setFontColor('#888888');
    sh.getRange(1, 1).setFontColor('#ffffff').setNote('Leave the ID empty on new rows. The app fills it in.');
  }
  sh.setFrozenRows(1);
  cols.forEach((c, i) => sh.setColumnWidth(i + 1, Math.round((c.w || 14) * 7.5)));
  if (t.filter && rows.length) sh.getRange(1, 1, t.fend || vals.length, nc).createFilter();
}

function readEditable_(ss) {
  const tz = ss.getSpreadsheetTimeZone(), res = {};
  EDITABLE.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 1) return;
    const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
    res[name] = v.map(r => r.map(c => c instanceof Date ? Utilities.formatDate(c, tz, 'yyyy-MM-dd') : c));
  });
  return res;
}

function saveSnapshot_(ss, data) {
  let sh = ss.getSheetByName('_data');
  if (!sh) { sh = ss.insertSheet('_data'); sh.hideSheet(); }
  sh.clear();
  const s = JSON.stringify(data), parts = [];
  for (let i = 0; i < s.length; i += 40000) parts.push([s.slice(i, i + 40000)]);
  if (parts.length) sh.getRange(1, 1, parts.length, 1).setNumberFormat('@').setValues(parts);
}
function loadSnapshot_(ss) {
  const sh = (ss || SpreadsheetApp.getActiveSpreadsheet()).getSheetByName('_data');
  if (!sh || sh.getLastRow() < 1) return null;
  const s = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]).join('');
  try { return s ? JSON.parse(s) : null; } catch (err) { return null; }
}

/* ---------- daily email ---------- */
function setupDailyEmail() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyCheck').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(8).create();
  dailyCheck(true);
}

function dailyCheck(force) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const d = loadSnapshot_(ss);
  if (!d) return;
  const tz = meta_(ss).tz || Session.getScriptTimeZone();
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const st = d.settings || {}, lead = Number(st.lead) || 3, base = st.base || 'INR';
  const fmt = n => base + ' ' + Math.round(Number(n) || 0).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  const days = (a, b) => { const p = s => s.split('-').map(Number); const x = p(a), y = p(b); return Math.round((Date.UTC(y[0], y[1] - 1, y[2]) - Date.UTC(x[0], x[1] - 1, x[2])) / 864e5); };
  const when = n => n < 0 ? (-n) + ' day(s) overdue' : n === 0 ? 'due today' : 'due in ' + n + ' day(s)';
  const items = [];
  (d.loans || []).forEach(l => {
    const out = (Number(l.amount) || 0) - (l.pays || []).reduce((s, p) => s + (Number(p.amount) || 0), 0);
    if (l.closed || out <= 0.004 || !l.due) return;
    const n = days(today, l.due);
    if (n <= lead) items.push((l.kind === 'lent' ? l.person + ' owes you ' : 'You owe ' + l.person + ' ') + fmt(out) + ', ' + when(n));
  });
  (d.recurring || []).forEach(r => {
    if (!r.active || r.auto || !r.next) return;
    const n = days(today, r.next);
    if (n <= lead) items.push((r.note || 'Bill') + ' ' + fmt(r.amount) + ', ' + when(n));
  });
  (d.emis || []).forEach(L => {
    if (L.closed || !L.start) return;
    const day = Number(String(L.start).slice(8)) || 1;
    for (let k = 0; k < (Number(L.months) || 0) + 24; k++) {
      const s = String(L.start).split('-').map(Number);
      const dt = new Date(Date.UTC(s[0], s[1] - 1 + k, 1));
      const dimN = new Date(Date.UTC(dt.getUTCFullYear(), dt.getUTCMonth() + 1, 0)).getUTCDate();
      const ds = dt.getUTCFullYear() + '-' + ('0' + (dt.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + Math.min(day, dimN)).slice(-2);
      if (ds < today) continue;
      const n = days(today, ds);
      if (n <= lead && k < Number(L.months)) items.push((L.name || 'Loan') + ' EMI ' + when(n));
      break;
    }
  });
  const month = today.slice(0, 7);
  const spent = (d.tx || []).filter(t => t.type === 'expense' && String(t.date).slice(0, 7) === month).reduce((s, t) => s + (Number(t.amount) || 0), 0);
  const lim = Number((d.budget || {}).monthly) || 0, ap = Number(st.alertPct) || 80;
  if (lim > 0 && spent / lim * 100 >= ap) items.push('Spent ' + fmt(spent) + ' of your ' + fmt(lim) + ' monthly limit (' + Math.round(spent / lim * 100) + '%)');
  if (!items.length && force !== true) return;
  const body = items.length ? items.map(x => '• ' + x).join('\n') : 'Nothing is due. Daily emails are set up and will arrive when something needs attention.';
  MailApp.sendEmail({to: Session.getEffectiveUser().getEmail(), subject: items.length ? 'Money tracker: ' + items.length + ' reminder' + (items.length > 1 ? 's' : '') : 'Money tracker: daily email is on', body: body + '\n\nOpen your Money tracker app for details.'});
}
