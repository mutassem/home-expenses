// مصاريف البيت — الخادم (Google Apps Script) — الإصدار 3
// يُلصق هذا الملف في Code.gs داخل Extensions > Apps Script من جدول Google Sheets.

const EXP = 'المصاريف', BUD = 'الميزانيات', QK = 'الأزرار السريعة', FIX = 'المصاريف الثابتة', DEBT = 'الديون', SUM = 'الملخص';
const CATS = ['طعام وخضار', 'فواتير', 'مازوت وغاز', 'الأولاد والمدرسة', 'صحة', 'ملابس', 'مواصلات', 'متفرقات'];
const TOTAL_KEY = 'الميزانية العامة للشهر';
const EHEAD = ['المعرّف', 'التاريخ', 'المبلغ', 'التصنيف', 'ملاحظة', 'أضافه', 'وقت الإضافة', 'الفاتورة', 'معرّف الجهاز'];
const DHEAD = ['المعرّف', 'التاريخ', 'الجهة', 'النوع', 'المبلغ', 'ملاحظة', 'أضافه', 'وقت الإضافة', 'معرّف المصروف'];
const QHEAD = ['الاسم', 'المبلغ', 'التصنيف'];
const FHEAD = ['المعرّف', 'الاسم', 'المبلغ', 'التصنيف', 'يوم الشهر', 'آخر شهر'];
const DEBT_TYPES = ['دين', 'سداد'];

function doGet() {
  const t = HtmlService.createTemplateFromFile('Index');
  let boot = 'null';
  try { boot = JSON.stringify(getData()).replace(/</g, '\\u003c').replace(/\u2028/g, '\\u2028').replace(/\u2029/g, '\\u2029'); } catch (err) {}
  t.boot = boot;
  return t.evaluate()
    .setTitle('مصاريف البيت')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ---------- الذاكرة المؤقتة ----------
// نسخة جاهزة من البيانات على خادم Google، تُحدَّث بعد كل إضافة أو تعديل،
// وتُمسح عند تعديل الجدول يدوياً (onEdit) أو بعد 6 ساعات.
const CK = 'data_v3', CHUNK = 25000;
function getData() { return cacheGet_() || refresh_(); }
function refresh_() { const d = readAll_(); cachePut_(d); return d; }
function cachePut_(d) {
  const cache = CacheService.getScriptCache(), s = JSON.stringify(d), n = Math.ceil(s.length / CHUNK);
  try {
    if (n > 80) { cache.remove(CK + '_n'); return; }
    const o = {};
    for (let i = 0; i < n; i++) o[CK + '_' + i] = s.substr(i * CHUNK, CHUNK);
    o[CK + '_n'] = String(n);
    cache.putAll(o, 21600);
  } catch (err) { try { cache.remove(CK + '_n'); } catch (e) {} }
}
function cacheGet_() {
  try {
    const cache = CacheService.getScriptCache(), n = Number(cache.get(CK + '_n'));
    if (!n) return null;
    const keys = []; for (let i = 0; i < n; i++) keys.push(CK + '_' + i);
    const m = cache.getAll(keys); let s = '';
    for (const k of keys) { if (m[k] == null) return null; s += m[k]; }
    return JSON.parse(s);
  } catch (err) { return null; }
}
function onEdit() { try { CacheService.getScriptCache().remove(CK + '_n'); } catch (err) {} }

// ---------- الإعداد ----------
let S_ = null;
function setup_() {
  if (S_) return S_;
  const ss = SpreadsheetApp.getActive();
  const e = sheet_(ss, EXP, EHEAD, s => {
    s.getRange('B:B').setNumberFormat('yyyy-mm-dd');
    s.getRange('C:C').setNumberFormat('#,##0');
    s.getRange('G:G').setNumberFormat('yyyy-mm-dd hh:mm');
  });
  const b = sheet_(ss, BUD, ['التصنيف', 'الميزانية الشهرية'], s => {
    s.getRange(2, 1, CATS.length + 1, 1).setValues(CATS.concat([TOTAL_KEY]).map(c => [c]));
    s.getRange('B:B').setNumberFormat('#,##0');
  });
  const q = sheet_(ss, QK, QHEAD, s => s.getRange('B:B').setNumberFormat('#,##0'));
  const f = sheet_(ss, FIX, FHEAD, s => {
    s.getRange('C:C').setNumberFormat('#,##0');
    s.getRange('F:F').setNumberFormat('@');
  });
  const d = sheet_(ss, DEBT, DHEAD, s => {
    s.getRange('B:B').setNumberFormat('yyyy-mm-dd');
    s.getRange('E:E').setNumberFormat('#,##0');
    s.getRange('H:H').setNumberFormat('yyyy-mm-dd hh:mm');
  });
  if (!ss.getSheetByName(SUM)) {
    const m = ss.insertSheet(SUM);
    m.setRightToLeft(true);
    const src = "'" + EXP + "'!B2:D";
    m.getRange('A1').setFormula('=IFERROR(QUERY(' + src + ',"select year(B), month(B)+1, sum(C) where B is not null group by year(B), month(B)+1 order by year(B) desc, month(B)+1 desc label year(B) \'السنة\', month(B)+1 \'الشهر\', sum(C) \'المجموع\' format year(B) \'0\', sum(C) \'#,##0\'",0),"لا بيانات بعد")');
    m.getRange('E1').setFormula('=IFERROR(QUERY(' + src + ',"select year(B), month(B)+1, sum(C) where B is not null group by year(B), month(B)+1 pivot D order by year(B) desc, month(B)+1 desc label year(B) \'السنة\', month(B)+1 \'الشهر\' format year(B) \'0\', sum(C) \'#,##0\'",0),"")');
    m.getRange('1:1').setFontWeight('bold');
    m.setFrozenRows(1);
  }
  S_ = { e: e, b: b, q: q, f: f, d: d };
  return S_;
}

function sheet_(ss, name, head, init) {
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.setRightToLeft(true);
    if (init) init(s);
  } else if (s.getLastColumn() < head.length) {
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  }
  return s;
}

function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }
function rows_(s, n) { const last = s.getLastRow(); return last > 1 ? s.getRange(2, 1, last - 1, n).getValues() : []; }
function ymd_(v, tz) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || '').slice(0, 10); }
function toDate_(s) { return Utilities.parseDate(s, tz_(), 'yyyy-MM-dd'); }
function newId_(p) { return p + Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function thisMonth_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM'); }

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function findRow_(s, id, col) {
  if (!id) return 0;
  const f = s.getRange(1, col || 1, s.getMaxRows(), 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return f && f.getRow() > 1 ? f.getRow() : 0;
}

// ---------- التحقق ----------
function text_(v, max) {
  let t = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(t)) t = "'" + t; // يمنع تحويل النص إلى معادلة
  return t;
}
function amount_(v) {
  const a = Math.round(Number(v));
  if (!(a > 0) || a > 1e13) throw new Error('المبلغ غير صالح');
  return a;
}
function cat_(c) { if (CATS.indexOf(c) < 0) throw new Error('تصنيف غير معروف'); return c; }
function date_(d) { d = String(d || ''); if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) throw new Error('تاريخ غير صالح'); return d; }

// ---------- القراءة ----------
function readAll_() {
  const s = setup_(), tz = tz_();
  const items = rows_(s.e, 9).filter(r => r[0]).map(r => ({
    id: String(r[0]), date: ymd_(r[1], tz), amount: Number(r[2]) || 0, cat: String(r[3]),
    note: String(r[4] || ''), by: String(r[5] || ''),
    createdAt: r[6] instanceof Date ? r[6].getTime() : 0,
    photo: String(r[7] || ''), cid: String(r[8] || '')
  }));
  const budgets = {}; let total = 0;
  rows_(s.b, 2).forEach(r => {
    const v = Number(r[1]);
    if (!(v > 0)) return;
    if (String(r[0]) === TOTAL_KEY) total = v; else budgets[String(r[0])] = v;
  });
  const quick = rows_(s.q, 3).filter(r => r[0] && Number(r[1]) > 0)
    .map(r => ({ name: String(r[0]), amount: Number(r[1]), cat: CATS.indexOf(String(r[2])) >= 0 ? String(r[2]) : 'متفرقات' }));
  const fixed = rows_(s.f, 6).filter(r => r[0] && Number(r[2]) > 0).map(r => ({
    id: String(r[0]), name: String(r[1]), amount: Number(r[2]),
    cat: CATS.indexOf(String(r[3])) >= 0 ? String(r[3]) : 'متفرقات',
    day: Math.min(28, Math.max(1, Number(r[4]) || 1)), last: String(r[5] || '')
  }));
  const debts = rows_(s.d, 9).filter(r => r[0]).map(r => ({
    id: String(r[0]), date: ymd_(r[1], tz), party: String(r[2]), type: String(r[3]),
    amount: Number(r[4]) || 0, note: String(r[5] || ''), by: String(r[6] || ''),
    createdAt: r[7] instanceof Date ? r[7].getTime() : 0, expId: String(r[8] || '')
  }));
  return { items: items, budgets: budgets, total: total, quick: quick, fixed: fixed, debts: debts };
}

// ---------- المصاريف ----------
function appendExpense_(s, c) {
  const id = newId_('x');
  let fileId = '';
  if (c.photo) fileId = saveReceipt_(c.photo, id);
  s.e.appendRow([id, toDate_(c.date), c.amount, c.cat, c.note, c.by, new Date(), fileId, c.cid || '']);
  return id;
}

function addExpense(o) {
  return withLock_(() => {
    const s = setup_();
    const cid = text_(o.cid, 40);
    const dup = cid ? findRow_(s.e, cid, 9) : 0;
    if (dup) return { id: String(s.e.getRange(dup, 1).getValue()), data: refresh_() };
    const id = appendExpense_(s, {
      date: date_(o.date), amount: amount_(o.amount), cat: cat_(o.cat),
      note: text_(o.note, 200), by: text_(o.by, 40), cid: cid,
      photo: typeof o.photo === 'string' ? o.photo : ''
    });
    return { id: id, data: refresh_() };
  });
}

function updateExpense(o) {
  return withLock_(() => {
    const s = setup_();
    const row = findRow_(s.e, o.id);
    if (!row) throw new Error('المصروف غير موجود، ربما حُذف');
    s.e.getRange(row, 2, 1, 4).setValues([[toDate_(date_(o.date)), amount_(o.amount), cat_(o.cat), text_(o.note, 200)]]);
    return refresh_();
  });
}

function deleteExpense(id) {
  return withLock_(() => {
    const s = setup_();
    deleteExpenseRow_(s, id);
    return refresh_();
  });
}
function deleteExpenseRow_(s, id) {
  const row = findRow_(s.e, id);
  if (!row) return;
  const fid = String(s.e.getRange(row, 8).getValue() || '');
  s.e.deleteRow(row);
  if (fid) { try { DriveApp.getFileById(fid).setTrashed(true); } catch (err) {} }
}

// ---------- صور الفواتير ----------
function folder_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('RECEIPTS_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) {} }
  const f = DriveApp.createFolder('فواتير مصاريف البيت');
  p.setProperty('RECEIPTS_FOLDER', f.getId());
  return f;
}
function saveReceipt_(dataUrl, id) {
  const m = String(dataUrl).match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/);
  if (!m || m[2].length > 4000000) return '';
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], id + '.jpg');
  return folder_().createFile(blob).getId();
}
function getReceipt(fileId) {
  const s = setup_();
  if (!fileId || !findRow_(s.e, fileId, 8)) throw new Error('الصورة غير موجودة');
  const blob = DriveApp.getFileById(fileId).getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

// ---------- الإعدادات ----------
function saveSettings(o) {
  return withLock_(() => {
    const s = setup_();
    const b = (o && o.budgets) || {};
    const vals = CATS.map(c => { const v = Math.round(Number(b[c])); return [c, v > 0 ? v : '']; });
    const t = Math.round(Number(o && o.total));
    vals.push([TOTAL_KEY, t > 0 ? t : '']);
    const last = s.b.getLastRow();
    if (last > 1) s.b.getRange(2, 1, last - 1, 2).clearContent();
    s.b.getRange(2, 1, vals.length, 2).setValues(vals);
    return refresh_();
  });
}

function saveQuick(list) {
  return withLock_(() => {
    const s = setup_();
    const vals = (list || []).slice(0, 30).map(x => [text_(x.name, 40), amount_(x.amount), cat_(x.cat)]).filter(r => r[0]);
    const last = s.q.getLastRow();
    if (last > 1) s.q.getRange(2, 1, last - 1, 3).clearContent();
    if (vals.length) s.q.getRange(2, 1, vals.length, 3).setValues(vals);
    return refresh_();
  });
}

function saveFixed(list) {
  return withLock_(() => {
    const s = setup_();
    const vals = (list || []).slice(0, 40).map(x => [
      /^f[0-9a-f]{10}$/.test(String(x.id)) ? String(x.id) : newId_('f'),
      text_(x.name, 60), amount_(x.amount), cat_(x.cat),
      Math.min(28, Math.max(1, Math.round(Number(x.day)) || 1)),
      /^\d{4}-\d{2}$/.test(String(x.last)) ? String(x.last) : ''
    ]).filter(r => r[1]);
    const last = s.f.getLastRow();
    if (last > 1) s.f.getRange(2, 1, last - 1, 6).clearContent();
    if (vals.length) s.f.getRange(2, 1, vals.length, 6).setValues(vals);
    return refresh_();
  });
}

// add = true: يضيفه مصروفاً اليوم. add = false: تخطّي هذا الشهر
function fixedAction(id, add) {
  return withLock_(() => {
    const s = setup_();
    const row = findRow_(s.f, id);
    if (!row) throw new Error('المصروف الثابت غير موجود');
    const r = s.f.getRange(row, 1, 1, 6).getValues()[0];
    const m = thisMonth_();
    if (String(r[5]) === m) return refresh_();
    if (add) {
      appendExpense_(s, {
        date: Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'), amount: amount_(r[2]),
        cat: CATS.indexOf(String(r[3])) >= 0 ? String(r[3]) : 'متفرقات',
        note: text_(r[1], 200), by: 'تلقائي (ثابت)'
      });
    }
    s.f.getRange(row, 6).setValue(m);
    return refresh_();
  });
}

// ---------- الديون ----------
// النوع «دين»: شراء أو استلاف بالدَّين، لا يُحسب مصروفاً.
// النوع «سداد»: يُنقص الدين، ويُسجَّل مصروفاً إن طُلب ذلك.
function addDebt(o) {
  return withLock_(() => {
    const s = setup_();
    const party = text_(o.party, 60);
    if (!party) throw new Error('اكتب اسم الجهة');
    const type = DEBT_TYPES.indexOf(o.type) >= 0 ? o.type : null;
    if (!type) throw new Error('نوع الحركة غير صالح');
    const amount = amount_(o.amount), date = date_(o.date), note = text_(o.note, 200), by = text_(o.by, 40);
    let expId = '';
    if (type === 'سداد' && o.asExpense) {
      expId = appendExpense_(s, { date: date, amount: amount, cat: cat_(o.cat), note: text_('سداد دين: ' + party + (note ? ' - ' + note : ''), 200), by: by });
    }
    s.d.appendRow([newId_('d'), toDate_(date), party, type, amount, note, by, new Date(), expId]);
    return refresh_();
  });
}

function deleteDebt(id) {
  return withLock_(() => {
    const s = setup_();
    const row = findRow_(s.d, id);
    if (!row) return refresh_();
    const expId = String(s.d.getRange(row, 9).getValue() || '');
    s.d.deleteRow(row);
    if (expId) deleteExpenseRow_(s, expId);
    return refresh_();
  });
}
