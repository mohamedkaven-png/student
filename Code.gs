/**
 * خادم مزامنة بيانات الطلاب مع Google Sheets
 * الصق هذا الكود كاملاً في Apps Script (الإضافات > Apps Script) داخل ملف Google Sheet.
 */
const ADMIN_KEY = 'admin2027';          // يجب أن تطابق كلمة مرور المطور في التطبيق
const PHOTOS_FOLDER = 'student-photos'; // مجلد الصور في Google Drive

function setup() {                      // شغّلها مرة واحدة لمنح الصلاحيات
  DriveApp.getRootFolder();
  SpreadsheetApp.getActiveSpreadsheet();
}

function doGet() { return out_({ ok: true, msg: 'الخادم يعمل' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return out_(route_(JSON.parse(e.postData.contents))); }
  catch (err) { return out_({ ok: false, err: String(err) }); }
  finally { lock.releaseLock(); }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- أدوات ----------
function digits_(s) {
  return String(s || '').replace(/[٠-٩]/g, c => c.charCodeAt(0) - 1632)
    .replace(/[۰-۹]/g, c => c.charCodeAt(0) - 1776).replace(/\D/g, '');
}
function nidOf_(S, st) {
  for (const f of S.fields) {
    if (f.id == 'nid' || /قوم|national/i.test(f.label)) {
      const v = digits_(st.data[f.id]);
      if (v) return v;
    }
  }
  return '';
}
function auth_(S, st, pw) {
  if (!st) return false;
  pw = String(pw || '');
  const need = st.pw || S.gpw;                 // كلمة مرور خاصة ثم الموحدة ثم الرقم القومي
  if (need) return pw === need;
  const n = nidOf_(S, st);
  return !!n && digits_(pw) === n;
}
function pub_(S, st) {                          // ما يراه المستخدم: بدون الحقول المخفية
  const d = {};
  S.fields.forEach(f => { if (!f.hid && st.data[f.id] !== undefined) d[f.id] = st.data[f.id]; });
  return { id: st.id, name: st.name, data: d, ph: st.ph ? 1 : 0 };
}

// ---------- التخزين ----------
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function load_() {
  const v = sheet_('_db').getRange(1, 1, 200, 1).getValues()
    .map(r => String(r[0] || '').replace(/^~/, '')).join('');
  return v ? JSON.parse(v) : null;
}
function store_(S) {
  const sh = sheet_('_db'), t = JSON.stringify(S), n = Math.max(1, Math.ceil(t.length / 40000)), a = [];
  for (let i = 0; i < n; i++) a.push(['~' + t.substr(i * 40000, 40000)]);
  sh.getRange(1, 1, 200, 1).clearContent();
  sh.getRange(1, 1, n, 1).setValues(a);
  if (!sh.isSheetHidden()) sh.hideSheet();
  view_(S);
}
function view_(S) {                             // الجدول المقروء الذي يراه المسؤول في الشيت
  const sh = sheet_('الطلاب');
  const head = ['م', 'الاسم'].concat(S.fields.map(f => f.label));
  const rows = S.students.map((s, i) =>
    [i + 1, s.name].concat(S.fields.map(f => s.data[f.id] === undefined ? '' : String(s.data[f.id]))));
  sh.clear();
  const rg = sh.getRange(1, 1, rows.length + 1, head.length);
  rg.setNumberFormat('@');
  rg.setValues([head].concat(rows));
  sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#4f46e5').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.setRightToLeft(true);
}

// ---------- الصور ----------
function folder_() {
  const it = DriveApp.getFoldersByName(PHOTOS_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTOS_FOLDER);
}
function trash_(st) {
  if (st.ph) { try { DriveApp.getFileById(st.ph).setTrashed(true); } catch (e) {} }
}
function putPhoto_(st, dataUrl) {
  const i = dataUrl.indexOf(',');
  if (dataUrl.indexOf('data:') !== 0 || i < 0) return;
  const mime = dataUrl.slice(5, dataUrl.indexOf(';'));
  const blob = Utilities.newBlob(Utilities.base64Decode(dataUrl.slice(i + 1)), mime, st.id + '-' + st.name);
  trash_(st);
  st.ph = folder_().createFile(blob).getId();
  st.pt = mime;
}

// ---------- الأوامر ----------
function route_(r) {
  let S = load_();
  const init = !!S;
  S = S || { fields: [], students: [], gpw: '' };
  const admin = () => { if (r.key !== ADMIN_KEY) throw new Error('forbidden'); };
  const find = id => S.students.find(x => x.id == id);

  switch (r.a) {
    case 'names':                               // أسماء فقط لقائمة الدخول
      return { ok: true, names: S.students.map(s => ({ id: s.id, name: s.name })) };

    case 'login': {
      const st = find(r.id);
      if (!auth_(S, st, r.pw)) return { ok: false };
      return { ok: true, fields: S.fields.filter(f => !f.hid), all: S.students.map(x => pub_(S, x)) };
    }

    case 'saveMine': {                          // الطالب يعدّل بياناته هو فقط
      const st = find(r.id);
      if (!auth_(S, st, r.pw)) return { ok: false };
      S.fields.forEach(f => {
        if (!f.hid && r.data && r.data[f.id] !== undefined) st.data[f.id] = String(r.data[f.id]).slice(0, 300);
      });
      if (r.photo) putPhoto_(st, r.photo);
      store_(S);
      return { ok: true };
    }

    case 'adminGet':
      admin();
      return { ok: true, empty: !init, S: S };

    case 'adminPut': {
      admin();
      if (r.fields) {
        S.fields = r.fields;
        S.students.forEach(s => {
          const d = {};
          S.fields.forEach(f => { if (s.data[f.id] !== undefined) d[f.id] = s.data[f.id]; });
          s.data = d;
        });
      }
      if (typeof r.gpw === 'string') S.gpw = r.gpw;
      (r.del || []).forEach(id => {
        const i = S.students.findIndex(s => s.id == id);
        if (i >= 0) { trash_(S.students[i]); S.students.splice(i, 1); }
      });
      (r.upsert || []).forEach(u => {
        let s = find(u.id);
        if (!s) { s = { id: u.id, name: u.name, data: {} }; S.students.push(s); }
        s.name = u.name;
        s.data = u.data || {};
        if (u.pw) s.pw = u.pw; else delete s.pw;
        if (u.photo) putPhoto_(s, u.photo);
      });
      store_(S);
      return { ok: true };
    }

    case 'adminPhoto': {
      admin();
      const st = find(r.id);
      if (!st || !st.ph) return { ok: false };
      const b = DriveApp.getFileById(st.ph).getBlob();
      return { ok: true, photo: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) };
    }
  }
  return { ok: false, err: 'unknown action' };
}
