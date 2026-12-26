/**
 * স্কুল ম্যানেজমেন্ট — Google Apps Script ব্যাকএন্ড
 * ফাইল: Code.gs  (শুধু এই একটি ফাইল লাগবে; ফ্রন্টএন্ড GitHub Pages-এর index.html)
 *
 * ডাটাবেস = আলাদা আলাদা Google Sheets (Drive-এ স্বয়ংক্রিয় তৈরি হয়):
 *   Site(Config,Meta) · Results · Students · Teachers · Attendance · Fees · Accounts · Applications
 * পাসওয়ার্ড: Project Settings → Script properties → ADMIN_PASSWORD, TEACHER_PASSWORD
 *            (না দিলে ডিফল্ট admin123 / teacher123 — লগইনের পর অবশ্যই বদলান)
 */

/* ============================================================
 * ১) এখানে আপনার Google Drive ফোল্ডারের লিংক বসান (ডাটা এই ফোল্ডারে জমা হবে)।
 *    Drive-এ একটি নতুন ফোল্ডার বানিয়ে তার লিংক কপি করে নিচের '' এর ভিতরে দিন।
 *    উদাহরণ: 'https://drive.google.com/drive/folders/1AbCdEfG...'
 * ============================================================ */
const DRIVE_FOLDER_LINK = 'https://drive.google.com/drive/folders/ 1hdi4EhUItAetNWHKs1etAa5wmaVJoPw4';

function folder_() {
  const m = String(DRIVE_FOLDER_LINK || 'https://drive.google.com/drive/folders/ 1hdi4EhUItAetNWHKs1etAa5wmaVJoPw4').match(/[-\w]{25,}/);
  if (!m) return null;
  try { return DriveApp.getFolderById(m[0]); }
  catch (e) { throw new Error('Drive ফোল্ডারের লিংক ঠিক নয় বা অনুমতি নেই — Code.gs-এর DRIVE_FOLDER_LINK দেখুন'); }
}

const BOOKS = ['Site', 'Results', 'Students', 'Teachers', 'Attendance', 'Fees', 'Accounts', 'Applications'];
// ক্লায়েন্টের key → [Sheet ফাইল, ট্যাব]
const KEYMAP = {
  rdb: ['Results', 'Results'], m_stu: ['Students', 'Students'], m_tea: ['Teachers', 'Teachers'],
  m_att: ['Attendance', 'Attendance'], m_fee: ['Fees', 'Fees'], m_acc: ['Accounts', 'Accounts'],
  apps: ['Applications', 'Applications']
};
const META = ['m_fs', 'm_seq', 'm_rseq'];
const SESSION_SEC = 600; // ১০ মিনিট নিষ্ক্রিয় হলে সেশন শেষ

/* ---------- ওয়েব অ্যাপ (JSON API) ---------- */
// GitHub Pages-এর index.html এই API-কে fetch দিয়ে ডাকে।
const API = {
  publicInit: publicInit_, login: login, searchResult: searchResult,
  submitApplication: submitApplication, getAdmin: getAdmin,
  getApplications: getApplications, saveKey: saveKey, uploadMarks: uploadMarks,
  deleteExam: deleteExam, setManagementCredentials: setManagementCredentials,
  changePw: changePw
};
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const f = Object.prototype.hasOwnProperty.call(API, req.fn) ? API[req.fn] : null;
    if (!f) throw new Error('Unknown function');
    const r = f.apply(null, Array.isArray(req.args) ? req.args : []);
    if (req.fn === 'saveKey' || req.fn === 'uploadMarks' || req.fn === 'deleteExam') { try { cdel_('PUB'); } catch (e) {} }
    return out_({ result: r === undefined ? null : r });
  } catch (err) {
    return out_({ error: String((err && err.message) || err) });
  }
}
function doGet(e) { return out_({ ok: true, service: 'madrasah-api' }); }

/** প্রথমবার একবার চালান: সব Sheet তৈরি হবে, লিংক Logs-এ দেখাবে */
function setup() {
  BOOKS.forEach(function (n) { Logger.log(n + ': ' + book_(n).getUrl()); });
}

/* ---------- সাধারণ সহায়ক ---------- */
const BK_ = {};
function book_(name) {
  if (BK_[name]) return BK_[name];
  return (BK_[name] = openBook_(name));
}
function openBook_(name) {
  const p = PropertiesService.getScriptProperties(), k = 'BOOK_' + name;
  const id = p.getProperty(k);
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const title = 'School DB - ' + name, fd = folder_();
  if (fd) {
    const it = fd.getFilesByName(title);              // ফোল্ডারে আগে থেকে থাকলে সেটিই ব্যবহার হবে
    while (it.hasNext()) {
      const f = it.next();
      if (f.getMimeType() === 'application/vnd.google-apps.spreadsheet') {
        p.setProperty(k, f.getId());
        return SpreadsheetApp.openById(f.getId());
      }
    }
  }
  const b = SpreadsheetApp.create(title);
  if (fd) DriveApp.getFileById(b.getId()).moveTo(fd);
  p.setProperty(k, b.getId());
  return b;
}
function sheet_(b, name) {
  let s = b.getSheetByName(name);
  if (!s) {
    const all = b.getSheets();
    if (all.length === 1 && all[0].getLastRow() === 0) { s = all[0]; s.setName(name); }
    else s = b.insertSheet(name);
  }
  return s;
}
function lock_(fn) {
  const l = LockService.getScriptLock(); l.waitLock(20000);
  try { return fn(); } finally { l.releaseLock(); }
}
function bn_(v) { return String(v == null ? '' : v).replace(/[০-৯]/g, function (d) { return '০১২৩৪৫৬৭৮৯'.indexOf(d); }); }
function nz_(v) { return bn_(v).replace(/\s+/g, ' ').trim().toLowerCase(); }
function rollEq_(a, b) { a = nz_(a); b = nz_(b); return a === b || (/^\d+$/.test(a) && /^\d+$/.test(b) && +a === +b); }
function numRes_(o) {
  o.total = +o.total || 0; o.full = +o.full || 0; o.gpa = +o.gpa || 0; o.fail = +o.fail || 0; o.rank = +o.rank || 0;
  if (typeof o.ss === 'string') { try { o.ss = JSON.parse(o.ss); } catch (e) { o.ss = []; } }
  return o;
}

/* ---------- টেবিল (Sheet-এ কলাম আকারে) ---------- */
function saveTable_(bookName, tab, arr) {
  const sh = sheet_(book_(bookName), tab);
  sh.clear();
  if (!arr.length) return;
  const keys = [];
  arr.forEach(function (o) { Object.keys(o).forEach(function (k) { if (keys.indexOf(k) < 0) keys.push(k); }); });
  const rows = [keys].concat(arr.map(function (o) {
    return keys.map(function (k) { const v = o[k]; return v == null ? '' : (typeof v === 'object' ? JSON.stringify(v) : String(v)); });
  }));
  const r = sh.getRange(1, 1, rows.length, keys.length);
  r.setNumberFormat('@');
  r.setValues(rows);
}
function loadTable_(bookName, tab) {
  const sh = sheet_(book_(bookName), tab), v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  const h = v[0];
  return v.slice(1).map(function (r) {
    const o = {};
    h.forEach(function (k, i) {
      let x = r[i];
      if (typeof x === 'string' && (x[0] === '[' || x[0] === '{')) { try { x = JSON.parse(x); } catch (e) {} }
      o[k] = x;
    });
    return o;
  });
}

/* ---------- কনফিগ (বড় JSON ৪০ হাজার অক্ষরের টুকরোয়) ---------- */
function saveConfig_(json) {
  const sh = sheet_(book_('Site'), 'Config'), parts = [];
  for (let i = 0; i < json.length; i += 40000) parts.push(['~' + json.substr(i, 40000)]);
  sh.clear();
  const r = sh.getRange(1, 1, parts.length, 1); r.setNumberFormat('@'); r.setValues(parts);
}
function loadConfig_() {
  const sh = sheet_(book_('Site'), 'Config'), n = sh.getLastRow();
  if (!n) return null;
  return sh.getRange(1, 1, n, 1).getValues().map(function (r) { return String(r[0]).substr(1); }).join('');
}
function getMeta_() {
  const t = loadTable_('Site', 'Meta'), o = {};
  t.forEach(function (r) { o[r.key] = r.value; });
  return o;
}
function setMeta_(k, v) {
  const m = getMeta_(); m[k] = v;
  saveTable_('Site', 'Meta', Object.keys(m).map(function (x) { return { key: x, value: m[x] }; }));
}

/* ---------- লগইন / সেশন ---------- */
function login(pw, role) {
  role = role === 'teacher' ? 'teacher' : 'admin';
  const pr = PropertiesService.getScriptProperties();
  const real = role === 'teacher' ? (pr.getProperty('TEACHER_PASSWORD') || 'teacher123') : (pr.getProperty('ADMIN_PASSWORD') || 'admin123');
  const realUser = pr.getProperty(role === 'teacher' ? 'TEACHER_USER' : 'ADMIN_USER') || (role === 'teacher' ? 'teacher' : 'admin');
  if (role === 'admin' && arguments.length >= 3 && String(arguments[2] || '') !== realUser) return { ok: false };
  if (String(pw) !== real) return { ok: false };
  const tok = Utilities.getUuid();
  CacheService.getScriptCache().put('T_' + tok, role, SESSION_SEC);
  return { ok: true, tok: tok, role: role };
}
function auth_(tok, roles) {
  const c = CacheService.getScriptCache(), r = c.get('T_' + tok);
  if (!r || roles.indexOf(r) < 0) throw new Error('অনুমতি নেই বা সেশন শেষ — আবার লগইন করুন');
  c.put('T_' + tok, r, SESSION_SEC);
  return r;
}
function setManagementCredentials(tok, userId, password, teacherPassword) {
  auth_(tok, ['admin']);
  userId = String(userId || '').trim();
  password = String(password || '');
  if (!userId) throw new Error('ইউজার আইডি দিন');
  if (password && password.length < 6) throw new Error('পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে');
  if (teacherPassword && String(teacherPassword).length < 6) throw new Error('শিক্ষক পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে');
  const pr = PropertiesService.getScriptProperties();
  pr.setProperty('ADMIN_USER', userId);
  if (password) pr.setProperty('ADMIN_PASSWORD', password);
  if (teacherPassword) pr.setProperty('TEACHER_PASSWORD', String(teacherPassword));
  return true;
}

function changePw(tok, role, newPw) {
  auth_(tok, ['admin']);
  if (!newPw || String(newPw).length < 6) throw new Error('পাসওয়ার্ড কমপক্ষে ৬ অক্ষরের হতে হবে');
  PropertiesService.getScriptProperties().setProperty(role === 'teacher' ? 'TEACHER_PASSWORD' : 'ADMIN_PASSWORD', String(newPw));
  return true;
}

/* ---------- সবার জন্য (পাবলিক) ---------- */
/* ---------- সার্ভার ক্যাশ (বড় তথ্য টুকরো করে) ---------- */
function cget_(k) {
  const c = CacheService.getScriptCache(), n = +c.get(k + '_n');
  if (!n) return null;
  const keys = []; for (let i = 0; i < n; i++) keys.push(k + '_' + i);
  const m = c.getAll(keys); let s = '';
  for (let i = 0; i < n; i++) { const p = m[k + '_' + i]; if (p == null) return null; s += p; }
  return s;
}
function cput_(k, s) {
  const CH = 30000, n = Math.ceil(s.length / CH);
  if (n < 1 || n > 20) return;
  const o = {}; for (let i = 0; i < n; i++) o[k + '_' + i] = s.substr(i * CH, CH);
  o[k + '_n'] = String(n);
  CacheService.getScriptCache().putAll(o, 21600);
}
function cdel_(k) {
  const c = CacheService.getScriptCache(), n = +c.get(k + '_n') || 0, keys = [k + '_n'];
  for (let i = 0; i < n; i++) keys.push(k + '_' + i);
  c.removeAll(keys);
}
function publicInit_() {
  const hit = cget_('PUB');
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  const r = publicInit0_();
  try { cput_('PUB', JSON.stringify(r)); } catch (e) {}
  return r;
}
function publicInit0_() {
  let cfg = null;
  try {
    const raw = loadConfig_();
    if (raw) { const c = JSON.parse(raw); delete c.pw; delete c.tpw; cfg = JSON.stringify(c); }
  } catch (e) {}
  const seen = {}, classes = [];
  try {
    loadTable_('Results', 'Results').forEach(function (r) { if (r.cls && !seen[r.cls]) { seen[r.cls] = 1; classes.push(String(r.cls)); } });
  } catch (e) {}
  classes.sort();
  return { cfg: cfg, classes: classes };
}

/** ফলাফল খোঁজা — রোল + (শ্রেণি বা নাম) */
function searchResult(cls, name, roll) {
  const c = nz_(cls), n = nz_(name);
  if (!String(roll || '').trim() || (!c && !n)) return [];
  const res = loadTable_('Results', 'Results').filter(function (x) {
    const xn = nz_(x.name);
    return rollEq_(x.roll, roll) && (!c || nz_(x.cls) === c) &&
      (!n || xn === n || (n.length >= 3 && (xn.indexOf(n) >= 0 || n.indexOf(xn) >= 0)));
  }).slice(0, 10);
  if (!res.length) return [];
  const stu = loadTable_('Students', 'Students');
  return res.map(function (o) {
    numRes_(o);
    const s = stu.filter(function (x) { return nz_(x.cls) === nz_(o.cls) && rollEq_(x.roll, o.roll); })[0];
    o.sid = s ? s.id : ''; o.father = s ? s.father : '';
    return o;
  });
}

/** অনলাইন ভর্তি আবেদন জমা (পাবলিক) */
function submitApplication(rec) {
  // সার্ভার-সাইডেও ডেডলাইন যাচাই, যাতে শুধু UI পাশ কাটিয়ে আবেদন জমা না যায়।
  try {
    const raw = loadConfig_(), cfg = raw ? JSON.parse(raw) : {};
    const deadline = cfg.adm && cfg.adm.deadline;
    if (deadline && Date.now() > new Date(deadline).getTime()) throw new Error('ভর্তি আবেদনের সময়সীমা শেষ হয়েছে।');
  } catch (e) { if (e && e.message === 'ভর্তি আবেদনের সময়সীমা শেষ হয়েছে।') throw e; }
  const clean = {};
  ['date', 'code', 'name', 'cls', 'mobile'].forEach(function (k) { clean[k] = String((rec && rec[k]) || '').substr(0, 200); });
  // ফরমের সম্পূর্ণ তথ্য আলাদা JSON ফিল্ডে রাখুন; পুরোনো আবেদনও অক্ষত থাকবে।
  clean.details = rec && rec.details && typeof rec.details === 'object' ? rec.details : {};
  const photo = String((rec && rec.photo) || '');
  // Google Sheets-এর প্রতি সেলের ৫০,০০০ অক্ষরের সীমা এড়াতে বড় ছবি বাদ দিন।
  clean.photo = photo.length <= 45000 ? photo : ''; 
  clean.status = 'অপেক্ষমান';
  if (!clean.name || !clean.code) throw new Error('তথ্য অসম্পূর্ণ');
  return lock_(function () {
    const a = loadTable_('Applications', 'Applications');
    if (!a.some(function (x) { return String(x.code) === clean.code; })) a.push(clean);
    saveTable_('Applications', 'Applications', a);
    return true;
  });
}

/* ---------- অ্যাডমিন / শিক্ষক ---------- */
function getAdmin(tok) {
  auth_(tok, ['admin']);
  const o = {};
  Object.keys(KEYMAP).forEach(function (k) {
    let t = loadTable_(KEYMAP[k][0], KEYMAP[k][1]);
    if (k === 'rdb') t = t.map(numRes_);
    o[k] = JSON.stringify(t);
  });
  const m = getMeta_();
  META.forEach(function (k) { if (m[k] != null) o[k] = String(m[k]); });
  o.adminUser = PropertiesService.getScriptProperties().getProperty('ADMIN_USER') || 'admin';
  return o;
}

/** ম্যানেজমেন্টে সর্বশেষ ভর্তি আবেদন রিফ্রেশ */
function getApplications(tok) {
  auth_(tok, ['admin']);
  return loadTable_('Applications', 'Applications');
}

function saveKey(tok, key, val) {
  auth_(tok, ['admin']);
  return lock_(function () {
    if (key === 'cfg2') {
      const c = JSON.parse(val); delete c.pw; delete c.tpw;
      saveConfig_(JSON.stringify(c));
    } else if (KEYMAP[key] && key !== 'rdb') {
      let arr = JSON.parse(val);
      if (key === 'apps') { // নতুন আবেদন হারানো ঠেকাতে মার্জ
        const ex = loadTable_('Applications', 'Applications'), map = {};
        ex.forEach(function (x) { map[x.code] = x; });
        arr.forEach(function (x) { map[x.code] = x; });
        arr = Object.keys(map).map(function (k) { return map[k]; });
      }
      saveTable_(KEYMAP[key][0], KEYMAP[key][1], arr);
    } else if (META.indexOf(key) >= 0) {
      setMeta_(key, val);
    } else throw new Error('অজানা key');
    return true;
  });
}

/* ---------- ফলাফল: নম্বর থেকে মোট/GPA/গ্রেড/মেধাক্রম সার্ভারই বের করে ---------- */
function num_(v) { const n = parseFloat(bn_(v)); return isNaN(n) ? 0 : n; }
function gp_(p) { return p >= 80 ? 5 : p >= 70 ? 4 : p >= 60 ? 3.5 : p >= 50 ? 3 : p >= 40 ? 2 : p >= 33 ? 1 : 0; }
function lt_(g) { return g >= 5 ? 'A+' : g >= 4 ? 'A' : g >= 3.5 ? 'A-' : g >= 3 ? 'B' : g >= 2 ? 'C' : g >= 1 ? 'D' : 'F'; }
function compute_(exam, full, subjects, st) {
  let total = 0, gp = 0, fail = 0;
  const ss = subjects.map(function (s, i) {
    const got = num_((st.marks || [])[i]), q = gp_(full > 0 ? got / full * 100 : 0);
    total += got; gp += q; if (!q) fail = 1;
    return { s: s, full: full, got: got, g: lt_(q) };
  });
  const gpa = fail ? 0 : (subjects.length ? gp / subjects.length : 0);
  return { exam: exam, name: String(st.name).trim(), cls: String(st.cls).trim(), roll: bn_(st.roll).trim(),
    ss: ss, total: total, full: full * subjects.length, gpa: Math.round(gpa * 100) / 100, fail: fail,
    grade: fail ? 'F' : lt_(gpa), rank: 0 };
}
function rank_(all) { // পরীক্ষা+শ্রেণি অনুযায়ী মেধাক্রম
  const groups = {};
  all.forEach(function (o) { const k = String(o.exam) + '|' + nz_(o.cls); (groups[k] = groups[k] || []).push(o); });
  Object.keys(groups).forEach(function (k) {
    groups[k].sort(function (a, b) { return b.gpa - a.gpa || b.total - a.total; })
      .forEach(function (o, i) { o.rank = i + 1; });
  });
}

/**
 * Excel থেকে পাওয়া কাঁচা নম্বর → সার্ভারে জমা।
 * p = { exam, full, subjects:[বিষয়...], students:[{name,cls,roll,marks:[...]}] }
 * সার্ভার: মোট নম্বর, GPA, গ্রেড, মেধাক্রম বের করে Results Sheet-এ রাখে
 *          এবং নতুন শিক্ষার্থীকে Students Sheet-এ আইডিসহ যুক্ত করে।
 */
function uploadMarks(tok, p) {
  const role = auth_(tok, ['admin', 'teacher']);
  const exam = String((p && p.exam) || '').trim(), full = num_(p && p.full) || 100;
  const subs = ((p && p.subjects) || []).map(String), sts = (p && p.students) || [];
  if (!exam || !subs.length || !sts.length) throw new Error('পরীক্ষার নাম, বিষয় ও শিক্ষার্থীর তথ্য দরকার');
  if (sts.length > 3000) throw new Error('একবারে ৩০০০ জনের বেশি আপলোড করা যাবে না');
  return lock_(function () {
    const rows = sts.filter(function (s) { return String(s.name || '').trim() && String(s.cls || '').trim(); })
      .map(function (s) { return compute_(exam, full, subs, s); });
    if (!rows.length) throw new Error('বৈধ শিক্ষার্থী পাওয়া যায়নি');
    const keep = loadTable_('Results', 'Results').map(numRes_).filter(function (x) {
      return !rows.some(function (n) { return String(n.exam) === String(x.exam) && nz_(n.cls) === nz_(x.cls); });
    });
    const all = keep.concat(rows);
    rank_(all);
    saveTable_('Results', 'Results', all);
    // শিক্ষার্থী তথ্যে জমা
    const stu = loadTable_('Students', 'Students');
    let seq = +getMeta_().m_seq || 0, added = 0;
    rows.forEach(function (r) {
      const ex = stu.filter(function (x) { return nz_(x.cls) === nz_(r.cls) && rollEq_(x.roll, r.roll); })[0];
      if (!ex) {
        seq++; added++;
        stu.push({ id: new Date().getFullYear() + '-' + ('000' + seq).slice(-4), name: r.name, cls: r.cls, roll: r.roll, father: '', mobile: '', st: 'সক্রিয়' });
      }
    });
    if (added) { saveTable_('Students', 'Students', stu); setMeta_('m_seq', String(seq)); }
    const out = { count: rows.length, added: added };
    if (role === 'admin') { out.list = all; out.students = stu; out.seq = String(seq); }
    return out;
  });
}
function deleteExam(tok, exam) {
  auth_(tok, ['admin']);
  return lock_(function () {
    const all = loadTable_('Results', 'Results').filter(function (x) { return String(x.exam) !== String(exam); });
    saveTable_('Results', 'Results', all);
    return all.map(numRes_);
  });
}
