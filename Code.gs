/**
 * স্কুল ম্যানেজমেন্ট — Google Apps Script ব্যাকএন্ড
 * ফাইল: Code.gs  (শুধু এই একটি ফাইল লাগবে; ফ্রন্টএন্ড GitHub Pages-এর index.html)
 *
 * ডাটাবেস = আলাদা আলাদা Google Sheets (Drive-এ স্বয়ংক্রিয় তৈরি হয়):
 *   Site(Config,Meta) · Payments · Devices · Punches · Results · Students · Teachers · Attendance · Fees · Accounts · Applications
 * পাসওয়ার্ড: Project Settings → Script properties → ADMIN_PASSWORD, TEACHER_PASSWORD
 *            (না দিলে ডিফল্ট admin123 / teacher123 — লগইনের পর অবশ্যই বদলান)
 */

/* ============================================================
 * ১) এখানে আপনার Google Drive ফোল্ডারের লিংক বসান (ডাটা এই ফোল্ডারে জমা হবে)।
 *    Drive-এ একটি নতুন ফোল্ডার বানিয়ে তার লিংক কপি করে নিচের '' এর ভিতরে দিন।
 *    উদাহরণ: 'https://drive.google.com/drive/folders/1AbCdEfG...'
 * ============================================================ */
const DRIVE_FOLDER_LINK = 'https://drive.google.com/drive/folders/1hdi4EhUItAetNWHKs1etAa5wmaVJoPw4';

function folder_() {
  const m = String(DRIVE_FOLDER_LINK || 'https://drive.google.com/drive/folders/1hdi4EhUItAetNWHKs1etAa5wmaVJoPw4').match(/[-\w]{25,}/);
  if (!m) return null;
  try { return DriveApp.getFolderById(m[0]); }
  catch (e) { throw new Error('Drive ফোল্ডারের লিংক ঠিক নয় বা অনুমতি নেই — Code.gs-এর DRIVE_FOLDER_LINK দেখুন'); }
}

const BOOKS = ['Site', 'Results', 'Students', 'Teachers', 'Attendance', 'Fees', 'Accounts', 'Applications', 'Payments', 'Devices', 'Punches'];
// ক্লায়েন্টের key → [Sheet ফাইল, ট্যাব]
const KEYMAP = {
  rdb: ['Results', 'Results'], m_stu: ['Students', 'Students'], m_tea: ['Teachers', 'Teachers'],
  m_att: ['Attendance', 'Attendance'], m_fee: ['Fees', 'Fees'], m_acc: ['Accounts', 'Accounts'],
  apps: ['Applications', 'Applications'], m_dev: ['Devices', 'Devices']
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
  changePw: changePw,
  loginDev: loginDev, findStudentForPay: findStudentForPay, submitPayment: submitPayment,
  checkPayment: checkPayment, getPayments: getPayments, setPaymentStatus: setPaymentStatus,
  devicePunch: devicePunch, devicePunchBatch: devicePunchBatch, getPunches: getPunches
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

/* saveKey — নিচে 'নতুন অংশ'-এ আছে (ডেভেলপার/অ্যাডমিন/শিক্ষক অনুমতিসহ) */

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

/* ================= নতুন অংশ: অনলাইন ফি · পাঞ্চ মেশিন · ডেভেলপার · শিক্ষক-অনুমতি ================= */
/* Script properties: DEV_PASSWORD (ডেভেলপার লগইনের জন্য অবশ্যই), DEV_USER (ঐচ্ছিক) */
const CONTENT_CFG_KEYS = ['notices', 'results', 'rs', 'gallery', 'dls'];            // অ্যাডমিন প্যানেলের কনটেন্ট (শিক্ষকও পারে)
const ADMIN_CFG_KEYS = ['pay', 'mcode', 'mcodeBy'].concat(CONTENT_CFG_KEYS);    // অ্যাডমিন যে কনফিগ অংশ বদলাতে পারে

/* ---------- saveKey (আগেরটির বদলে) ---------- */
function saveKey(tok, key, val) {
  const role = auth_(tok, ['admin', 'teacher', 'developer']);
  return lock_(function () {
    if (key === 'cfg2') {
      const inc = JSON.parse(val); delete inc.pw; delete inc.tpw;
      if (role === 'developer') { saveConfig_(JSON.stringify(inc)); return true; }
      let cur = {};
      try { cur = JSON.parse(loadConfig_() || '{}'); } catch (e) { cur = {}; }
      const allowed = role === 'teacher' ? CONTENT_CFG_KEYS : ADMIN_CFG_KEYS;   // শিক্ষক শুধু কনটেন্ট অংশ
      allowed.forEach(function (k) { if (inc[k] !== undefined) cur[k] = inc[k]; });
      saveConfig_(JSON.stringify(cur));
      return true;
    }
    if (role !== 'admin') throw new Error('অনুমতি নেই');
    if (KEYMAP[key] && key !== 'rdb') {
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

/* ---------- ডেভেলপার লগইন (গোপন পেজ #dev) ---------- */
function loginDev(user, pw) {
  const pr = PropertiesService.getScriptProperties(), real = pr.getProperty('DEV_PASSWORD');
  if (!real) throw new Error('ডেভেলপার লগইন চালু নেই — Script properties-এ DEV_PASSWORD দিন');
  const c = CacheService.getScriptCache(), fails = +c.get('DEVFAIL') || 0;
  if (fails >= 5) throw new Error('অনেকবার ভুল হয়েছে — ১০ মিনিট পর চেষ্টা করুন');
  if (String(user || '') !== (pr.getProperty('DEV_USER') || 'developer') || String(pw || '') !== real) {
    c.put('DEVFAIL', String(fails + 1), 600);
    return { ok: false };
  }
  c.put('DEVFAIL', '0', 1);
  const tok = Utilities.getUuid();
  c.put('T_' + tok, 'developer', SESSION_SEC);
  return { ok: true, tok: tok, role: 'developer' };
}

/* ---------- শিক্ষার্থীর অনলাইন ফি ---------- */
function now_() { return Utilities.formatDate(new Date(), 'Asia/Dhaka', 'yyyy-MM-dd HH:mm:ss'); }
function rate_(name, max) { // পাবলিক ফাংশনে সরল রেট-লিমিট (প্রতি মিনিটে)
  const c = CacheService.getScriptCache(), k = 'RL_' + name + '_' + Math.floor(Date.now() / 60000), n = (+c.get(k) || 0) + 1;
  if (n > max) throw new Error('অনেক বেশি অনুরোধ — এক মিনিট পর চেষ্টা করুন');
  c.put(k, String(n), 90);
}
function findStu_(cls, roll, name) {
  const c = nz_(cls), n = nz_(name);
  if (!c || !n || !String(roll || '').trim()) return null;
  return loadTable_('Students', 'Students').filter(function (x) {
    return nz_(x.cls) === c && rollEq_(x.roll, roll) && (x.st || '') !== 'নিষ্ক্রিয়' &&
      (nz_(x.name) === n || (x.nameBn && nz_(x.nameBn) === n));
  })[0] || null;
}
function findStudentForPay(cls, roll, name) {
  rate_('find', 40);
  const s = findStu_(cls, roll, name);
  if (!s) throw new Error('এই শ্রেণি, রোল ও নামে শিক্ষার্থী পাওয়া যায়নি। নাম হুবহু লিখুন।');
  return { id: String(s.id), name: String(s.name), cls: String(s.cls), roll: String(s.roll) };
}
function headText_(items) {
  const g = {}, order = [];
  (Array.isArray(items) ? items : []).forEach(function (x) { if (!g[x.head]) { g[x.head] = []; order.push(x.head); } if (x.month) g[x.head].push(x.month); });
  return order.map(function (h) { return h + (g[h].length ? ' (' + g[h].join(', ') + ')' : ''); }).join('; ');
}
function submitPayment(rec) {
  rate_('pay', 20);
  rec = rec || {};
  const s = findStu_(rec.cls, rec.roll, rec.name);
  if (!s) throw new Error('শিক্ষার্থী যাচাই হয়নি');
  const items = (Array.isArray(rec.items) ? rec.items : []).slice(0, 40).map(function (x) {
    return { head: String(x.head || '').substr(0, 60), month: String(x.month || '').substr(0, 40), amt: Math.max(0, Math.round(+x.amt || 0)) };
  }).filter(function (x) { return x.head && x.amt > 0; });
  if (!items.length) throw new Error('কোনো ফি নির্বাচন করা হয়নি');
  const amt = items.reduce(function (t, x) { return t + x.amt; }, 0);
  if (amt > 500000) throw new Error('টাকার পরিমাণ অস্বাভাবিক বেশি');
  const method = String(rec.method || '').substr(0, 40);
  const trx = String(rec.trx || '').toUpperCase().replace(/[^A-Z0-9]/g, '').substr(0, 30);
  const sender = String(rec.sender || '').replace(/[^0-9+A-Za-z ]/g, '').substr(0, 40);
  if (!method) throw new Error('পেমেন্ট মাধ্যম দিন');
  if (trx.length < 6) throw new Error('সঠিক ট্রানজেকশন আইডি দিন');
  return lock_(function () {
    const all = loadTable_('Payments', 'Payments');
    if (all.some(function (x) { return String(x.trx) === trx && String(x.method) === method && x.status !== 'বাতিল'; }))
      throw new Error('এই ট্রানজেকশন আইডি আগেই জমা দেওয়া হয়েছে');
    if (all.filter(function (x) { return String(x.sid) === String(s.id) && x.status === 'অপেক্ষমান'; }).length >= 10)
      throw new Error('এই শিক্ষার্থীর অনেকগুলো পেমেন্ট যাচাই বাকি — আগে সেগুলো যাচাই হতে দিন');
    const code = 'PAY-' + Utilities.getUuid().replace(/[^a-zA-Z0-9]/g, '').substr(0, 8).toUpperCase();
    all.push({ code: code, date: now_(), sid: s.id, name: s.name, cls: s.cls, roll: s.roll, items: items, amt: amt,
      method: method, sender: sender, trx: trx, note: String(rec.note || '').substr(0, 200), status: 'অপেক্ষমান', rno: '', reason: '' });
    saveTable_('Payments', 'Payments', all);
    return { ok: true, code: code, amt: amt };
  });
}
function checkPayment(code) {
  rate_('chk', 40);
  code = String(code || '').trim().toUpperCase();
  const r = loadTable_('Payments', 'Payments').filter(function (x) { return String(x.code) === code; })[0];
  if (!r) throw new Error('এই রেফারেন্স কোডে কোনো পেমেন্ট পাওয়া যায়নি');
  const out = { status: r.status, date: r.date, amt: +r.amt || 0, head: headText_(r.items), reason: r.status === 'বাতিল' ? (r.reason || '') : '', rec: null };
  if (r.status === 'গৃহীত') out.rec = { rno: r.rno, date: String(r.date).substr(0, 10), name: r.name, sid: r.sid, cls: r.cls, roll: r.roll,
    head: headText_(r.items), month: '', amt: +r.amt || 0, pm: r.method + ' · TrxID ' + r.trx };
  return out;
}
function getPayments(tok) {
  auth_(tok, ['admin']);
  return loadTable_('Payments', 'Payments').reverse().slice(0, 1500);
}
function setPaymentStatus(tok, code, status, extra) {
  auth_(tok, ['admin']);
  if (['গৃহীত', 'বাতিল', 'অপেক্ষমান'].indexOf(status) < 0) throw new Error('অবৈধ অবস্থা');
  return lock_(function () {
    const all = loadTable_('Payments', 'Payments'), r = all.filter(function (x) { return String(x.code) === String(code); })[0];
    if (!r) throw new Error('পেমেন্ট পাওয়া যায়নি');
    if (r.status === 'গৃহীত' && status !== 'গৃহীত') throw new Error('গৃহীত পেমেন্ট বদলানো যায় না');
    if (r.status === 'গৃহীত' && status === 'গৃহীত') return true;   // আগেই গৃহীত — একই রশিদ নম্বর বহাল
    r.status = status;
    if (status === 'গৃহীত') r.rno = String(extra || '');
    if (status === 'বাতিল') r.reason = String(extra || '').substr(0, 200);
    saveTable_('Payments', 'Payments', all);
    return true;
  });
}

/* ---------- পাঞ্চ মেশিন ---------- */
function parseTs_(ts) {
  if (!ts) return now_();
  const m = String(ts).match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (!m) throw new Error('তারিখ-সময়ের ফরম্যাট ভুল (yyyy-MM-dd HH:mm:ss)');
  const p = function (v) { return ('0' + v).slice(-2); };
  return m[1] + '-' + p(m[2]) + '-' + p(m[3]) + ' ' + p(m[4]) + ':' + m[5] + ':' + p(m[6] || '00');
}
function devOf_(key) {
  key = String(key || '');
  if (key.length < 16) throw new Error('অবৈধ ডিভাইস কী');
  const d = loadTable_('Devices', 'Devices').filter(function (x) { return String(x.key) === key && String(x.on) !== '0' && x.type === 'hook'; })[0];
  if (!d) throw new Error('অবৈধ ডিভাইস কী');
  return d;
}
function appendPunches_(dev, list) {
  return lock_(function () {
    const all = loadTable_('Punches', 'Punches'), seen = {};
    all.forEach(function (x) { seen[x.dev + '|' + x.pid + '|' + x.t] = 1; });
    let n = 0;
    list.forEach(function (p) {
      const pid = String(p.pid || '').trim().substr(0, 40);
      if (!pid) return;
      const t = parseTs_(p.t), k = dev.name + '|' + pid + '|' + t;
      if (seen[k]) return;
      seen[k] = 1; n++;
      all.push({ id: Utilities.getUuid().substr(0, 10), t: t, dev: dev.name, pid: pid });
    });
    if (n) saveTable_('Punches', 'Punches', all.slice(-5000));
    return n;
  });
}
function devicePunch(key, pid, ts) {
  rate_('dp', 300);
  const dev = devOf_(key);
  return { ok: true, added: appendPunches_(dev, [{ pid: pid, t: ts }]) };
}
function devicePunchBatch(key, list) {
  rate_('dpb', 60);
  const dev = devOf_(key);
  if (!Array.isArray(list) || !list.length) throw new Error('তালিকা ফাঁকা');
  return { ok: true, added: appendPunches_(dev, list.slice(0, 300)) };
}
function getPunches(tok, days) {
  auth_(tok, ['admin']);
  const from = Utilities.formatDate(new Date(Date.now() - (+days || 7) * 86400000), 'Asia/Dhaka', 'yyyy-MM-dd HH:mm:ss');
  return loadTable_('Punches', 'Punches').filter(function (x) { return String(x.t) >= from; }).slice(-3000);
}
