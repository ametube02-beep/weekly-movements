/**
 * التحركات الاسبوعية للجنة الاختبارات — محافظة الجيزة (العياط والبدرشين)
 * Apps Script backend: Sheet = source of truth.
 */
var SPREADSHEET_ID = '1ZQ3gssz_S8Hr0gRyvrroqZmQRMRFW3NnwC6HPgxOt8E';
var TABS = {
  mov: 'الحركات', dar: 'الدور', testers: 'المختبرين',
  users: 'الحسابات', settings: 'الإعدادات', audit: 'سجل_التدقيق'
};
var HEADERS = {
  mov: ['المعرف','معرف_الجهاز','التاريخ','اليوم','الشهر','الأسبوع','المختبر','هاتف المختبر','الدار','معرف_الدار','القرية','العنوان التفصيلي','هاتف صاحب الدار','عدد الطلاب','من','إلى','ملاحظات','المنطقة','من سجلها','وقت التسجيل'],
  dar: ['المعرف','اسم الدار','القرية','العنوان التفصيلي','اسم صاحب الدار','رقم الهاتف','عدد الطلاب','المنطقة','آخر تاريخ اختبار','الحالة','تاريخ الأرشفة','ملاحظات'],
  testers: ['المعرف','الاسم','رقم الهاتف','المنطقة','الحالة'],
  users: ['المعرف','اسم المستخدم','الاسم','الدور','المنطقة','الملح','البصمة','لازم يغير كلمة المرور','الحالة','تاريخ الإنشاء','آخر دخول','بصمات قديمة'],
  settings: ['المفتاح','القيمة'],
  audit: ['الوقت','المستخدم','العملية','التفاصيل','المنطقة']
};
var DEFAULTS = ['Admin1234', 'Test1234', '12345678', 'Admin@1234'];

/* ============ utils ============ */
function ss_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }
function nowIso_() { return Utilities.formatDate(new Date(), 'Africa/Cairo', "yyyy-MM-dd'T'HH:mm:ss"); }
function uuid_() { return Utilities.getUuid(); }
function normAr_(s) {
  return String(s == null ? '' : s).trim()
    .replace(/[\u064B-\u0652\u0670\u0640]/g, '')
    .replace(/[أإآٱ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي')
    .replace(/ؤ/g, 'و').replace(/ئ/g, 'ي')
    .replace(/\s+/g, ' ').toLowerCase();
}
function normPhone_(p) {
  var d = String(p == null ? '' : p).replace(/[^\d]/g, '');
  if (d.indexOf('0020') === 0) d = d.slice(4);
  if (d.indexOf('20') === 0 && d.length > 10) d = d.slice(2);
  if (d.charAt(0) === '0') d = d.slice(1);
  return d;
}
function sha256_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { var v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? '0' + v : v; }).join('');
}
function salt_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }
function hashPass_(salt, pass) { return sha256_(salt + ':' + pass); }

function secret_() {
  var p = PropertiesService.getScriptProperties();
  var s = p.getProperty('TOKEN_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('TOKEN_SECRET', s); }
  return s;
}
function sign_(payloadB64) {
  return Utilities.computeHmacSha256Signature(payloadB64, secret_())
    .map(function (b) { var v = (b < 0 ? b + 256 : b).toString(16); return v.length === 1 ? '0' + v : v; }).join('');
}
function makeToken_(u) {
  var payload = { u: String(u['المعرف']), n: String(u['اسم المستخدم']), r: String(u['الدور']), g: String(u['المنطقة'] || ''), e: Date.now() + 1000 * 60 * 60 * 24 * 14 };
  var b64 = Utilities.base64EncodeWebSafe(JSON.stringify(payload));
  return b64 + '.' + sign_(b64);
}
function readToken_(token) {
  if (!token || String(token).indexOf('.') < 0) return null;
  var parts = String(token).split('.');
  if (parts.length !== 2) return null;
  if (sign_(parts[0]) !== parts[1]) return null;
  var payload;
  try { payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString()); } catch (err) { return null; }
  if (!payload || !payload.e || payload.e < Date.now()) return null;
  return payload;
}

/* ============ sheet io ============ */

var TEXT_COLS = { 'هاتف المختبر': 1, 'هاتف صاحب الدار': 1, 'رقم الهاتف': 1 };
var DATE_COLS = { 'التاريخ': 1, 'آخر تاريخ اختبار': 1, 'تاريخ الأرشفة': 1 };
var TIME_COLS = { 'من': 1, 'إلى': 1 };
function cellOut_(h, v) {
  if (v instanceof Date) {
    if (TIME_COLS[h]) return Utilities.formatDate(v, 'Africa/Cairo', 'HH:mm');
    if (h === 'وقت التسجيل') return Utilities.formatDate(v, 'Africa/Cairo', "yyyy-MM-dd'T'HH:mm:ss");
    return Utilities.formatDate(v, 'Africa/Cairo', 'yyyy-MM-dd');
  }
  if (TEXT_COLS[h] && typeof v === 'number') return String(v);
  return v;
}
function cellIn_(h, v) {
  if (v == null) return '';
  if ((TEXT_COLS[h] || TIME_COLS[h]) && String(v).trim() !== '') return "'" + String(v).trim();
  return v;
}

function tabKey_(name) {
  if (HEADERS[name]) return name;
  for (var k in TABS) { if (TABS[k] === name) return k; }
  return name;
}
function tab_(name) {
  name = tabKey_(name);
  var sh = ss_().getSheetByName(TABS[name]);
  if (!sh) { sh = ss_().insertSheet(name); }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function readAll_(name) {
  name = tabKey_(name);
  var sh = tab_(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var values = sh.getRange(2, 1, last - 1, HEADERS[name].length).getValues();
  var head = HEADERS[name];
  return values.map(function (row, i) {
    var o = { _row: i + 2 };
    for (var c = 0; c < head.length; c++) o[head[c]] = cellOut_(head[c], row[c]);
    return o;
  });
}
function appendRow_(name, obj) {
  name = tabKey_(name);
  var sh = tab_(name);
  var head = HEADERS[name];
  var row = head.map(function (h) { return cellIn_(h, obj[h]); });
  sh.appendRow(row);
  return sh.getLastRow();
}
function writeRow_(name, rowIndex, obj) {
  name = tabKey_(name);
  var sh = tab_(name);
  var head = HEADERS[name];
  var row = head.map(function (h) { return cellIn_(h, obj[h]); });
  sh.getRange(rowIndex, 1, 1, head.length).setValues([row]);
}
function deleteRow_(name, rowIndex) {
  tab_(tabKey_(name)).deleteRow(rowIndex);
}
function findById_(name, id) {
  var rows = readAll_(name);
  for (var i = 0; i < rows.length; i++) if (String(rows[i]['المعرف']) === String(id)) return rows[i];
  return null;
}

/* ============ settings ============ */
function settingsMap_() {
  var rows = readAll_('settings');
  var m = {};
  rows.forEach(function (r) { if (r['المفتاح']) m[String(r['المفتاح'])] = r['القيمة']; });
  return m;
}
function setSetting_(key, value) {
  var rows = readAll_('settings');
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i]['المفتاح']) === String(key)) {
      writeRow_('settings', rows[i]._row, { 'المفتاح': key, 'القيمة': value });
      return;
    }
  }
  appendRow_('settings', { 'المفتاح': key, 'القيمة': value });
}
function getSetting_(key, dflt) {
  var m = settingsMap_();
  return m[key] === undefined || m[key] === '' ? dflt : m[key];
}

/* ============ setup ============ */
function ensureReady_() {
  Object.keys(TABS).forEach(function (k) { tab_(TABS[k]); });
  var m = settingsMap_();
  if (m['المناطق'] === undefined) setSetting_('المناطق', JSON.stringify(['العياط', 'البدرشين']));
  if (m['مدة الأرشيف'] === undefined) setSetting_('مدة الأرشيف', '14');
  if (m['النقل التلقائي للأرشيف'] === undefined) setSetting_('النقل التلقائي للأرشيف', 'نعم');
  if (m['تخطيط الاستيراد'] === undefined) setSetting_('تخطيط الاستيراد', JSON.stringify({ startRow: 3, ownerName: 'B', ownerPhone: 'D', village: 'G', students: 'Q' }));
  if (m['الإجازات'] === undefined) setSetting_('الإجازات', '[]');
  if (m['كود استلام حساب المدير'] === undefined) setSetting_('كود استلام حساب المدير', randomCode_());
  var users = readAll_('users');
  if (!users.length) {
    var s = salt_();
    appendRow_('users', {
      'المعرف': uuid_(), 'اسم المستخدم': 'admin', 'الاسم': 'مدير النظام', 'الدور': 'admin', 'المنطقة': '',
      'الملح': s, 'البصمة': hashPass_(s, 'Admin1234'), 'لازم يغير كلمة المرور': 'نعم', 'الحالة': 'نشط',
      'تاريخ الإنشاء': nowIso_(), 'آخر دخول': '', 'بصمات قديمة': '[]'
    });
  }
}
function randomCode_() {
  var chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', out = '';
  var rnd = Utilities.getUuid().replace(/-/g, '');
  for (var i = 0; i < 10; i++) out += chars.charAt(parseInt(rnd.charAt(i), 16) % chars.length);
  return out;
}

/* ============ audit ============ */
function audit_(who, action, details, region) {
  try {
    appendRow_('audit', { 'الوقت': nowIso_(), 'المستخدم': who || '', 'العملية': action || '', 'التفاصيل': details || '', 'المنطقة': region || '' });
  } catch (e) {}
}

/* ============ auth ============ */
function findUser_(username) {
  var rows = readAll_('users');
  var u = normAr_(username);
  for (var i = 0; i < rows.length; i++) {
    if (normAr_(rows[i]['اسم المستخدم']) === u) return rows[i];
  }
  return null;
}
function userByToken_(token) {
  var p = readToken_(token);
  if (!p) return null;
  var u = findById_('users', p.u);
  if (!u) return null;
  if (String(u['الحالة']) !== 'نشط') return null;
  return u;
}
function requireRole_(user, roles) {
  if (!user) throw new Error('الجلسة انتهت — سجل الدخول تاني');
  if (roles.indexOf(String(user['الدور'])) < 0) throw new Error('مالكش صلاحية للعملية دي');
}
function publicUser_(u) {
  return { id: String(u['المعرف']), username: String(u['اسم المستخدم']), name: String(u['الاسم']), role: String(u['الدور']), region: String(u['المنطقة'] || ''), mustChange: String(u['لازم يغير كلمة المرور']) === 'نعم', status: String(u['الحالة']) };
}
function login_(d) {
  var username = String(d.username || '').trim();
  var password = String(d.password || '');
  if (!username || !password) throw new Error('اكتب اسم المستخدم وكلمة المرور');
  var u = findUser_(username);
  if (!u) throw new Error('اسم المستخدم أو كلمة المرور غلط');
  if (String(u['الحالة']) !== 'نشط') throw new Error('الحساب موقوف — كلم مدير النظام');
  var salt = String(u['الملح']);
  if (hashPass_(salt, password) !== String(u['البصمة'])) throw new Error('اسم المستخدم أو كلمة المرور غلط');
  writeRow_('users', u._row, Object.assign({}, u, { 'آخر دخول': nowIso_() }));
  var pu = publicUser_(u);
  audit_(pu.username, 'تسجيل دخول', '', pu.region);
  return { token: makeToken_(u), user: pu };
}
function changePassword_(d) {
  var token = d.token;
  var u = userByToken_(token);
  if (!u) throw new Error('الجلسة انتهت — سجل الدخول تاني');
  var oldPass = String(d.oldPassword || '');
  var newPass = String(d.newPassword || '');
  var code = String(d.code || '').trim();
  if (hashPass_(String(u['الملح']), oldPass) !== String(u['البصمة'])) throw new Error('كلمة المرور الحالية غلط');
  if (newPass.length < 8) throw new Error('كلمة المرور الجديدة لازم 8 خانات على الأقل');
  if (newPass === oldPass) throw new Error('كلمة المرور الجديدة لازم تكون مختلفة عن القديمة');
  var oldList = [];
  try { oldList = JSON.parse(String(u['بصمات قديمة'] || '[]')); } catch (e) { oldList = []; }
  var newHash = hashPass_(String(u['الملح']), newPass);
  if (oldList.indexOf(newHash) >= 0) throw new Error('كلمة المرور دي استخدمتها قبل كده — اختار واحدة جديدة');
  var isDefault = DEFAULTS.indexOf(oldPass) >= 0;
  if (isDefault && String(u['الدور']) === 'admin') {
    var claim = String(getSetting_('كود استلام حساب المدير', ''));
    if (!claim || claim === 'تم الاستلام') throw new Error('حساب المدير مستلم بالفعل — كلم مدير النظام');
    if (!code) throw new Error('لازم تكتب كود الاستلام عشان تستلم حساب المدير — الكود موجود في ورقة «الإعدادات» في الشيت');
    if (code !== claim) throw new Error('كود الاستلام غلط — راجع ورقة «الإعدادات» في الشيت');
    setSetting_('كود استلام حساب المدير', 'تم الاستلام');
  }
  oldList.push(String(u['البصمة']));
  writeRow_('users', u._row, Object.assign({}, u, {
    'البصمة': newHash, 'لازم يغير كلمة المرور': 'لا', 'بصمات قديمة': JSON.stringify(oldList.slice(-10))
  }));
  var fresh = findById_('users', u['المعرف']);
  audit_(String(u['اسم المستخدم']), 'تغيير كلمة المرور', '', String(u['المنطقة'] || ''));
  return { token: makeToken_(fresh), user: publicUser_(fresh) };
}

/* ============ movements ============ */
function assertRegion_(user, region) {
  if (String(user['الدور']) === 'admin') return;
  var mine = String(user['المنطقة'] || '');
  if (region && String(region).trim() && String(region).trim() !== mine) {
    throw new Error('مش مسموح تتعامل مع منطقة تانية — انت مسئول ' + (mine || 'منطقة غير محددة'));
  }
}

function weekKey_(dateStr) {
  var d = new Date(dateStr + 'T00:00:00Z');
  if (isNaN(d.getTime())) return '';
  var day = d.getUTCDay(); // 0 sun
  var diffToSat = (day + 1) % 7; // Saturday start
  var sat = new Date(d.getTime() - diffToSat * 86400000);
  return Utilities.formatDate(sat, 'UTC', 'yyyy-MM-dd');
}
function toMin_(t) {
  var m = String(t || '').match(/^(\d{1,2}):(\d{2})/);
  return m ? parseInt(m[1], 10) * 60 + parseInt(m[2], 10) : null;
}
function findConflicts_(mv, list) {
  var out = [];
  var from = toMin_(mv['من']), to = toMin_(mv['إلى']);
  var wk = weekKey_(mv['التاريخ']);
  for (var i = 0; i < list.length; i++) {
    var x = list[i];
    if (String(x['المعرف']) === String(mv['المعرف'] || '')) continue;
    if (String(x['التاريخ']) === String(mv['التاريخ']) && normAr_(x['المختبر']) === normAr_(mv['المختبر'])) {
      var f2 = toMin_(x['من']), t2 = toMin_(x['إلى']);
      if (from !== null && to !== null && f2 !== null && t2 !== null) {
        if (from < t2 && f2 < to) out.push({ type: 'tester', msg: 'المختبر ' + mv['المختبر'] + ' عنده تحرك في نفس اليوم في نفس الوقت (' + x['من'] + ' - ' + x['إلى'] + ') عند ' + x['الدار'] });
      }
    }
    if (wk && weekKey_(x['التاريخ']) === wk && normAr_(x['الدار']) === normAr_(mv['الدار']) && normAr_(x['المختبر']) !== normAr_(mv['المختبر'])) {
      out.push({ type: 'dar', msg: 'الدار ' + mv['الدار'] + ' عندها تحرك في نفس الأسبوع مع المختبر ' + x['المختبر'] + ' يوم ' + x['التاريخ'] });
    }
  }
  return out;
}
function saveMovement_(d, user) {
  requireRole_(user, ['admin', 'region']);
  var mv = d.movement || {};
  assertRegion_(user, mv['المنطقة']);
  if (!mv['التاريخ']) throw new Error('اختار التاريخ');
  if (!mv['المختبر']) throw new Error('اختار المختبر');
  if (!mv['الدار']) throw new Error('اختار الدار');
  if (!mv['من'] || !mv['إلى']) throw new Error('اكتب موعد الاختبار من وإلى');
  if (user['الدور'] !== 'admin') mv['المنطقة'] = user['المنطقة'];
  if (!mv['المنطقة']) throw new Error('المنطقة مطلوبة');
  var list = readAll_('mov');
  if (d.clientId) {
    for (var i = 0; i < list.length; i++) {
      if (String(list[i]['معرف_الجهاز']) === String(d.clientId)) {
        return { duplicate: true, id: String(list[i]['المعرف']), conflicts: [] };
      }
    }
  }
  var conflicts = findConflicts_(mv, list);
  if (conflicts.length && !(d.force && user['الدور'] === 'admin')) {
    return { saved: false, conflicts: conflicts };
  }
  var id = mv['المعرف'] || uuid_();
  var rec = {};
  HEADERS.mov.forEach(function (h) { rec[h] = mv[h] == null ? '' : mv[h]; });
  rec['المعرف'] = id;
  rec['معرف_الجهاز'] = d.clientId || '';
  rec['المنطقة'] = mv['المنطقة'];
  rec['من سجلها'] = String(user['اسم المستخدم']);
  rec['وقت التسجيل'] = nowIso_();
  if (!rec['هاتف المختبر']) {
    var t = testerByName_(rec['المختبر']);
    if (t) rec['هاتف المختبر'] = t['رقم الهاتف'];
  }
  appendRow_('mov', rec);
  var dar = findById_('dar', rec['معرف_الدار']);
  if (dar) {
    var last = String(dar['آخر تاريخ اختبار'] || '');
    if (!last || String(rec['التاريخ']) > last) writeRow_('dar', dar._row, Object.assign({}, dar, { 'آخر تاريخ اختبار': rec['التاريخ'], 'الحالة': 'نشطة', 'تاريخ الأرشفة': '' }));
  }
  audit_(String(user['اسم المستخدم']), 'إضافة تحرك', rec['الدار'] + ' / ' + rec['المختبر'] + ' / ' + rec['التاريخ'], rec['المنطقة']);
  return { saved: true, id: id, conflicts: conflicts };
}
function testerByName_(name) {
  var list = readAll_('testers');
  for (var i = 0; i < list.length; i++) if (normAr_(list[i]['الاسم']) === normAr_(name)) return list[i];
  return null;
}
function updateMovement_(d, user) {
  requireRole_(user, ['admin']);
  var mv = d.movement || {};
  var rec = findById_('mov', mv['المعرف']);
  if (!rec) throw new Error('التحرك غير موجود');
  var merged = Object.assign({}, rec, mv);
  var conflicts = findConflicts_(merged, readAll_('mov'));
  if (conflicts.length && !d.force) return { saved: false, conflicts: conflicts };
  writeRow_('mov', rec._row, merged);
  audit_(String(user['اسم المستخدم']), 'تعديل تحرك', merged['الدار'] + ' / ' + merged['التاريخ'], merged['المنطقة']);
  return { saved: true, conflicts: conflicts };
}
function deleteMovement_(d, user) {
  requireRole_(user, ['admin']);
  var rec = findById_('mov', d.id);
  if (!rec) throw new Error('التحرك غير موجود');
  deleteRow_('mov', rec._row);
  audit_(String(user['اسم المستخدم']), 'حذف تحرك', rec['الدار'] + ' / ' + rec['التاريخ'], rec['المنطقة']);
  return { deleted: true };
}

/* ============ dars ============ */
function saveDar_(d, user) {
  var dar = d.dar || {};
  if (!dar['اسم الدار']) throw new Error('اسم الدار مطلوب');
  if (!dar['المنطقة']) throw new Error('المنطقة مطلوبة');
  assertRegion_(user, dar['المنطقة']);
  if (user['الدور'] !== 'admin') { requireRole_(user, ['admin', 'region']); dar['المنطقة'] = user['المنطقة']; }
  if (dar['المعرف']) {
    var rec = findById_('dar', dar['المعرف']);
    if (!rec) throw new Error('الدار غير موجودة');
    var merged = Object.assign({}, rec, dar);
    writeRow_('dar', rec._row, merged);
    audit_(String(user['اسم المستخدم']), 'تعديل دار', merged['اسم الدار'], merged['المنطقة']);
    return { id: String(merged['المعرف']), updated: true };
  }
  var id = uuid_();
  var rec2 = {};
  HEADERS.dar.forEach(function (h) { rec2[h] = dar[h] == null ? '' : dar[h]; });
  rec2['المعرف'] = id;
  rec2['الحالة'] = dar['الحالة'] || 'نشطة';
  appendRow_('dar', rec2);
  audit_(String(user['اسم المستخدم']), 'إضافة دار', rec2['اسم الدار'], rec2['المنطقة']);
  return { id: id, added: true };
}
function deleteDar_(d, user) {
  requireRole_(user, ['admin']);
  var rec = findById_('dar', d.id);
  if (!rec) throw new Error('الدار غير موجودة');
  deleteRow_('dar', rec._row);
  audit_(String(user['اسم المستخدم']), 'حذف دار', rec['اسم الدار'], rec['المنطقة']);
  return { deleted: true };
}
function reactivateDar_(d, user) {
  requireRole_(user, ['admin']);
  var rec = findById_('dar', d.id);
  if (!rec) throw new Error('الدار غير موجودة');
  writeRow_('dar', rec._row, Object.assign({}, rec, { 'الحالة': 'نشطة', 'تاريخ الأرشفة': '' }));
  audit_(String(user['اسم المستخدم']), 'إعادة تفعيل دار', rec['اسم الدار'], rec['المنطقة']);
  return { ok: true };
}

/* ============ archive ============ */
function archiveCandidates_() {
  var days = parseInt(getSetting_('مدة الأرشيف', '14'), 10) || 14;
  var today = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
  var dars = readAll_('dar');
  var movs = readAll_('mov');
  var scheduled = {};
  movs.forEach(function (m) { if (String(m['التاريخ']) >= today) scheduled[String(m['معرف_الدار'])] = true; });
  var out = [];
  dars.forEach(function (x) {
    if (String(x['الحالة']) === 'مؤرشفة') return;
    var last = String(x['آخر تاريخ اختبار'] || '');
    if (!last) return;
    var age = Math.floor((new Date(today + 'T00:00:00Z') - new Date(last + 'T00:00:00Z')) / 86400000);
    if (age < days) return;
    if (scheduled[String(x['المعرف'])]) return;
    out.push({ id: String(x['المعرف']), name: String(x['اسم الدار']), village: String(x['القرية'] || ''), region: String(x['المنطقة'] || ''), last: last, days: age });
  });
  return out;
}
function archiveRun_(d, user, dry) {
  requireRole_(user, ['admin']);
  var list = archiveCandidates_();
  if (dry) return { count: list.length, list: list };
  var n = 0;
  list.forEach(function (c) {
    var rec = findById_('dar', c.id);
    if (!rec) return;
    writeRow_('dar', rec._row, Object.assign({}, rec, { 'الحالة': 'مؤرشفة', 'تاريخ الأرشفة': Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd') }));
    n++;
  });
  if (n) audit_(String(user['اسم المستخدم']), 'أرشفة تلقائية', n + ' دار', '');
  return { archived: n, list: list };
}
function autoArchive_() {
  if (String(getSetting_('النقل التلقائي للأرشيف', 'نعم')) !== 'نعم') return;
  var today = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
  if (String(getSetting_('آخر فحص أرشيف', '')) === today) return;
  setSetting_('آخر فحص أرشيف', today);
  var list = archiveCandidates_();
  list.forEach(function (c) {
    var rec = findById_('dar', c.id);
    if (!rec) return;
    writeRow_('dar', rec._row, Object.assign({}, rec, { 'الحالة': 'مؤرشفة', 'تاريخ الأرشفة': today }));
  });
  if (list.length) audit_('النظام', 'أرشفة تلقائية', list.length + ' دار', '');
}

/* ============ users / testers ============ */
function saveUser_(d, user) {
  requireRole_(user, ['admin']);
  var u = d.user || {};
  if (!u['اسم المستخدم']) throw new Error('اسم المستخدم مطلوب');
  if (!u['الاسم']) throw new Error('الاسم مطلوب');
  if (['admin', 'region', 'viewer'].indexOf(String(u['الدور'])) < 0) throw new Error('الدور غير صحيح');
  if (u['الدور'] !== 'admin' && !u['المنطقة']) throw new Error('اختار المنطقة');
  var existing = findUser_(u['اسم المستخدم']);
  if (existing && String(existing['المعرف']) !== String(u['المعرف'] || '')) throw new Error('اسم المستخدم موجود بالفعل');
  var pass = String(d.password || '');
  if (u['المعرف']) {
    var rec = findById_('users', u['المعرف']);
    if (!rec) throw new Error('الحساب غير موجود');
    var merged = Object.assign({}, rec, {
      'اسم المستخدم': u['اسم المستخدم'], 'الاسم': u['الاسم'], 'الدور': u['الدور'], 'المنطقة': u['المنطقة'] || ''
    });
    if (pass) {
      if (pass.length < 8) throw new Error('كلمة المرور لازم 8 خانات على الأقل');
      if (DEFAULTS.indexOf(pass) >= 0) throw new Error('ممنوع تحط كلمة المرور الافتراضية لحساب موجود');
      var s = salt_();
      var oldList = [];
      try { oldList = JSON.parse(String(rec['بصمات قديمة'] || '[]')); } catch (e) { oldList = []; }
      oldList.push(String(rec['البصمة']));
      merged['الملح'] = s; merged['البصمة'] = hashPass_(s, pass);
      merged['لازم يغير كلمة المرور'] = 'نعم'; merged['بصمات قديمة'] = JSON.stringify(oldList.slice(-10));
    }
    writeRow_('users', rec._row, merged);
    audit_(String(user['اسم المستخدم']), 'تعديل حساب', merged['اسم المستخدم'], '');
    return { id: String(merged['المعرف']), updated: true };
  }
  if (pass.length < 8) throw new Error('كلمة المرور لازم 8 خانات على الأقل');
  if (DEFAULTS.indexOf(pass) >= 0) throw new Error('ممنوع تحط كلمة المرور الافتراضية لحساب موجود');
  var salt = salt_();
  var id = uuid_();
  appendRow_('users', {
    'المعرف': id, 'اسم المستخدم': u['اسم المستخدم'], 'الاسم': u['الاسم'], 'الدور': u['الدور'], 'المنطقة': u['المنطقة'] || '',
    'الملح': salt, 'البصمة': hashPass_(salt, pass), 'لازم يغير كلمة المرور': 'نعم', 'الحالة': 'نشط',
    'تاريخ الإنشاء': nowIso_(), 'آخر دخول': '', 'بصمات قديمة': '[]'
  });
  audit_(String(user['اسم المستخدم']), 'إضافة حساب', u['اسم المستخدم'] + ' / ' + u['الدور'], '');
  return { id: id, added: true };
}
function setUserStatus_(d, user) {
  requireRole_(user, ['admin']);
  var rec = findById_('users', d.id);
  if (!rec) throw new Error('الحساب غير موجود');
  if (String(rec['اسم المستخدم']) === String(user['اسم المستخدم'])) throw new Error('مش ممكن توقف حسابك انت');
  writeRow_('users', rec._row, Object.assign({}, rec, { 'الحالة': d.status === 'موقوف' ? 'موقوف' : 'نشط' }));
  audit_(String(user['اسم المستخدم']), 'تغيير حالة حساب', rec['اسم المستخدم'] + ' → ' + d.status, '');
  return { ok: true };
}
function saveTester_(d, user) {
  requireRole_(user, ['admin', 'region']);
  var t = d.tester || {};
  if (!t['الاسم']) throw new Error('اسم المختبر مطلوب');
  if (!t['رقم الهاتف']) throw new Error('رقم هاتف المختبر مطلوب');
  assertRegion_(user, t['المنطقة']);
  if (user['الدور'] !== 'admin') t['المنطقة'] = user['المنطقة'];
  if (!t['المنطقة']) throw new Error('المنطقة مطلوبة');
  if (t['المعرف']) {
    var rec = findById_('testers', t['المعرف']);
    if (!rec) throw new Error('المختبر غير موجود');
    writeRow_('testers', rec._row, Object.assign({}, rec, t));
    return { id: String(t['المعرف']), updated: true };
  }
  var id = uuid_();
  appendRow_('testers', { 'المعرف': id, 'الاسم': t['الاسم'], 'رقم الهاتف': t['رقم الهاتف'], 'المنطقة': t['المنطقة'], 'الحالة': 'نشط' });
  audit_(String(user['اسم المستخدم']), 'إضافة مختبر', t['الاسم'], t['المنطقة']);
  return { id: id, added: true };
}
function deleteTester_(d, user) {
  requireRole_(user, ['admin']);
  var rec = findById_('testers', d.id);
  if (!rec) throw new Error('المختبر غير موجود');
  deleteRow_('testers', rec._row);
  return { deleted: true };
}

/* ============ import ============ */
function importDars_(d, user) {
  if (['admin', 'region'].indexOf(String(user['الدور'])) < 0) throw new Error('مالكش صلاحية');
  var rows = d.rows || [];
  assertRegion_(user, d.region);
  if (user['الدور'] !== 'admin') {
    for (var ri = 0; ri < rows.length; ri++) { assertRegion_(user, rows[ri].region); }
  }
  var report = { added: 0, updated: 0, rejected: 0, rejectedRows: [], fileName: d.fileName || '' };
  var dars = readAll_('dar');
  rows.forEach(function (r) {
    var region = user['الدور'] === 'admin' ? String(r.region || d.region || '') : String(user['المنطقة']);
    if (!r.ownerName && !r.phone) { report.rejected++; report.rejectedRows.push({ row: r.row, reason: 'مفيش اسم صاحب دار ولا رقم هاتف' }); return; }
    if (!region) { report.rejected++; report.rejectedRows.push({ row: r.row, reason: 'المنطقة غير محددة' }); return; }
    var phone = normPhone_(r.phone);
    var found = null;
    if (phone) {
      for (var i = 0; i < dars.length; i++) if (normPhone_(dars[i]['رقم الهاتف']) === phone) { found = dars[i]; break; }
    }
    if (!found && r.ownerName) {
      for (var j = 0; j < dars.length; j++) if (normAr_(dars[j]['اسم صاحب الدار']) === normAr_(r.ownerName) && normAr_(dars[j]['القرية']) === normAr_(r.village || '')) { found = dars[j]; break; }
    }
    if (found) {
      var merged = Object.assign({}, found, {
        'اسم الدار': found['اسم الدار'] || r.darName || r.ownerName,
        'القرية': r.village || found['القرية'],
        'اسم صاحب الدار': r.ownerName || found['اسم صاحب الدار'],
        'رقم الهاتف': r.phone || found['رقم الهاتف'],
        'عدد الطلاب': r.students !== '' && r.students != null ? r.students : found['عدد الطلاب'],
        'المنطقة': found['المنطقة'] || region
      });
      writeRow_('dar', found._row, merged);
      found['رقم الهاتف'] = merged['رقم الهاتف']; found['اسم صاحب الدار'] = merged['اسم صاحب الدار'];
      report.updated++;
    } else {
      var rec = {
        'المعرف': uuid_(), 'اسم الدار': r.darName || ('دار ' + (r.ownerName || '')), 'القرية': r.village || '',
        'العنوان التفصيلي': '', 'اسم صاحب الدار': r.ownerName || '', 'رقم الهاتف': r.phone || '',
        'عدد الطلاب': r.students || '', 'المنطقة': region, 'آخر تاريخ اختبار': '', 'الحالة': 'نشطة', 'تاريخ الأرشفة': '', 'ملاحظات': 'استيراد: ' + (d.fileName || '')
      };
      appendRow_('dar', rec);
      dars.push(rec);
      report.added++;
    }
  });
  audit_(String(user['اسم المستخدم']), 'استيراد دور', (d.fileName || '') + ' — مضاف ' + report.added + ' / محدث ' + report.updated + ' / مرفوض ' + report.rejected, '');
  return report;
}

/* ============ state ============ */
function state_(d, user) {
  try { autoArchive_(); } catch (e) {}
  var isAdmin = String(user['الدور']) === 'admin';
  var region = String(user['المنطقة'] || '');
  var movs = readAll_('mov').filter(function (m) { return isAdmin || String(m['المنطقة']) === region; })
    .map(function (m) { var o = Object.assign({}, m); delete o._row; return o; });
  var dars = readAll_('dar').filter(function (x) { return isAdmin || String(x['المنطقة']) === region; })
    .map(function (x) { var o = Object.assign({}, x); delete o._row; return o; });
  var testers = readAll_('testers').filter(function (t) { return isAdmin || String(t['المنطقة']) === region; })
    .map(function (t) { var o = Object.assign({}, t); delete o._row; return o; });
  var out = {
    serverTime: nowIso_(), movements: movs, dars: dars, testers: testers,
    settings: {
      regions: JSON.parse(getSetting_('المناطق', '["العياط","البدرشين"]')),
      archiveDays: parseInt(getSetting_('مدة الأرشيف', '14'), 10) || 14,
      autoArchive: String(getSetting_('النقل التلقائي للأرشيف', 'نعم')) === 'نعم',
      importLayout: JSON.parse(getSetting_('تخطيط الاستيراد', '{"startRow":3,"ownerName":"B","ownerPhone":"D","village":"G","students":"Q"}')),
      holidays: JSON.parse(getSetting_('الإجازات', '[]')),
      adminClaimed: String(getSetting_('كود استلام حساب المدير', '')) === 'تم الاستلام'
    }
  };
  if (isAdmin) {
    out.users = readAll_('users').map(function (u) { var o = publicUser_(u); return o; });
    out.audit = readAll_('audit').slice(-200).map(function (a) { var o = Object.assign({}, a); delete o._row; return o; });
  }
  return out;
}

/* ============ router ============ */
function route_(action, d) {
  ensureReady_();
  d = d || {};
  switch (action) {
    case 'ping': return { ok: true, version: 1, time: nowIso_() };
    case 'login': return login_(d);
    case 'changePassword': return changePassword_(d);
    default: break;
  }
  var user = userByToken_(d.token);
  if (!user) throw new Error('الجلسة انتهت — سجل الدخول تاني');
  var lock = LockService.getScriptLock();
  var mutating = ['saveMovement', 'updateMovement', 'deleteMovement', 'saveDar', 'deleteDar', 'reactivateDar', 'saveTester', 'deleteTester', 'saveUser', 'setUserStatus', 'importDars', 'archiveRun', 'saveSetting', 'restore'].indexOf(action) >= 0;
  if (mutating) lock.waitLock(25000);
  try {
    switch (action) {
      case 'state': return state_(d, user);
      case 'saveMovement': return saveMovement_(d, user);
      case 'updateMovement': return updateMovement_(d, user);
      case 'deleteMovement': return deleteMovement_(d, user);
      case 'saveDar': return saveDar_(d, user);
      case 'deleteDar': return deleteDar_(d, user);
      case 'reactivateDar': return reactivateDar_(d, user);
      case 'saveTester': return saveTester_(d, user);
      case 'deleteTester': return deleteTester_(d, user);
      case 'saveUser': return saveUser_(d, user);
      case 'setUserStatus': return setUserStatus_(d, user);
      case 'importDars': return importDars_(d, user);
      case 'archivePreview': return archiveRun_(d, user, true);
      case 'archiveRun': return archiveRun_(d, user, false);
      case 'saveSetting': requireRole_(user, ['admin']); setSetting_(String(d.key), String(d.value)); audit_(String(user['اسم المستخدم']), 'تغيير إعداد', d.key + ' = ' + d.value, ''); return { ok: true };
      case 'backup': requireRole_(user, ['admin']); return { movements: readAll_('mov').map(strip_), dars: readAll_('dar').map(strip_), testers: readAll_('testers').map(strip_), settings: settingsMap_(), at: nowIso_() };
      default: throw new Error('طلب غير معروف: ' + action);
    }
  } finally {
    if (mutating) { try { lock.releaseLock(); } catch (e) {} }
  }
}
function strip_(o) { var c = Object.assign({}, o); delete c._row; return c; }

function handle_(action, data, e) {
  var res;
  try {
    res = { ok: true, data: route_(action, data) };
  } catch (err) {
    res = { ok: false, error: (err && err.message) ? String(err.message) : 'حصل خطأ غير متوقع' };
  }
  var body = JSON.stringify(res);
  var cb = e && e.parameter && e.parameter.callback;
  if (cb) return ContentService.createTextOutput(cb + '(' + body + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}
function doGet(e) {
  var p = (e && e.parameter) || {};
  var data = {};
  if (p.data) { try { data = JSON.parse(p.data); } catch (err) { data = {}; } }
  return handle_(p.action || 'ping', data, e);
}
function doPost(e) {
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { body = {}; }
  return handle_(body.action || 'ping', body.data || body, e);
}
function setup() { ensureReady_(); return 'ready'; }
