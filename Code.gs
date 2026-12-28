const SS_ID = '1L26j54CmPZc6twmg4zHJuZmcP0fqFWmDlK0D3Jt8fBc';
const SHEET = 'Clients';
const TZ = 'Europe/Sofia';
const FOLDER_ID = '1RgrN5Sbx-CL6GdP5_11KA92GNv_b4_KJ';
const ADMINS = ['+359898751453', '+359885606382'];
const ADMIN_PW = 'adminbelume';
const W = 26;
const IDLE_DAYS = 92;

function ss_() {
  return SpreadsheetApp.openById(SS_ID);
}

function sh_() {
  return ss_().getSheetByName(SHEET);
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Belumė · Лоялна карта')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function today_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function ym_(d) {
  return Utilities.formatDate(d, TZ, 'yyyy-MM');
}

function dn_(s) {
  return Date.parse(String(s).slice(0, 10)) / 86400000;
}

function addDays_(s, k) {
  return Utilities.formatDate(new Date((dn_(s) + k) * 86400000), 'UTC', 'yyyy-MM-dd');
}

function expEnd_() {
  const p = today_().split('-').map(Number);
  return Utilities.formatDate(new Date(Date.UTC(p[0], p[1] + 1, 0)), 'UTC', 'yyyy-MM-dd');
}

function find_(s, phone) {
  const f = s.getRange(2, 1, Math.max(s.getLastRow() - 1, 1), 1).createTextFinder(phone).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}

function hash_(salt, pw) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pw));
}

function uid_() {
  return Utilities.getUuid().replace(/-/g, '');
}

function codes_() {
  const set = [];
  while (set.length < 12) {
    const c = String(Math.floor(100000 + Math.random() * 900000));
    if (set.indexOf(c) < 0) set.push(c);
  }
  return set;
}

function vac_() {
  return JSON.parse(PropertiesService.getScriptProperties().getProperty('vac') || 'null');
}

function vacNow_() {
  const v = vac_();
  return v && v.to >= today_() ? v : null;
}

function rwMap_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('rwmap2');
  if (hit) return JSON.parse(hit);
  const s = ss_().getSheetByName('Rewards');
  const n = s ? s.getLastRow() : 0;
  const o = { tiers: [], map: {}, en: {} };
  if (n > 1) {
    s.getRange(2, 1, n - 1, 4).getValues().forEach(function (r) {
      const t = String(r[0]).trim();
      if (!t || !r[1]) return;
      if (o.tiers.indexOf(t) < 0) {
        o.tiers.push(t);
        o.map[t] = {};
        o.en[t] = {};
      }
      o.map[t][Number(r[1])] = String(r[2]);
      o.en[t][Number(r[1])] = String(r[3] || '');
    });
  }
  cache.put('rwmap2', JSON.stringify(o), 300);
  return o;
}

function lvMap_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('lvmap2');
  if (hit) return JSON.parse(hit);
  const s = ss_().getSheetByName('Levels');
  const n = s ? s.getLastRow() : 0;
  let L = n > 1 ? s.getRange(2, 1, n - 1, 5).getValues().filter(function (r) { return String(r[0]).trim(); }).map(function (r) {
    return { name: String(r[0]), from: Number(r[1]) || 0, icon: String(r[2]), tag: String(r[3]), tagEn: String(r[4] || '') };
  }) : [];
  if (!L.length) L = [{ name: 'Orchid', from: 0, icon: '', tag: '', tagEn: '' }];
  L.sort(function (a, b) { return a.from - b.from; });
  cache.put('lvmap2', JSON.stringify(L), 300);
  return L;
}

function level_(count, loyal) {
  const L = lvMap_();
  let i = 0;
  L.forEach(function (x, k) { if (count >= x.from) i = k; });
  if (loyal) i = L.length - 1;
  const nx = loyal ? null : L[i + 1];
  return { name: L[i].name, icon: L[i].icon, tag: L[i].tag, tagEn: L[i].tagEn, next: nx ? { name: nx.name, left: nx.from - count } : null };
}

function rewardFor_(n, loyal) {
  const o = rwMap_();
  const t = loyal || n > 12 ? (o.tiers[1] || o.tiers[0]) : o.tiers[0];
  const k = ((n - 1) % 12) + 1;
  return [(o.map[t] || {})[k] || 'Изненада', (o.en[t] || {})[k] || ''];
}

function push_(s, r, m, codes, loyal) {
  const n = m.length + 1;
  const rr = rewardFor_(n, loyal);
  m.push({ n: n, at: new Date().toISOString(), exp: expEnd_(), used: false, rw: rr[0], rwe: rr[1] });
  if (n % 12 === 0) {
    const c = codes_();
    s.getRange(r, 10, 1, 12).setNumberFormat('@').setValues([c]);
    return c;
  }
  return codes;
}

function pub_(v) {
  const m = JSON.parse(v[4] || '[]');
  const loyal = String(v[25]) === 'loyal';
  return { phone: String(v[0]), first: String(v[1]), last: String(v[2]), joined: String(v[3]), m: m, today: today_(), vac: vacNow_(), loyal: loyal, lv: level_(m.length, loyal) };
}

function st_(e, n) {
  if (e.used) return 'used';
  if (today_() > e.exp) return 'exp';
  return e.n < n - 1 ? 'off' : 'act';
}

function blocked_(k) {
  return Number(CacheService.getScriptCache().get(k) || 0) >= 5;
}

function fail_(k) {
  const c = CacheService.getScriptCache();
  c.put(k, String(Number(c.get(k) || 0) + 1), 900);
}

function clear_(k) {
  CacheService.getScriptCache().remove(k);
}

function lk_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function log_(actor, phone, action, detail) {
  let s = ss_().getSheetByName('Log');
  if (!s) {
    s = ss_().insertSheet('Log');
    s.appendRow(['time', 'actor', 'phone', 'action', 'detail']);
  }
  s.insertRowBefore(2);
  s.getRange(2, 1, 1, 5).clearFormat().setNumberFormat('@').setValues([[new Date().toISOString(), actor, phone, action, detail || '']]);
}

function write_(s, r, m, codes, phone) {
  s.getRange(r, 5, 1, 5).setNumberFormat('@').setValues([[JSON.stringify(m), new Date().toISOString(), m.length, m.length ? m[m.length - 1].at : '', String(codes[m.length % 12])]]);
  CacheService.getScriptCache().remove('c' + phone);
}

function session_(s, phone, token) {
  if (!token) return null;
  const r = find_(s, phone);
  if (!r) return null;
  const v = s.getRange(r, 1, 1, W).getValues()[0];
  return String(v[23]) === String(token) ? { r: r, v: v } : null;
}

function adm_(p, t) {
  return ADMINS.indexOf(p) >= 0 && PropertiesService.getScriptProperties().getProperty('a' + p) === t;
}

function register(d) {
  return lk_(function () {
    const s = sh_();
    const phone = String(d.phone || '');
    const first = String(d.first || '').trim();
    const last = String(d.last || '').trim();
    const pw = String(d.password || '');
    const email = String(d.email || '').trim().toLowerCase();
    if (!/^\+\d{8,15}$/.test(phone) || first.length < 2 || last.length < 2 || pw.length < 6 || ADMINS.indexOf(phone) >= 0 || email.length > 120 || !/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email)) return { ok: false, err: 'invalid' };
    if (find_(s, phone)) return { ok: false, err: 'exists' };
    const salt = uid_();
    const token = uid_() + uid_();
    const cs = codes_();
    const joined = today_();
        s.insertRowBefore(2);
    const g = s.getRange(2, 1, 1, W);
    g.clearFormat();
    g.setNumberFormat('@').setValues([[phone, first, last, joined, '[]', new Date().toISOString(), 0, '', cs[0]].concat(cs, [hash_(salt, pw), salt, token, email, ''])]);
    s.getRange(2, 9).setBackground('#FAE6F2').setFontWeight('bold');
    log_('client', phone, 'register', email);
    return { ok: true, token: token, client: { phone: phone, first: first, last: last, joined: joined, m: [], today: joined, vac: vacNow_(), loyal: false, lv: level_(0, false) } };
  });
}

function login(phone, pw) {
  const k = 'l' + phone;
  if (blocked_(k)) return { ok: false, err: 'locked' };
  if (ADMINS.indexOf(phone) >= 0) {
    if (String(pw) !== ADMIN_PW) {
      fail_(k);
      return { ok: false, err: 'bad' };
    }
    clear_(k);
    const t = uid_() + uid_();
    PropertiesService.getScriptProperties().setProperty('a' + phone, t);
    return { ok: true, token: t, admin: true };
  }
  return lk_(function () {
    const s = sh_();
    const r = find_(s, phone);
    if (!r) {
      fail_(k);
      return { ok: false, err: 'bad' };
    }
    const v = s.getRange(r, 1, 1, W).getValues()[0];
    if (hash_(String(v[22]), String(pw)) !== String(v[21])) {
      fail_(k);
      return { ok: false, err: 'bad' };
    }
    clear_(k);
    const token = uid_() + uid_();
    s.getRange(r, 24).setNumberFormat('@').setValue(token);
    CacheService.getScriptCache().remove('c' + phone);
    return { ok: true, token: token, client: pub_(v) };
  });
}

function me(phone, token) {
  if (ADMINS.indexOf(phone) >= 0) return adm_(phone, token) ? { ok: true, admin: true } : { ok: false, err: 'auth' };
  const cache = CacheService.getScriptCache();
  const hit = cache.get('c' + phone);
  if (hit) {
    const o = JSON.parse(hit);
    if (o.t === token) {
      o.c.today = today_();
      o.c.vac = vacNow_();
      return { ok: true, client: o.c };
    }
  }
  const x = session_(sh_(), phone, token);
  if (!x) return { ok: false, err: 'auth' };
  const c = pub_(x.v);
  cache.put('c' + phone, JSON.stringify({ t: token, c: c }), 600);
  return { ok: true, client: c };
}

function unlock(phone, token, code) {
  return lk_(function () {
    const s = sh_();
    const x = session_(s, phone, token);
    if (!x) return { ok: false, err: 'auth' };
    const m = JSON.parse(x.v[4] || '[]');
    let codes = x.v.slice(9, 21).map(String);
    const k = 'u' + phone;
    if (blocked_(k)) return { ok: false, err: 'locked' };
    if (String(code).trim() !== codes[m.length % 12]) {
      fail_(k);
      return { ok: false, err: 'code' };
    }
    clear_(k);
    codes = push_(s, x.r, m, codes, String(x.v[25]) === 'loyal');
    write_(s, x.r, m, codes, phone);
    log_('client', phone, 'unlock', String(m.length));
    const c = pub_(x.v);
    c.m = m;
    c.lv = level_(m.length, c.loyal);
    return { ok: true, client: c };
  });
}

function useReward(phone, token, n) {
  return lk_(function () {
    const s = sh_();
    const x = session_(s, phone, token);
    if (!x) return { ok: false, err: 'auth' };
    const m = JSON.parse(x.v[4] || '[]');
    const e = m[n - 1];
    if (!e || st_(e, m.length) !== 'act') return { ok: false, err: 'invalid' };
    const lastAt = m[m.length - 1].at;
    if (m.some(function (y) { return y.usedAt && y.usedAt >= lastAt; })) return { ok: false, err: 'visit' };
    e.used = true;
    e.usedAt = new Date().toISOString();
    write_(s, x.r, m, x.v.slice(9, 21).map(String), phone);
    log_('client', phone, 'use', String(n));
    const c = pub_(x.v);
    c.m = m;
    return { ok: true, client: c };
  });
}

function deleteMe(phone, token, pw) {
  return lk_(function () {
    const s = sh_();
    const x = session_(s, phone, token);
    if (!x) return { ok: false, err: 'auth' };
    if (hash_(String(x.v[22]), String(pw)) !== String(x.v[21])) return { ok: false, err: 'bad' };
    s.deleteRow(x.r);
    CacheService.getScriptCache().remove('c' + phone);
    log_('client', phone, 'delete', 'self');
    return { ok: true };
  });
}

function adminList(p, t) {
  if (!adm_(p, t)) return { ok: false, err: 'auth' };
  const s = sh_();
  const n = s.getLastRow();
  const list = n < 2 ? [] : s.getRange(2, 1, n - 1, W).getValues().map(function (r) {
    const c = pub_(r);
    c.codes = r.slice(9, 21).map(String);
    c.email = String(r[24]);
    return c;
  });
  return { ok: true, list: list, vac: vac_(), url: ScriptApp.getService().getUrl() };
}

function adminAct(p, t, phone, act, n) {
  return lk_(function () {
    if (!adm_(p, t)) return { ok: false, err: 'auth' };
    const s = sh_();
    const r = find_(s, phone);
    if (!r) return { ok: false, err: 'invalid' };
    const v = s.getRange(r, 1, 1, W).getValues()[0];
    const m = JSON.parse(v[4] || '[]');
    const e = m[n - 1];
    let codes = v.slice(9, 21).map(String);
    let temp = '';
    if (act === 'delete') {
      s.deleteRow(r);
      CacheService.getScriptCache().remove('c' + phone);
      log_('admin', phone, 'delete', '');
      return { ok: true };
    }
    if (act === 'reset') {
      temp = uid_().slice(0, 8);
      const salt = uid_();
      s.getRange(r, 22, 1, 3).setNumberFormat('@').setValues([[hash_(salt, temp), salt, uid_() + uid_()]]);
      CacheService.getScriptCache().remove('c' + phone);
    } else if (act === 'unlock') {
      codes = push_(s, r, m, codes, String(v[25]) === 'loyal');
    } else if (act === 'back') {
      if (!m.length) return { ok: false, err: 'invalid' };
      m.pop();
    } else if (act === 'use' && e) {
      e.used = true;
      e.usedAt = new Date().toISOString();
    } else if (act === 'restore' && e) {
      e.used = false;
      delete e.usedAt;
    } else return { ok: false, err: 'invalid' };
    if (act !== 'reset') write_(s, r, m, codes, phone);
    log_('admin', phone, act, n ? String(n) : '');
    const c = pub_(v);
    c.m = m;
    c.lv = level_(m.length, c.loyal);
    c.codes = codes;
    c.email = String(v[24]);
    return { ok: true, client: c, temp: temp };
  });
}

function adminLog(p, t) {
  if (!adm_(p, t)) return { ok: false, err: 'auth' };
  const s = ss_().getSheetByName('Log');
  const n = s ? s.getLastRow() : 0;
  if (n < 2) return { ok: true, rows: [] };
  return { ok: true, rows: s.getRange(2, 1, Math.min(n - 1, 150), 5).getValues().map(function (r) { return r.map(String); }) };
}

function adminVac(p, t, from, to) {
  if (!adm_(p, t)) return { ok: false, err: 'auth' };
  const props = PropertiesService.getScriptProperties();
  if (!from || !to || to < from) {
    props.deleteProperty('vac');
    return { ok: true, vac: null };
  }
  const v = { from: from, to: to, done: false };
  props.setProperty('vac', JSON.stringify(v));
  log_('admin', '', 'vacation', from + ' - ' + to);
  return { ok: true, vac: v };
}

function daily() {
  const s = sh_();
  const n = s.getLastRow();
  if (n < 2) return;
  const today = today_();
  const vac = vac_();
  const props = PropertiesService.getScriptProperties();
  const shift = vac && !vac.done && today > vac.to ? dn_(vac.to) - dn_(vac.from) + 1 : 0;
  const onVac = vac && today >= vac.from && today <= vac.to;
  const v = s.getRange(2, 1, n - 1, W).getValues();
  const del = [];
  for (let i = 0; i < v.length; i++) {
    const row = i + 2;
    const phone = String(v[i][0]);
    if (dn_(today) - dn_(String(v[i][5])) > IDLE_DAYS) {
      del.push(row);
      continue;
    }
    const m = JSON.parse(v[i][4] || '[]');
    let ch = false;
    if (shift) {
      m.forEach(function (e) {
        if (!e.used && e.exp >= vac.from) {
          e.exp = addDays_(e.exp, shift);
          delete e.rem;
          ch = true;
        }
      });
    }
    if (!onVac && v[i][24]) {
      m.forEach(function (e) {
        if (!e.rem && st_(e, m.length) === 'act' && dn_(e.exp) - dn_(today) <= 7) {
          try {
            MailApp.sendEmail(String(v[i][24]), 'Belumė · наградата ти скоро изтича', 'Здравей, ' + v[i][1] + '!\n\nНаградата „' + (e.rw || 'наградата') + '“ е валидна до ' + e.exp.split('-').reverse().join('.') + '. Използвай я при следващото си посещение.\n\nBelumė · Luxury. You can wear.');
            e.rem = true;
            ch = true;
          } catch (x) {}
        }
      });
    }
    if (ch) {
      s.getRange(row, 5).setNumberFormat('@').setValue(JSON.stringify(m));
      CacheService.getScriptCache().remove('c' + phone);
    }
  }
  for (let j = del.length - 1; j >= 0; j--) {
    log_('system', String(v[del[j] - 2][0]), 'auto-delete', '3 месеца без посещение');
    CacheService.getScriptCache().remove('c' + v[del[j] - 2][0]);
    s.deleteRow(del[j]);
  }
  if (shift) {
    vac.done = true;
    props.setProperty('vac', JSON.stringify(vac));
  }
}

function backup() {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  DriveApp.getFileById(SS_ID).makeCopy('БАЗА · резервно копие ' + today_(), folder);
  const old = Date.now() - 56 * 86400000;
  const it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next();
    if (f.getName().indexOf('БАЗА · резервно копие') === 0 && f.getDateCreated().getTime() < old) f.setTrashed(true);
  }
}

function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('daily').timeBased().everyDays(1).atHour(9).create();
  ScriptApp.newTrigger('backup').timeBased().onWeekDay(ScriptApp.WeekDay.SUNDAY).atHour(3).create();
  backup();
}

function exists(phone) {
  return find_(sh_(), String(phone)) > 0;
}

function forgotStart(phone) {
  phone = String(phone);
  const k = 'f' + phone;
  if (blocked_(k)) return { ok: false, err: 'locked' };
  fail_(k);
  if (ADMINS.indexOf(phone) >= 0) {
    log_('system', phone, 'forgot', 'admin-no-email');
    return { ok: true };
  }
  const s = sh_();
  const r = find_(s, phone);
  if (!r) {
    log_('system', phone, 'forgot', 'no-profile');
    return { ok: true };
  }
  const v = s.getRange(r, 1, 1, W).getValues()[0];
  const email = String(v[24]).trim();
  if (!email) {
    log_('system', phone, 'forgot', 'no-email');
    return { ok: false, err: 'noemail' };
  }
  const code = String(Math.floor(100000 + Math.random() * 900000));
  CacheService.getScriptCache().put('q' + phone, code, 900);
  try {
    MailApp.sendEmail(email, 'Belumė · нова парола', 'Здравей, ' + v[1] + '!\n\nКодът за смяна на паролата е: ' + code + '\nКодът важи 15 минути. Ако не си го поискала ти, игнорирай това съобщение.\n\nBelumė · Luxury. You can wear.');
    log_('system', phone, 'forgot', 'sent to ' + email);
  } catch (x) {
    log_('system', phone, 'forgot', 'mailfail: ' + x.message);
    return { ok: false, err: 'mailfail' };
  }
  return { ok: true };
}

function testMail() {
  const to = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(to, 'Belumė · тест', 'Ако виждаш това, изпращането на имейли работи.');
  return 'Изпратено до ' + to + '. Оставащи писма днес: ' + MailApp.getRemainingDailyQuota();
}

function forgotFinish(phone, code, pw) {
  phone = String(phone);
  return lk_(function () {
    const k = 'g' + phone;
    if (blocked_(k)) return { ok: false, err: 'locked' };
    if (String(pw).length < 6) return { ok: false, err: 'invalid' };
    const cache = CacheService.getScriptCache();
    const real = cache.get('q' + phone);
    if (!real) return { ok: false, err: 'expired' };
    if (String(code).trim() !== real) {
      fail_(k);
      return { ok: false, err: 'code' };
    }
    const s = sh_();
    const r = find_(s, phone);
    if (!r) return { ok: false, err: 'invalid' };
    cache.remove('q' + phone);
    clear_(k);
    const salt = uid_();
    const token = uid_() + uid_();
    s.getRange(r, 22, 1, 3).setNumberFormat('@').setValues([[hash_(salt, String(pw)), salt, token]]);
    cache.remove('c' + phone);
    log_('client', phone, 'password-reset', 'email');
    return { ok: true, token: token, client: pub_(s.getRange(r, 1, 1, W).getValues()[0]) };
  });
}

function adminLoyal(p, t, phone, on) {
  return lk_(function () {
    if (!adm_(p, t)) return { ok: false, err: 'auth' };
    const s = sh_();
    const r = find_(s, phone);
    if (!r) return { ok: false, err: 'invalid' };
    s.getRange(r, 26).setNumberFormat('@').setValue(on ? 'loyal' : '');
    CacheService.getScriptCache().remove('c' + phone);
    log_('admin', phone, on ? 'loyal-on' : 'loyal-off', '');
    const v = s.getRange(r, 1, 1, W).getValues()[0];
    const c = pub_(v);
    c.codes = v.slice(9, 21).map(String);
    c.email = String(v[24]);
    return { ok: true, client: c };
  });
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const fns = {
      register: register, login: login, me: me, unlock: unlock, useReward: useReward, deleteMe: deleteMe,
      forgotStart: forgotStart, forgotFinish: forgotFinish, exists: exists,
      adminList: adminList, adminAct: adminAct, adminLoyal: adminLoyal, adminLog: adminLog, adminVac: adminVac
    };
    out = fns[req.fn] ? fns[req.fn].apply(null, req.args || []) : { ok: false, err: 'invalid' };
  } catch (x) {
    out = { ok: false, err: 'invalid' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
