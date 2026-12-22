/* =====================================================================
   HESABLA — Riyaziyyat tətbiqi · Google Apps Script (server)
   • hər kəs bir dəfə qeydiyyatdan keçir (ad, soyad, telefon)
   • qeydiyyatdan 5 gün sonra avtomatik bloklanır
   • müəllim panelində "💳 Ödəniş edib" → 1, 2, 4 və ya 6 ay seçilir; müddət həmin gündən hesablanır
   • bir nömrə maksimum 2 cihazda; 3-cü cihaz üçün müəllim "+1 cihaz" icazəsi verir
   • 🕵️ bir cihazda 5 günlük sınaq bitib (abunə yoxdur) və sonra başqa nömrə ilə qeydiyyat olarsa → müəllim panelində xəbərdarlıq; müəllim cihazı bloklaya bilər
   • ▶️ YouTube videoları müəllim panelindən əlavə olunur ("Ayarlar" vərəqi, B1)
   • ✏️ Müəllim hər sualı redaktə edə bilir (düzəlişlər "Ayarlar" vərəqində)
   • Rəylər ("Oxudum"), Elan lövhəsi, İrəliləyiş (eyni nömrə ilə başqa cihazda nəticələr geri gəlir)
   QURAŞDIRMA: README.md-dəki addımlara baxın.
   ===================================================================== */
const ADMIN_PASS = 'BURAYA-PANEL-SIFRESI'; /* 🔐 Müəllim panelinin şifrəsi */
const TRIAL_DAYS = 5, DEV_MAX = 2, MONTHS = [1, 2, 4, 6];
const DAY = 864e5, DF = 'dd.mm.yyyy hh:mm';
const UL = ['Telefon', 'Ad', 'Soyad', 'Qeydiyyat tarixi', 'Son giriş', 'Bloklanıb', 'Blok növü', 'Ödəniş tarixi', 'Ay sayı', 'Bitmə tarixi', 'Müəllim', 'İstisna', 'Cihaz limiti'];

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
const ms = x => x instanceof Date ? x.getTime() : (+x || 0);
const isTrue = x => x === true || /^(true|bəli|beli|yes|1)$/i.test(String(x).trim());
const cleanTel = t => String(t || '').replace(/\D/g, '').replace(/^994/, '').replace(/^0/, '').slice(0, 9);
function addMonths(t, n) { const d = new Date(t); d.setMonth(d.getMonth() + n); return d.getTime(); }
const dt = t => t ? new Date(t) : '';

function panelKey() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('PANEL_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); p.setProperty('PANEL_KEY', k); }
  return k;
}

/* ---------- İstifadəçilər ---------- */
function usersSheet() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('İstifadəçilər');
  if (!s) { s = ss.insertSheet('İstifadəçilər'); s.appendRow(UL); s.getRange(1, 1, 1, UL.length).setFontWeight('bold'); s.setFrozenRows(1); s.setColumnWidth(1, 110); }
  return s;
}
function allRows(s) { const n = s.getLastRow() - 1; return n > 0 ? s.getRange(2, 1, n, UL.length).getValues() : []; }
function findRow(v, tel) { for (let i = 0; i < v.length; i++) if (cleanTel(v[i][0]) === tel) return i; return -1; }
function writeRow(s, i, r) {
  r[0] = "'" + cleanTel(r[0]);
  s.getRange(i + 2, 1, 1, UL.length).setValues([r]);
  s.getRange(i + 2, 1).setNumberFormat('@');
  s.getRange(i + 2, 4, 1, 2).setNumberFormat(DF); s.getRange(i + 2, 8).setNumberFormat(DF); s.getRange(i + 2, 10).setNumberFormat(DF);
}
const toObj = r => ({ tel: cleanTel(r[0]), ad: String(r[1]), soyad: String(r[2]), qeyd: ms(r[3]), son: ms(r[4]), blok: isTrue(r[5]), ab: String(r[6] || ''), pay: ms(r[7]), m: +r[8] || 0, end: ms(r[9]), tch: isTrue(r[10]), ex: isTrue(r[11]), lim: +r[12] || DEV_MAX });

/* bloklanıbmı? (lazım olsa sətri yeniləyir) */
function ruleBlocked(r, now) {
  if (isTrue(r[10])) return false;                                    /* müəllim */
  const end = ms(r[9]);
  if (end && now < end) return isTrue(r[5]) && r[6] === 'əl';         /* abunəçi: yalnız əl ilə blok */
  if (isTrue(r[5])) return true;
  if (isTrue(r[11])) return false;                                    /* istisna */
  if (end && now >= end) { r[5] = true; r[6] = 'müddət'; return true; } /* abunə bitib */
  if (now - ms(r[3]) >= TRIAL_DAYS * DAY) { r[5] = true; r[6] = 'avto'; return true; }
  return false;
}
function leftOf(r, now) {
  const end = ms(r[9]);
  if (end && now < end) return { kind: 'pay', end: end };
  return { kind: 'trial', end: ms(r[3]) + TRIAL_DAYS * DAY };
}

/* şagird: qeydiyyat + hər açılışda yoxlama */
function ping(o, now) {
  const tel = cleanTel(o.tel); if (tel.length !== 9) return { ok: false, error: 'tel' };
  const s = usersSheet(), v = allRows(s); let i = findRow(v, tel), r;
  /* 🕵️ cihaz izi: bloklanmış cihaz / yeni nömrə xəbərdarlığı */
  const dx = (i >= 0 && isTrue(v[i][10])) ? null : dxCheck_(tel, o, v, now);
  if (dx && dx.blk) return { ok: true, dvblok: true };
  if (i < 0) {
    r = ["'" + tel, String(o.ad || '').slice(0, 60), String(o.soyad || '').slice(0, 60), new Date(now), new Date(now), false, '', '', '', '', false, false, DEV_MAX];
    i = v.length; v.push(r);
  } else { r = v[i]; r[4] = new Date(now); }
  /* 📱 cihaz limiti */
  const lim = +r[12] || DEV_MAX;
  if (!isTrue(r[10]) && !dvAllow_(tel, o.dev, o.dn, now, lim)) { writeRow(s, i, r); return { ok: true, dev: 'limit', lim: lim }; }
  const b = ruleBlocked(r, now);
  writeRow(s, i, r);
  const L = leftOf(r, now);
  return { ok: true, blok: b, ab: String(r[6] || ''), tch: isTrue(r[10]), kind: L.kind, end: L.end };
}

/* müəllim əməliyyatları */
function setUser(o, now) {
  const s = usersSheet(), v = allRows(s), i = findRow(v, cleanTel(o.tel));
  if (i < 0) return { ok: false, error: 'tel' };
  const r = v[i];
  if (o.a === 'del') { s.deleteRow(i + 2); dvReset_(cleanTel(o.tel)); return { ok: true }; }
  if (o.a === 'pay') {
    const m = +o.m; if (MONTHS.indexOf(m) < 0) return { ok: false, error: 'm' };
    r[7] = new Date(now); r[8] = m; r[9] = new Date(addMonths(now, m)); r[5] = false; r[6] = '';
  }
  if (o.a === 'unpay') { r[7] = ''; r[8] = ''; r[9] = ''; }
  if (o.a === 'block') { r[5] = !!o.v; r[6] = o.v ? 'əl' : ''; if (!o.v && !ms(r[9])) r[11] = true; }
  if (o.a === 'tch') { r[10] = !!o.v; if (o.v) { r[5] = false; r[6] = ''; } }
  if (o.a === 'devp') { r[12] = (+r[12] || DEV_MAX) + 1; }
  if (o.a === 'dvreset') { r[12] = DEV_MAX; dvReset_(cleanTel(o.tel)); }
  if (o.a === 'ren') { r[1] = String(o.ad || r[1]).slice(0, 60); r[2] = String(o.soyad || r[2]).slice(0, 60); }
  writeRow(s, i, r);
  return { ok: true };
}
function listUsers(now) {
  const s = usersSheet(), v = allRows(s);
  v.forEach((r, i) => { const was = isTrue(r[5]); ruleBlocked(r, now); if (isTrue(r[5]) !== was) writeRow(s, i, r); });
  const dm = dvMap_();
  return v.filter(r => cleanTel(r[0])).map(toObj).map(u => Object.assign(u, dm[u.tel] || { dv: 0, dvl: [] }));
}

/* ---------- 📱 Cihazlar ---------- */
function dvSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Cihazlar');
  if (!s) { s = ss.insertSheet('Cihazlar'); s.appendRow(['Telefon', 'Cihaz sayı', 'Son giriş', 'Cihazlar (avtomatik — dəyişməyin)']); s.getRange(1, 1, 1, 4).setFontWeight('bold'); s.setFrozenRows(1); s.setColumnWidth(4, 420); }
  return s;
}
function dvFind_(s, tel) {
  const n = s.getLastRow(); if (n < 2) return 0;
  const c = s.getRange(2, 1, n - 1, 1).createTextFinder(tel).matchEntireCell(true).findNext();
  return c ? c.getRow() : 0;
}
function dvAllow_(tel, dev, dn, now, lim) {
  dev = String(dev || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 24);
  if (!dev) return true;
  const s = dvSheet_(), r = dvFind_(s, tel);
  let L = [];
  if (r) { try { L = JSON.parse(s.getRange(r, 4).getValue() || '[]'); } catch (e) { L = []; } }
  if (!Array.isArray(L)) L = [];
  const x = L.find(d => d.i === dev), name = String(dn || '').slice(0, 40);
  if (!x && L.length >= lim) return false;                           /* 3-cü cihaz */
  if (x) { x.l = now; if (name) x.n = name; } else L.push({ i: dev, n: name, f: now, l: now });
  const row = ["'" + tel, L.length, new Date(now), JSON.stringify(L)];
  if (r) s.getRange(r, 1, 1, 4).setValues([row]); else s.appendRow(row);
  s.getRange(r || s.getLastRow(), 3).setNumberFormat(DF);
  return true;
}
function dvReset_(tel) { const s = dvSheet_(), r = dvFind_(s, tel); if (r) s.deleteRow(r); }

/* ---------- 🕵️ Cihaz izi: hansı cihazdan hansı nömrələr girib ---------- */
const XL = ['Tarix', 'Cihaz', 'Cihaz kodu', 'Yeni nömrə', 'Yeni ad', 'Əvvəlki nömrə', 'Əvvəlki ad', 'Status', 'ID'];
function dxSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Cihaz izi');
  if (!s) { s = ss.insertSheet('Cihaz izi'); s.appendRow(['Cihaz kodu', 'Cihaz', 'Nömrələr (avtomatik — dəyişməyin)', 'Bloklanıb', 'Yenilənib']); s.getRange(1, 1, 1, 5).setFontWeight('bold'); s.setFrozenRows(1); s.setColumnWidth(3, 320); }
  return s;
}
function xSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Xəbərdarlıqlar');
  if (!s) { s = ss.insertSheet('Xəbərdarlıqlar'); s.appendRow(XL); s.getRange(1, 1, 1, XL.length).setFontWeight('bold'); s.setFrozenRows(1); }
  return s;
}
const dxId_ = d => String(d || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 24);
function dxFind_(s, dev) {
  const n = s.getLastRow(); if (n < 2) return 0;
  const c = s.getRange(2, 1, n - 1, 1).createTextFinder(dev).matchEntireCell(true).findNext();
  return c ? c.getRow() : 0;
}
function dxCheck_(tel, o, v, now) {
  const dev = dxId_(o.dev); if (!dev) return null;
  const s = dxSheet_(), r = dxFind_(s, dev);
  let row = r ? s.getRange(r, 1, 1, 5).getValues()[0] : ["'" + dev, '', '[]', false, ''];
  if (isTrue(row[3])) return { blk: true };
  let L = []; try { L = JSON.parse(row[2] || '[]'); } catch (e) {} if (!Array.isArray(L)) L = [];
  if (L.some(x => x.t === tel)) return null;
  const dn = String(o.dn || row[1] || '').slice(0, 40);
  /* əvvəlki nömrələrdən biri: müəllim deyil, heç abunə olmayıb, 5 günlük sınağı bitib */
  const old = L.map(x => v[findRow(v, x.t)]).filter(u => u && !isTrue(u[10]) && !ms(u[9]) && now - ms(u[3]) >= TRIAL_DAYS * DAY);
  if (old.length) {
    const u = old[old.length - 1], xs = xSheet_(), id = dev + '|' + now;
    xs.appendRow([new Date(now), dn, "'" + dev, "'" + tel, (String(o.ad || '') + ' ' + String(o.soyad || '')).trim().slice(0, 120),
      "'" + cleanTel(u[0]), (String(u[1]) + ' ' + String(u[2])).trim(), 'Yeni', "'" + id]);
    xs.getRange(xs.getLastRow(), 1).setNumberFormat(DF);
  }
  L.push({ t: tel, f: now });
  const nr = ["'" + dev, dn, JSON.stringify(L), false, new Date(now)];
  if (r) s.getRange(r, 1, 1, 5).setValues([nr]); else s.appendRow(nr);
  s.getRange(r || s.getLastRow(), 5).setNumberFormat(DF);
  return null;
}
function dxList_() {
  const xs = SpreadsheetApp.getActive().getSheetByName('Xəbərdarlıqlar'), ds = SpreadsheetApp.getActive().getSheetByName('Cihaz izi');
  const al = [], bl = [];
  if (xs && xs.getLastRow() > 1) xs.getRange(2, 1, xs.getLastRow() - 1, XL.length).getValues().forEach(r => {
    if (String(r[7]) === 'Yeni') al.push({ id: String(r[8]).replace(/^'/, ''), at: ms(r[0]), dn: String(r[1]), dev: dxId_(r[2]), tel: cleanTel(r[3]), ad: String(r[4]), otel: cleanTel(r[5]), oad: String(r[6]) });
  });
  if (ds && ds.getLastRow() > 1) ds.getRange(2, 1, ds.getLastRow() - 1, 5).getValues().forEach(r => {
    if (isTrue(r[3])) { let L = []; try { L = JSON.parse(r[2] || '[]'); } catch (e) {} bl.push({ dev: dxId_(r[0]), dn: String(r[1]), tels: (Array.isArray(L) ? L : []).map(x => x.t) }); }
  });
  return { al: al, bl: bl };
}
function dxSet_(o, now) {
  const dev = dxId_(o.dev);
  if (o.a === 'dxblk') {
    if (!dev) return { ok: false, error: 'dev' };
    const s = dxSheet_(), r = dxFind_(s, dev); if (!r) return { ok: false, error: 'dev' };
    s.getRange(r, 4).setValue(!!o.v);
  }
  /* xəbərdarlıq bağlanır: "Normaldır" və ya cihaz bloklananda */
  const xs = xSheet_(), n = xs.getLastRow();
  if (n > 1) {
    const v = xs.getRange(2, 1, n - 1, XL.length).getValues();
    v.forEach((r, i) => {
      if (String(r[7]) !== 'Yeni') return;
      if ((o.a === 'dxok' && String(r[8]).replace(/^'/, '') === String(o.id)) || (o.a === 'dxblk' && o.v && dxId_(r[2]) === dev))
        xs.getRange(i + 2, 8).setValue(o.a === 'dxok' ? 'Normaldır' : 'Bloklandı');
    });
  }
  return { ok: true };
}
function dvMap_() {
  const s = SpreadsheetApp.getActive().getSheetByName('Cihazlar'), m = {};
  if (!s || s.getLastRow() < 2) return m;
  s.getRange(2, 1, s.getLastRow() - 1, 4).getValues().forEach(r => {
    const tel = cleanTel(r[0]); if (!tel) return;
    let L = []; try { L = JSON.parse(r[3] || '[]'); } catch (e) {}
    if (!Array.isArray(L)) L = [];
    m[tel] = { dv: L.length, dvl: L.map(d => ({ n: d.n || '', f: d.f || 0, l: d.l || 0 })) };
  });
  return m;
}

/* ---------- ✍️ Təklif və rəylər ---------- */
const FL = ['Tarix', 'Telefon', 'Ad', 'Soyad', 'Rəy', 'Status', 'Oxunma tarixi', 'ID'];
function fbSheet() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Rəylər');
  if (!s) { s = ss.insertSheet('Rəylər'); s.appendRow(FL); s.getRange(1, 1, 1, FL.length).setFontWeight('bold'); s.setFrozenRows(1); s.setColumnWidth(5, 420); }
  return s;
}
function fbAll() { const s = fbSheet(), n = s.getLastRow() - 1; return { s, v: n > 0 ? s.getRange(2, 1, n, FL.length).getValues() : [] }; }
const fbObj = r => ({ id: String(r[7]), at: ms(r[0]), tel: cleanTel(r[1]), ad: String(r[2]), soyad: String(r[3]), x: String(r[4]), st: String(r[5] || 'Yeni'), rd: ms(r[6]) });
function fbRows() { return fbAll().v.filter(r => r[7] !== '').map(fbObj); }
function fbAdd(o, now) {
  const x = String(o.x || '').trim().slice(0, 2000), tel = cleanTel(o.tel);
  if (!x) return { ok: false, error: 'x' };
  const at = +o.at && +o.at <= now ? +o.at : now, id = tel + '|' + at;
  if (fbRows().some(f => f.id === id)) return { ok: true, id };
  const s = fbSheet();
  s.appendRow([new Date(at), "'" + tel, String(o.ad || '').slice(0, 60), String(o.soyad || '').slice(0, 60), x, 'Yeni', '', "'" + id]);
  s.getRange(s.getLastRow(), 1).setNumberFormat(DF);
  return { ok: true, id };
}
function fbSet(o, now) {
  const { s, v } = fbAll(), i = v.findIndex(r => String(r[7]) === String(o.id));
  if (i < 0) return { ok: false, error: 'id' };
  if (o.del) { s.deleteRow(i + 2); return { ok: true }; }
  if (o.st === 'Oxundu') { s.getRange(i + 2, 6, 1, 2).setValues([['Oxundu', new Date(now)]]); s.getRange(i + 2, 7).setNumberFormat(DF); return { ok: true }; }
  if (o.st === 'Yeni') { s.getRange(i + 2, 6, 1, 2).setValues([['Yeni', '']]); return { ok: true }; }
  return { ok: false, error: 'st' };
}

/* ---------- 📢 Elan və ayarlar ---------- */
function cfgSheet() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Ayarlar');
  if (!s) { s = ss.insertSheet('Ayarlar'); s.getRange('A1').setValue('Bu vərəqə toxunmayın: tətbiqin ayarları burada saxlanılır.'); }
  return s;
}
function cfgGet() { const v = cfgSheet().getRange('B1').getValue(); try { return v ? JSON.parse(v) : {}; } catch (e) { return {}; } }
function cfgSet(c) { cfgSheet().getRange('B1').setNumberFormat('@').setValue(JSON.stringify(c)); }


/* ---------- ✏️ Sual düzəlişləri (müəllim redaktoru): "Ayarlar" vərəqinin D sütunu ---------- */
function qxGet() {
  const s = cfgSheet(), n = +s.getRange('D1').getValue() || 0;
  if (!n) return {};
  try { return JSON.parse(s.getRange(2, 4, n, 1).getValues().map(r => String(r[0])).join('')); } catch (e) { return {}; }
}
function qxSet(m) {
  const s = cfgSheet(), txt = JSON.stringify(m), parts = [];
  for (let i = 0; i < txt.length; i += 45000) parts.push([txt.slice(i, i + 45000)]);
  if (!parts.length) parts.push(['{}']);
  const old = +s.getRange('D1').getValue() || 0;
  if (old > parts.length) s.getRange(2 + parts.length, 4, old - parts.length, 1).clearContent();
  s.getRange(2, 4, parts.length, 1).setNumberFormat('@').setValues(parts);
  s.getRange('D1').setValue(parts.length);
}

/* ---------- ☁️ İrəliləyiş (eyni nömrə ilə başqa cihazda nəticələr geri gəlir) ---------- */
const PS_NAME = 'İrəliləyiş', PS_CH = 45000, PS_MAXV = 1500000;
function psSheet_() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(PS_NAME);
  if (!s) { s = ss.insertSheet(PS_NAME); s.getRange(1, 1, 1, 4).setValues([['Nömrə', 'Yenilənib', 'Ölçü (KB)', 'Məlumat (avtomatik — dəyişməyin)']]).setFontWeight('bold'); s.setFrozenRows(1); }
  return s;
}
function psRow_(s, tel) {
  if (s.getLastRow() < 2) return 0;
  const c = s.getRange(2, 1, s.getLastRow() - 1, 1).createTextFinder(tel).matchEntireCell(true).findNext();
  return c ? c.getRow() : 0;
}
function psLoad_(s, r) {
  if (!r) return {};
  const w = s.getLastColumn(); if (w < 4) return {};
  const b64 = s.getRange(r, 4, 1, w - 3).getValues()[0].map(x => String(x || '').replace(/^~/, '')).join('');
  if (!b64) return {};
  try { return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip')).getDataAsString('UTF-8')) || {}; }
  catch (e) { return null; }
}
function psSave_(s, r, tel, map) {
  const json = JSON.stringify(map);
  const b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(json, 'application/json', 'p.json')).getBytes());
  const ch = []; for (let i = 0; i < b64.length; i += PS_CH) ch.push('~' + b64.slice(i, i + PS_CH));
  const row = ["'" + tel, new Date(), Math.round(json.length / 1024)].concat(ch);
  const put = r => {
    const old = Math.max(s.getLastColumn() - 3, 0);
    if (old > ch.length) s.getRange(r, 4 + ch.length, 1, old - ch.length).clearContent();
    s.getRange(r, 1, 1, row.length).setValues([row]); s.getRange(r, 2).setNumberFormat(DF);
  };
  if (r) return put(r);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try { put(psRow_(s, tel) || s.getLastRow() + 1); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
}
function psHandle(o) {
  const tel = cleanTel(o.tel);
  if (tel.length !== 9 || findRow(allRows(usersSheet()), tel) < 0) return { ok: false, error: 'user' };
  const s = psSheet_(), r = psRow_(s, tel), map = psLoad_(s, r);
  if (map === null) return { ok: false, error: 'read' };
  if (o.a === 'pget') return { ok: true, d: map };
  const v = String(o.v || ''); if (!v || v.length > PS_MAXV) return { ok: false, error: 'v' };
  map.hs = { v: v, t: Date.now() }; psSave_(s, r, tel, map);
  return { ok: true, t: map.hs.t };
}

/* ---------- giriş nöqtələri ---------- */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.a === 'cfg') { const c = cfgGet(); return out({ ok: true, note: c.note || null, yt: c.yt || [] }); }
  if (p.a === 'qx') return out({ ok: true, x: qxGet() });
  return out({ ok: true, app: 'HESABLA' });
}
function doPost(e) {
  let o = {}; try { o = JSON.parse(e.postData.contents || '{}'); } catch (x) {}
  if (o.a === 'pget' || o.a === 'pset') { try { return out(psHandle(o)); } catch (x) { return out({ ok: false, error: String(x) }); } }
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const now = Date.now();
    if (o.a === 'ping') return out(ping(o, now));
    if (o.a === 'tlogin') { /* 🔐 5 səhv cəhddən sonra 15 dəqiqə bağlanır */
      const c = CacheService.getScriptCache(), n = +(c.get('tl_fail') || 0);
      if (!ADMIN_PASS || ADMIN_PASS === 'BURAYA-PANEL-SIFRESI') return out({ ok: false, error: 'nopass' });
      if (n >= 5) return out({ ok: false, error: 'wait' });
      if (String(o.p || '').trim().toUpperCase() !== ADMIN_PASS.trim().toUpperCase()) { c.put('tl_fail', String(n + 1), 900); return out({ ok: false, error: 'pass' }); }
      c.remove('tl_fail'); return out({ ok: true, key: panelKey() });
    }
    if (o.a === 'fb') return out(fbAdd(o, now));
    if (o.a === 'fbmine') { const tel = cleanTel(o.tel); return out({ ok: true, rows: tel ? fbRows().filter(f => f.tel === tel).map(f => ({ id: f.id, at: f.at, x: f.x, st: f.st })) : [] }); }
    if (String(o.key || '') !== panelKey()) return out({ ok: false, error: 'key' });
    if (o.a === 'users') return out(Object.assign({ ok: true, rows: listUsers(now), now: now }, dxList_()));
    if (o.a === 'dxblk' || o.a === 'dxok') return out(dxSet_(o, now));
    if (o.a === 'fbs') return out({ ok: true, rows: fbRows() });
    if (o.a === 'fbset') return out(fbSet(o, now));
    if (['pay', 'unpay', 'block', 'tch', 'devp', 'dvreset', 'ren', 'del'].indexOf(o.a) >= 0) return out(setUser(o, now));
    if (o.a === 'qxset') { const m = qxGet(), id = String(o.id || '').slice(0, 60); if (!id) return out({ ok: false, error: 'id' });
      if (o.v && typeof o.v === 'object') m[id] = o.v; else delete m[id]; qxSet(m); return out({ ok: true }); }
    if (o.a === 'yt') { /* ▶️ YouTube videolar siyahısı */
      const L = (Array.isArray(o.list) ? o.list : []).slice(0, 300).map(v => ({ id: String(v.id || '').replace(/[^\w-]/g, '').slice(0, 11), t: String(v.t || '').slice(0, 120) })).filter(v => v.id.length === 11);
      const c = cfgGet(); c.yt = L; cfgSet(c); return out({ ok: true, yt: L }); }
    if (o.a === 'note') { const c = cfgGet(); c.note = o.note ? { t: String(o.note.t || '').slice(0, 80), x: String(o.note.x || '').slice(0, 1500), at: now } : null; cfgSet(c); return out({ ok: true, note: c.note }); }
    return out({ ok: false, error: 'a' });
  } catch (x) { return out({ ok: false, error: String(x && x.message || x) }); }
  finally { lock.releaseLock(); }
}
