/** YIMS - Yotta Inventory Management System | Code.gs (Runtime V8) */
const SS_ = SpreadsheetApp.getActiveSpreadsheet();
const TZ_ = Session.getScriptTimeZone();
const SH = {
  Users:['Email','Nama','Hash','Salt','Role','Status','Dibuat','Foto'],
  Perangkat:['Hash','Email','Dibuat','Kadaluarsa'],
  Produk:['SKU','Nama','Unit','Min','Kategori'],
  Stok:['ID','SKU','Nama','Unit','Qty','Zona','Bin','Exp'],
  Masuk:['ID','Tanggal','Supplier','Driver','SKU','Nama','Unit','Qty','Exp','Zona','Bin','Oleh','Status','TerimaOleh','TerimaWaktu'],
  Picking:['ID','Toko','NoTransfer','Tanggal','Status','Dibuat','Oleh','Selesai','SelesaiOleh','CekOleh','CekWaktu'],
  PickItem:['ID','PickID','SKU','Nama','Unit','QtyOrder','QtyPick','QtyCek','CekStatus','PickOk','Alokasi','PickOleh','PickWaktu','CekOleh','CekWaktu'],
  Riwayat:['Waktu','Tipe','SKU','Nama','Qty','Ref','Oleh'],
  Opname:['StokID','Aktual','Alasan','Waktu','Oleh','Status','VerOleh','VerWaktu','BatchID'],
  OpnameBatch:['ID','Judul','Jenis','Waktu','Oleh','Status'],
  OpnameLog:['ID','Waktu','Oleh','SKU','Nama','Zona','Bin','QtyLama','QtyBaru','Selisih','Alasan','Batch'],
  Scrap:['ID','Tanggal','SKU','Nama','Unit','Qty','Zona','Bin','Keterangan','Foto','Status','Oleh','Token','PutusOleh','PutusWaktu','PutusCatatan','StokID','FileName','FileUrl','FileId']
};
const STOK_MIN_ = 50;  // stok menipis jika total stok SKU kurang dari nilai ini
const N_ = v => { const n = parseFloat(v); return isNaN(n) ? 0 : n; };
const id_ = () => Utilities.getUuid().slice(0, 8);
const fmt_ = ms => Utilities.formatDate(new Date(ms), TZ_, 'yyyy-MM-dd');
const today_ = () => fmt_(Date.now());
const tk_ = s => String(s || '').replace(/\s+(Required Date|Transfer Request|Transfer Date|Cost Center|Origin Branch|Category Type|Project)\b.*$/i, '').trim();
const now_ = () => Utilities.formatDate(new Date(), TZ_, 'yyyy-MM-dd HH:mm:ss');

function doGet(e) {
  const prm = (e && e.parameter) || {}, clean = s => String(s || '').replace(/[^A-Za-z0-9._-]/g, '');
  const meta = t => t.evaluate().addMetaTag('viewport', 'width=device-width, initial-scale=1');
  // Halaman keputusan barang rusak untuk atasan (dibuka dari link email, tanpa login)
  if (prm.putusan) {
    const t = HtmlService.createTemplateFromFile('Putusan');
    t.cfg = JSON.stringify({ id: clean(prm.putusan), t: clean(prm.t) }).replace(/</g, '\\u003c');
    return meta(t).setTitle('YIMS - Keputusan Barang Rusak');
  }
  const c = gcfg_(), conf = { google: !!(c.id && c.secret), gl: '', gerr: '' };
  if (prm.code || prm.error) {  // kembali dari login Google
    try { conf.gl = googleCb_(prm); } catch (x) { conf.gerr = String(x.message || x); }
  }
  const t = HtmlService.createTemplateFromFile('Index');
  t.conf = JSON.stringify(conf).replace(/</g, '\\u003c');
  return meta(t).setTitle('YIMS - Yotta Inventory Management System');
}

/** Menyisipkan file HTML lain (Style.html, Script.html) ke dalam Index.html */
function include(nama) {
  return HtmlService.createHtmlOutputFromFile(nama).getContent();
}

/* ---------- Helper Sheet ---------- */
function ensure_() {
  const c = CacheService.getScriptCache();
  if (c.get('ok8')) return;
  Object.keys(SH).forEach(n => {
    let s = SS_.getSheetByName(n);
    if (!s) {
      s = SS_.insertSheet(n);
      s.getRange(1, 1, s.getMaxRows(), SH[n].length).setNumberFormat('@');
      s.getRange(1, 1, 1, SH[n].length).setValues([SH[n]]).setFontWeight('bold').setBackground('#e3f2cf');
      s.setFrozenRows(1);
    }
  });
  Object.keys(SH).forEach(n => SS_.getSheetByName(n).getRange(1, 1, 1, SH[n].length).setValues([SH[n]]));
  c.put('ok8', '1', 3600);
}
function dt_(d) {
  const h = d.getHours() + d.getMinutes() + d.getSeconds();
  return Utilities.formatDate(d, TZ_, h ? 'yyyy-MM-dd HH:mm:ss' : 'yyyy-MM-dd');
}
const MEM_ = {};  // cache baca per-eksekusi (otomatis dibuang saat ada tulis)
function rd_(n) {
  if (!MEM_[n]) MEM_[n] = rdRaw_(n);
  return MEM_[n].slice();
}
function rdRaw_(n) {
  const v = SS_.getSheetByName(n).getDataRange().getValues(), h = SH[n], o = [];
  for (let i = 1; i < v.length; i++) {
    if (v[i].join('') === '') continue;
    const r = { _r: i + 1 };
    h.forEach((k, j) => { const x = v[i][j]; r[k] = x instanceof Date ? dt_(x) : x; });
    o.push(r);
  }
  return o;
}
function apMany_(n, arr) {
  if (!arr.length) return;
  const s = SS_.getSheetByName(n), rows = arr.map(o => SH[n].map(k => o[k] === undefined ? '' : o[k]));
  if (s.getLastRow() + rows.length > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), rows.length + 100);
  s.getRange(s.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  delete MEM_[n];
}
function ap_(n, o) { SS_.getSheetByName(n).appendRow(SH[n].map(k => o[k] === undefined ? '' : o[k])); delete MEM_[n]; }
function up_(n, r, o) {
  const s = SS_.getSheetByName(n);
  SH[n].forEach((k, j) => { if (o[k] !== undefined) s.getRange(r, j + 1).setValue(o[k]); });
  delete MEM_[n];
}
function del_(n, r) { SS_.getSheetByName(n).deleteRow(r); delete MEM_[n]; }
function log_(tipe, sku, nama, qty, ref, u) {
  ap_('Riwayat', { Waktu: now_(), Tipe: tipe, SKU: sku, Nama: nama, Qty: qty, Ref: ref, Oleh: u.nama });
}

/* ---------- Autentikasi ---------- */
function hash_(pw, salt) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pw)
    .map(x => ('0' + (x & 0xff).toString(16)).slice(-2)).join('');
}
function regUser_(e, nama, pw, anyDomain) {
  e = String(e || '').trim().toLowerCase(); nama = String(nama || '').trim();
  if (!nama) throw new Error('Nama Wajib Diisi');
  if (anyDomain ? !/^\S+@\S+\.\S+$/.test(e) : !/^[a-z0-9._+-]+@gmail\.com$/.test(e)) throw new Error('Gunakan Alamat Gmail Yang Valid');
  if (String(pw || '').length < 6) throw new Error('Kata Sandi Minimal 6 Karakter');
  const us = rd_('Users');
  if (us.some(x => String(x.Email).toLowerCase() == e)) throw new Error('Email Sudah Terdaftar');
  const salt = id_() + id_(), first = us.length == 0;
  ap_('Users', { Email: e, Nama: nama, Hash: hash_(pw, salt), Salt: salt, Role: first ? 'admin' : 'warehouse', Status: first ? 'Aktif' : 'Menunggu', Dibuat: now_(), Foto: '' });
  if (!first) {
    try {
      const ad = us.filter(x => x.Role == 'admin' && x.Status == 'Aktif').map(x => x.Email);
      if (ad.length) MailApp.sendEmail(ad.join(','), '[YIMS] Pendaftaran Pengguna Baru', nama + ' (' + e + ') menunggu persetujuan di menu Manajemen Pengguna.');
    } catch (x) {}
  }
  return first ? 'Pendaftaran Berhasil. Anda Adalah Admin Pertama, Silakan Masuk' : 'Pendaftaran Berhasil. Mohon Tunggu Persetujuan Admin';
}
function register_(p) { return regUser_(p.email, p.nama, p.pw, false); }
function devNew_(email) {
  const dt = Utilities.getUuid() + Utilities.getUuid();
  ap_('Perangkat', { Hash: hash_(dt, 'dev'), Email: email, Dibuat: now_(), Kadaluarsa: fmt_(Date.now() + 30 * 864e5) });
  return dt;
}
function sessionFor_(u, remember) {
  if (u.Status == 'Menunggu') throw new Error('Akun Anda Masih Menunggu Persetujuan Admin');
  if (u.Status != 'Aktif') throw new Error('Akun Anda Ditolak Atau Nonaktif. Hubungi Admin');
  const t = Utilities.getUuid(), ch = CacheService.getScriptCache();
  ch.put('t_' + t, JSON.stringify({ email: u.Email, nama: u.Nama, role: u.Role, v: ch.get('uv') || '0' }), 21600);
  const o = { token: t, user: { email: u.Email, nama: u.Nama, role: u.Role, foto: u.Foto || '' } };
  if (remember) o.dt = devNew_(u.Email);
  return o;
}
function login_(p) {
  const e = String(p.email || '').trim().toLowerCase();
  const u = rd_('Users').find(x => String(x.Email).toLowerCase() == e);
  if (!u || hash_(String(p.pw || ''), u.Salt) != u.Hash) throw new Error('Email Atau Kata Sandi Salah');
  return sessionFor_(u, p.remember);
}
/* Login satu klik dari "Simpan Info Login" (token perangkat berlaku 30 hari) */
function loginDevice_(p) {
  const h = hash_(String(p.dt || ''), 'dev'), e = String(p.email || '').trim().toLowerCase();
  const d = rd_('Perangkat').find(x => x.Hash == h && String(x.Email).toLowerCase() == e);
  if (!d || String(d.Kadaluarsa) < today_()) throw new Error('Info Login Tersimpan Sudah Kedaluwarsa. Masuk Dengan Kata Sandi');
  const u = rd_('Users').find(x => String(x.Email).toLowerCase() == e);
  if (!u) throw new Error('Akun Tidak Ditemukan');
  return sessionFor_(u, false);
}
function forgetDevice_(p) {
  const h = hash_(String(p.dt || ''), 'dev');
  const d = rd_('Perangkat').find(x => x.Hash == h);
  if (d) del_('Perangkat', d._r);
}
/* Login Google (OAuth 2.0 authorization code). Butuh GOOGLE_CLIENT_ID & GOOGLE_CLIENT_SECRET di Script Properties */
function gcfg_() {
  const p = PropertiesService.getScriptProperties();
  return { id: p.getProperty('GOOGLE_CLIENT_ID') || '', secret: p.getProperty('GOOGLE_CLIENT_SECRET') || '' };
}
function googleStart_() {
  const c = gcfg_();
  if (!c.id || !c.secret) throw new Error('Login Google Belum Dikonfigurasi Oleh Admin');
  const st = Utilities.getUuid();
  CacheService.getScriptCache().put('gs_' + st, '1', 600);
  const q = ['client_id=' + encodeURIComponent(c.id), 'redirect_uri=' + encodeURIComponent(ScriptApp.getService().getUrl()), 'response_type=code', 'scope=' + encodeURIComponent('openid email profile'), 'state=' + st, 'prompt=select_account'];
  return { url: 'https://accounts.google.com/o/oauth2/v2/auth?' + q.join('&') };
}
function googleCb_(prm) {
  if (prm.error) throw new Error('Login Google Dibatalkan');
  const ch = CacheService.getScriptCache();
  if (!prm.state || !ch.get('gs_' + prm.state)) throw new Error('Sesi Login Google Kedaluwarsa. Silakan Coba Lagi');
  ch.remove('gs_' + prm.state);
  const c = gcfg_();
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', { method: 'post', muteHttpExceptions: true, payload: { code: prm.code, client_id: c.id, client_secret: c.secret, redirect_uri: ScriptApp.getService().getUrl(), grant_type: 'authorization_code' } });
  const j = JSON.parse(res.getContentText());
  if (!j.id_token) throw new Error('Login Google Gagal. Periksa Pengaturan Klien OAuth');
  let seg = j.id_token.split('.')[1];
  while (seg.length % 4) seg += '=';
  const pl = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(seg)).getDataAsString());
  if (!pl.email || pl.email_verified === false || pl.aud != c.id) throw new Error('Akun Google Tidak Valid');
  const t = Utilities.getUuid();
  ch.put('gt_' + t, JSON.stringify({ email: String(pl.email).toLowerCase(), nama: pl.name || '' }), 600);
  return t;
}
function googleFinish_(p) {
  const ch = CacheService.getScriptCache(), raw = ch.get('gt_' + p.ticket);
  if (!raw) throw new Error('Sesi Login Google Kedaluwarsa. Silakan Coba Lagi');
  const g = JSON.parse(raw), u = rd_('Users').find(x => String(x.Email).toLowerCase() == g.email);
  if (!u) return { need: 'register', email: g.email, nama: g.nama };  // pengguna baru: cukup isi nama & kata sandi
  ch.remove('gt_' + p.ticket);
  return sessionFor_(u, p.remember);
}
function googleRegister_(p) {
  const ch = CacheService.getScriptCache(), raw = ch.get('gt_' + p.ticket);
  if (!raw) throw new Error('Sesi Login Google Kedaluwarsa. Silakan Coba Lagi');
  const g = JSON.parse(raw), msg = regUser_(g.email, p.nama, p.pw, true);
  ch.remove('gt_' + p.ticket);
  return msg;
}
function me_(p, u) {
  const r = rd_('Users').find(x => x.Email == u.email);
  return { email: u.email, nama: u.nama, role: u.role, foto: r ? (r.Foto || '') : '' };
}
function profilFoto_(p, u) {
  if (!p.foto || !p.foto.data) throw new Error('Foto Tidak Valid');
  const r = rd_('Users').find(x => x.Email == u.email);
  if (!r) throw new Error('Akun Tidak Ditemukan');
  const file = getFolder_('YIMS Foto Profil').createFile(Utilities.newBlob(Utilities.base64Decode(p.foto.data), 'image/jpeg', 'profil_' + id_() + '.jpg'));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  if (r.Foto) { try { DriveApp.getFileById(r.Foto).setTrashed(true); } catch (e) {} }
  up_('Users', r._r, { Foto: file.getId() });
  return { foto: file.getId() };
}
function bumpUv_() { CacheService.getScriptCache().put('uv', String(Date.now()), 21600); }
function auth_(tok) {
  const ch = CacheService.getScriptCache(), c = tok && ch.get('t_' + tok);
  if (!c) throw new Error('AUTH');
  const t = JSON.parse(c), uv = ch.get('uv') || '0';
  if (t.v === uv && t.role) return { email: t.email, nama: t.nama, role: t.role };  // cepat: tanpa baca sheet
  const u = rd_('Users').find(x => x.Email == t.email);
  if (!u || u.Status != 'Aktif') throw new Error('AUTH');
  ch.put('t_' + tok, JSON.stringify({ email: u.Email, nama: u.Nama, role: u.Role, v: uv }), 21600);
  return { email: u.Email, nama: u.Nama, role: u.Role };
}

/* ---------- Pintu Masuk API ---------- */
function api(tok, act, p) {
  try {
    ensure_();
    const P = PRE_[act];  // aksi sebelum login
    if (P) {
      const lk = LockService.getScriptLock();
      if (P[1]) lk.waitLock(25000);
      try { return { ok: true, d: P[0](p || {}) }; } finally { if (P[1]) lk.releaseLock(); }
    }
    const u = auth_(tok), A = ACT_[act];
    if (!A) throw new Error('Aksi Tidak Dikenal');
    if (A[1] == 'a' && u.role != 'admin') throw new Error('Akses Ditolak. Fitur Ini Khusus Admin');
    const lock = LockService.getScriptLock();
    if (A[2]) lock.waitLock(25000);
    try { return { ok: true, d: A[0](p || {}, u) }; } finally { if (A[2]) lock.releaseLock(); }
  } catch (e) { return { ok: false, err: String(e.message || e).replace(/^Exception: /, '') }; }
}

/* ---------- Produk & Stok ---------- */
function produk_() {
  const st = rd_('Stok');
  return rd_('Produk').map(p => {
    const s = st.find(x => String(x.SKU) == String(p.SKU) && N_(x.Qty) > 0) || st.find(x => String(x.SKU) == String(p.SKU)) || {};
    return { sku: String(p.SKU), nama: p.Nama, unit: p.Unit, zona: s.Zona || '', bin: s.Bin || '' };
  });
}
function prodUp_(sku, nama, unit, min) {
  const r = rd_('Produk').find(x => String(x.SKU) == String(sku));
  if (!r) ap_('Produk', { SKU: sku, Nama: nama, Unit: unit, Min: (min === undefined || min === '') ? 5 : min });
  else {
    const o = {};
    if (nama) o.Nama = nama; if (unit) o.Unit = unit; if (min !== undefined && min !== '') o.Min = min;
    up_('Produk', r._r, o);
  }
}
function stokAdd_(sku, nama, unit, q, zona, bin, exp) {
  const S = v => String(v == null ? '' : v).trim();
  const r = rd_('Stok').find(x => S(x.SKU) == S(sku) && S(x.Zona) == S(zona) && S(x.Bin) == S(bin) && S(x.Exp) == S(exp));
  if (r) up_('Stok', r._r, { Qty: N_(r.Qty) + q });
  else ap_('Stok', { ID: id_(), SKU: sku, Nama: nama, Unit: unit, Qty: q, Zona: zona, Bin: bin, Exp: exp });
}
function stokKurang_(sku, nama, q, zona, bin) {
  const rows = rd_('Stok').filter(x => N_(x.Qty) > 0 &&
    (sku ? String(x.SKU) == String(sku) : String(x.Nama).toLowerCase() == String(nama).toLowerCase()));
  const m = x => (zona && x.Zona == zona && x.Bin == bin) ? 0 : 1;
  rows.sort((a, b) => m(a) - m(b) || String(a.Exp || '9999').localeCompare(String(b.Exp || '9999')));
  let s = q, k = sku;
  rows.forEach(x => {
    if (s <= 0) return;
    const t = Math.min(s, N_(x.Qty));
    up_('Stok', x._r, { Qty: N_(x.Qty) - t }); s -= t; k = k || x.SKU;
  });
  return { n: q - s, sku: k };
}
function masukSave_(p, u) {
  const rows = p.rows || [];
  if (!rows.length) throw new Error('Tidak Ada Data');
  const PM = {};
  rd_('Produk').forEach(x => PM[String(x.SKU)] = x);
  rows.forEach(r => {
    if (!r.sku || N_(r.qty) <= 0) throw new Error('Kode SKU Dan Qty Wajib Diisi (Qty Lebih Dari 0)');
    const pm = PM[String(r.sku).trim()] || {};
    if (!(r.nama || pm.Nama) || !(r.unit || pm.Unit)) throw new Error('SKU ' + r.sku + ' Belum Terdaftar. Isi Nama Barang Dan Unit');
  });
  const lg = !!p.langsung && u.role == 'admin';
  if (!lg) rows.forEach(r => { if (!String(r.zona || '').trim() || !String(r.bin || '').trim()) throw new Error('Zona Dan Lokasi Bin Wajib Diisi (SKU ' + r.sku + ')'); });  // true = Input Cepat (stok langsung masuk); false = Barang Masuk (menunggu konfirmasi admin)
  rows.forEach(r => {
    const sku = String(r.sku).trim(), q = N_(r.qty), pm = PM[sku] || {};
    const nama = r.nama || pm.Nama, unit = r.unit || pm.Unit;
    PM[sku] = { Nama: nama, Unit: unit };
    if (lg) {
      prodUp_(sku, nama, unit);
      stokAdd_(sku, nama, unit, q, r.zona || '', r.bin || '', r.exp || '');
      log_('IN', sku, nama, q, 'Masuk dari ' + (r.supplier || '-'), u);
    }
    ap_('Masuk', { ID: id_(), Tanggal: r.tanggal || today_(), Supplier: r.supplier || '', Driver: r.driver || '', SKU: sku, Nama: nama, Unit: unit, Qty: q, Exp: r.exp || '', Zona: r.zona || '', Bin: r.bin || '', Oleh: u.nama, Status: lg ? 'Diterima' : 'Menunggu', TerimaOleh: lg ? u.nama : '', TerimaWaktu: lg ? now_() : '' });
  });
  return rows.length;
}
function masukConfirm_(p, u) {
  const ids = new Set(p.ids || []);
  let n = 0;
  rd_('Masuk').filter(x => ids.has(x.ID) && x.Status == 'Menunggu').forEach(x => {
    const q = N_(x.Qty);
    prodUp_(x.SKU, x.Nama, x.Unit);
    stokAdd_(x.SKU, x.Nama, x.Unit, q, x.Zona || '', x.Bin || '', x.Exp || '');
    log_('IN', x.SKU, x.Nama, q, 'Masuk dari ' + (x.Supplier || '-') + ' (Dikonfirmasi)', u);
    up_('Masuk', x._r, { Status: 'Diterima', TerimaOleh: u.nama, TerimaWaktu: now_() });
    n++;
  });
  if (!n) throw new Error('Tidak Ada Barang Menunggu Yang Dipilih');
  return { n: n };
}
function masukDel_(p) {
  const ids = new Set(p.ids || []);
  rd_('Masuk').filter(x => ids.has(x.ID) && x.Status == 'Menunggu').sort((a, b) => b._r - a._r).forEach(x => del_('Masuk', x._r));
}
function masukList_() {
  return rd_('Masuk').reverse().slice(0, 500).map(x => ({ id: x.ID, tgl: x.Tanggal, sup: x.Supplier, drv: x.Driver, sku: String(x.SKU), nama: x.Nama, unit: x.Unit, qty: N_(x.Qty), exp: x.Exp, zona: x.Zona, bin: x.Bin, oleh: x.Oleh, st: x.Status || 'Diterima', to: x.TerimaOleh || '', tw: x.TerimaWaktu || '' }));
}
function stokList_() {
  const lim = fmt_(Date.now() + 30 * 864e5), a30 = fmt_(Date.now() - 30 * 864e5), a90 = fmt_(Date.now() - 90 * 864e5), td = today_();
  const st = rd_('Stok'), pr = rd_('Produk'), rw = rd_('Riwayat').filter(x => x.Tipe == 'OUT');
  const P = {}, tot = {}, last = {}, o90 = {}, nm = {};
  pr.forEach(p => P[String(p.SKU)] = { n: p.Nama, u: p.Unit, m: p.Min === '' ? 5 : N_(p.Min), k: p.Kategori || '' });
  st.forEach(x => { const k = String(x.SKU); tot[k] = (tot[k] || 0) + N_(x.Qty); });
  rw.forEach(x => {
    const k = String(x.SKU), d = String(x.Waktu).slice(0, 10);
    if (!last[k] || d > last[k]) last[k] = d;
    if (d >= a90) o90[k] = (o90[k] || 0) + N_(x.Qty);
    nm[k] = x.Nama;
  });
  const topK = Object.keys(o90).sort((a, b) => o90[b] - o90[a]).slice(0, 10), top = new Set(topK);
  const rows = st.map(x => {
    const k = String(x.SKU), m = STOK_MIN_, t = tot[k] || 0, q = N_(x.Qty), exp = String(x.Exp || ''), f = [];
    if (top.has(k)) f.push('top');
    if (t <= 0) f.push('habis'); else { if (t < m) f.push('menipis'); if (!last[k] || last[k] < a30) f.push('jarang'); }
    if (exp && q > 0 && exp <= lim) f.push('exp');
    let s = 'Aman';
    if (exp && exp < td) s = 'Expired'; else if (q <= 0) s = 'Habis'; else if (exp && exp <= lim) s = 'Mendekati Exp'; else if (t < m) s = 'Menipis';
    return { id: x.ID, sku: k, nama: x.Nama, unit: x.Unit, qty: q, zona: x.Zona, bin: x.Bin, exp: exp, min: m, st: s, f: f, kat: (P[k] || {}).k || '' };
  });
  const ada = new Set(st.map(x => String(x.SKU)));
  pr.forEach(p => {
    const k = String(p.SKU);
    if (!ada.has(k)) rows.push({ id: '', sku: k, nama: p.Nama, unit: p.Unit, qty: 0, zona: '', bin: '', exp: '', min: P[k].m, st: 'Habis', f: ['habis'].concat(top.has(k) ? ['top'] : []), kat: P[k].k });
  });
  return { rows: rows, top: topK.slice(0, 3).map(k => (P[k] || {}).n || nm[k]) };
}
function stokHist_(p) {
  return rd_('Riwayat').filter(x => p.sku ? String(x.SKU) == String(p.sku) : x.Nama == p.nama)
    .reverse().slice(0, 200).map(x => ({ w: x.Waktu, t: x.Tipe, q: N_(x.Qty), ref: x.Ref, by: x.Oleh }));
}
function stokUpdate_(p, u) {
  const r = rd_('Stok').find(x => x.ID == p.id);
  if (!r) throw new Error('Data Stok Tidak Ditemukan');
  const q = N_(p.qty), d = q - N_(r.Qty);
  up_('Stok', r._r, { Nama: p.nama, Unit: p.unit, Qty: q, Zona: p.zona, Bin: p.bin, Exp: p.exp });
  prodUp_(r.SKU, p.nama, p.unit, p.min);
  if (d) log_('ADJ', r.SKU, p.nama, d, 'Koreksi Manual', u);
}
function stokDel_(p, u) {
  const r = rd_('Stok').find(x => x.ID == p.id);
  if (!r) throw new Error('Data Stok Tidak Ditemukan');
  if (N_(r.Qty)) log_('ADJ', r.SKU, r.Nama, -N_(r.Qty), 'Hapus Data Stok', u);
  del_('Stok', r._r);
}

/* ---------- Picking & Checker ---------- */
function stokMap_() {
  const k = {}, n = {}, lk = {}, ln = {};
  rd_('Stok').forEach(x => {
    const q = N_(x.Qty), a = String(x.SKU), nm = String(x.Nama).toLowerCase();
    k[a] = (k[a] || 0) + q; n[nm] = (n[nm] || 0) + q;
    if (q > 0) { const l = { id: x.ID, z: x.Zona, b: x.Bin, q: q, e: x.Exp }; (lk[a] = lk[a] || []).push(l); (ln[nm] = ln[nm] || []).push(l); }
  });
  return { k: k, n: n, lk: lk, ln: ln };
}
function stokOf_(S, x) { return (x.SKU !== '' && x.SKU != null) ? (S.k[String(x.SKU)] || 0) : (S.n[String(x.Nama).toLowerCase()] || 0); }
function locOf_(S, x) {  // lokasi stok (zona/bin) diurutkan FEFO, maks. 4
  const a = (x.SKU !== '' && x.SKU != null) ? (S.lk[String(x.SKU)] || []) : (S.ln[String(x.Nama).toLowerCase()] || []);
  return a.slice().sort((p, q) => String(p.e || '9999').localeCompare(String(q.e || '9999'))).slice(0, 8);
}
function pickList_() {
  const m = {}, S = stokMap_();
  rd_('PickItem').forEach(x => (m[x.PickID] = m[x.PickID] || []).push({ id: x.ID, sku: String(x.SKU), nama: x.Nama, unit: x.Unit, qo: N_(x.QtyOrder), qp: N_(x.QtyPick), qc: x.QtyCek === '' ? '' : N_(x.QtyCek), cs: x.CekStatus, ok: x.PickOk == 'Ok', stok: stokOf_(S, x), loc: locOf_(S, x), al: alParse_(x.Alokasi) }));
  return rd_('Picking').map(x => ({ id: x.ID, toko: tk_(x.Toko), no: String(x.NoTransfer), tgl: x.Tanggal, dibuat: String(x.Dibuat).slice(0, 10), st: x.Status, sel: x.Selesai, items: m[x.ID] || [] })).reverse();
}
function pickSave_(p, u) {
  const L = p.list || [p], byN = {};
  rd_('Produk').forEach(x => byN[String(x.Nama).toLowerCase()] = String(x.SKU));
  L.forEach(q => {
    q.toko = tk_(q.toko);
    if (!String(q.toko || '').trim()) throw new Error('Nama Toko Wajib Diisi');
    let id = q.id;
    if (!id) { id = id_(); ap_('Picking', { ID: id, Toko: q.toko, NoTransfer: q.no, Tanggal: q.tgl || today_(), Status: 'Menunggu', Dibuat: now_(), Oleh: u.nama }); }
    else {
      const r = rd_('Picking').find(x => x.ID == id);
      if (!r) throw new Error('Data Picking Tidak Ditemukan');
      up_('Picking', r._r, { Toko: q.toko, NoTransfer: q.no, Tanggal: q.tgl });
    }
    const ex = rd_('PickItem').filter(x => x.PickID == id), old = {};
    ex.forEach(x => old[x.ID] = x);
    ex.sort((a, b) => b._r - a._r).forEach(x => del_('PickItem', x._r));
    q.items.forEach(i => {
      const o = old[i.id] || {};
      ap_('PickItem', { ID: i.id || id_(), PickID: id, SKU: i.sku || byN[String(i.nama).toLowerCase()] || '', Nama: i.nama, Unit: i.unit, QtyOrder: N_(i.qo), QtyPick: o.QtyPick || 0, QtyCek: o.QtyCek === undefined ? '' : o.QtyCek, CekStatus: o.CekStatus || '', PickOk: o.PickOk || '', Alokasi: o.Alokasi || '', PickOleh: o.PickOleh || '', PickWaktu: o.PickWaktu || '', CekOleh: o.CekOleh || '', CekWaktu: o.CekWaktu || '' });
    });
  });
  return L.length;
}
function pickDel_(p) {
  const ids = new Set(p.ids || [p.id]);
  rd_('PickItem').filter(x => ids.has(x.PickID)).sort((a, b) => b._r - a._r).forEach(x => del_('PickItem', x._r));
  rd_('Picking').filter(x => ids.has(x.ID)).sort((a, b) => b._r - a._r).forEach(x => del_('Picking', x._r));
}
function pickItemDel_(p) {
  const s = new Set(p.ids || []);
  rd_('PickItem').filter(x => s.has(x.ID) && !x.CekStatus).sort((a, b) => b._r - a._r).forEach(x => del_('PickItem', x._r));
}
function pickQty_(p) {
  const it = rd_('PickItem').find(x => x.ID == p.id);
  if (!it) throw new Error('Barang Tidak Ditemukan');
  const q = Math.max(0, N_(p.qty));
  if (q != N_(it.QtyPick)) up_('PickItem', it._r, { QtyPick: q, PickOk: '', Alokasi: '', PickOleh: '', PickWaktu: '' });
}
function chkList_() { return pickList_().filter(x => x.st != 'Menunggu'); }
const FEFO_ = (a, b) => String(a.Exp || '9999').localeCompare(String(b.Exp || '9999'));
function alParse_(s) { try { const a = JSON.parse(s || '[]'); return Array.isArray(a) ? a : []; } catch (e) { return []; } }
const sameItem_ = (it, x) => it.SKU ? String(x.SKU) == String(it.SKU) : String(x.Nama).toLowerCase() == String(it.Nama).toLowerCase();
/* Alokasi otomatis FEFO (bin dengan Exp terdekat lebih dulu) */
function allocAuto_(it, q, stokRows) {
  let s = q; const out = [];
  stokRows.filter(x => N_(x.Qty) > 0 && sameItem_(it, x)).sort(FEFO_).forEach(x => {
    if (s <= 0) return;
    const t = Math.min(s, N_(x.Qty));
    out.push({ stokId: x.ID, bin: x.Bin, qty: t }); s -= t;
  });
  if (s > 0) throw new Error('Stok Tidak Cukup Untuk Alokasi: ' + it.Nama);
  return out;
}
/* Validasi alokasi per bin: tiap bin <= stok bin, total = Qty Pick */
function allocCheck_(it, q, alloc, st) {
  if (q <= 0) return [];
  if (!alloc || !alloc.length) return allocAuto_(it, q, Object.keys(st).map(k => st[k]));
  let tot = 0; const out = [], seen = {};
  alloc.forEach(a => {
    const qq = N_(a.qty), s = st[String(a.stokId)];
    if (qq <= 0) return;
    if (!s || !sameItem_(it, s)) throw new Error('Bin Tidak Valid Untuk ' + it.Nama);
    if (seen[s.ID]) throw new Error('Bin ' + s.Bin + ' Terduplikasi Untuk ' + it.Nama);
    if (qq > N_(s.Qty) + 1e-9) throw new Error('Qty Dari Bin ' + s.Bin + ' (' + qq + ') Melebihi Stok (' + N_(s.Qty) + ') Untuk ' + it.Nama);
    seen[s.ID] = 1; tot += qq; out.push({ stokId: s.ID, bin: s.Bin, qty: qq });
  });
  if (Math.abs(tot - q) > 1e-9) throw new Error('Total Alokasi Bin (' + tot + ') Harus Sama Dengan Qty Pick (' + q + ') Untuk ' + it.Nama);
  return out;
}
/* Tulis Qty beberapa baris Stok sekaligus (satu setValues). dirty = { stokId: qtyBaru } */
function stokBatchQty_(dirty) {
  if (!Object.keys(dirty).length) return;
  const sh = SS_.getSheetByName('Stok'), n = sh.getLastRow() - 1;
  if (n < 1) return;
  const idc = SH.Stok.indexOf('ID') + 1, qc = SH.Stok.indexOf('Qty') + 1;
  const idv = sh.getRange(2, idc, n, 1).getValues(), qv = sh.getRange(2, qc, n, 1).getValues();
  idv.forEach((r, i) => { const k = String(r[0]); if (dirty[k] !== undefined) qv[i][0] = dirty[k]; });
  sh.getRange(2, qc, n, 1).setValues(qv);
  delete MEM_['Stok'];
}
function pickFinish_(p, u) {
  const r = rd_('Picking').find(x => x.ID == p.id);
  if (!r) throw new Error('Data Picking Tidak Ditemukan');
  const its = rd_('PickItem').filter(x => x.PickID == p.id), P = {}, st = {};
  (p.items || []).forEach(a => P[a.id] = a);
  rd_('Stok').forEach(x => st[String(x.ID)] = x);
  const prep = its.map(it => {
    const a = P[it.ID], q = a ? N_(a.qty) : N_(it.QtyPick);
    let al = [];
    if (q > 0) {
      if (a) al = allocCheck_(it, q, a.alloc, st);  // wajib valid
      else { const old = alParse_(it.Alokasi); try { al = old.length ? old : allocCheck_(it, q, null, st); } catch (e) { al = []; } }
    }
    return { it: it, q: q, al: al };
  });
  prep.forEach(o => up_('PickItem', o.it._r, { QtyPick: o.q, Alokasi: o.al.length ? JSON.stringify(o.al) : '' }));
  up_('Picking', r._r, { Status: 'Selesai', Selesai: now_(), SelesaiOleh: u.nama });
}
function pickOk_(p, u) {
  const its = {};
  rd_('PickItem').forEach(x => its[x.ID] = x);
  if (!p.ok) {
    (p.ids || []).forEach(id => { if (its[id]) up_('PickItem', its[id]._r, { PickOk: '', PickOleh: '', PickWaktu: '' }); });
    return { n: 0, blok: 0 };
  }
  const st = {};
  rd_('Stok').forEach(x => st[String(x.ID)] = x);
  const S = stokMap_();
  const list = p.items || (p.ids || []).map(id => its[id] ? { id: id, qty: N_(its[id].QtyPick) } : null).filter(Boolean);
  let blok = 0; const prep = [];
  list.forEach(r => {
    const it = its[r.id];
    if (!it) return;
    if (stokOf_(S, it) < N_(it.QtyOrder)) { blok++; return; }
    const q = N_(r.qty);
    if (q <= 0) throw new Error('Qty Pick Harus Lebih Dari 0: ' + it.Nama);
    prep.push({ it: it, q: q, al: allocCheck_(it, q, r.alloc, st) });  // validasi semua dulu, baru tulis
  });
  if (blok && !prep.length) throw new Error('Stok Sistem Kurang. Barang Tidak Dapat Dikonfirmasi');
  prep.forEach(o => up_('PickItem', o.it._r, { QtyPick: o.q, PickOk: 'Ok', Alokasi: JSON.stringify(o.al), PickOleh: u.nama, PickWaktu: now_() }));
  return { n: prep.length, blok: blok };
}
/* Checker: kurangi stok TEPAT per bin sesuai Alokasi picker; sisa (jika Qty Dicek > alokasi) memakai FEFO */
function chkApply_(list, pk, u) {
  const rows = rd_('Stok'), stk = {}, dirty = {};
  rows.forEach(x => stk[String(x.ID)] = x);
  let kurang = 0;
  list.forEach(o => {
    const it = o.it, q = o.q;
    let s = q, sku = it.SKU;
    const take = (x, t) => {
      x.Qty = N_(x.Qty) - t; dirty[String(x.ID)] = x.Qty; s -= t; sku = sku || x.SKU;
      log_('OUT', x.SKU || sku, it.Nama, t, tk_(pk.Toko) + ' (' + pk.NoTransfer + ') | Zona ' + (x.Zona || '-') + ' • Bin ' + (x.Bin || '-'), u);
    };
    if (q > 0) {
      alParse_(it.Alokasi).forEach(a => {
        const x = stk[String(a.stokId)];
        if (!x || s <= 0) return;
        const t = Math.min(s, N_(a.qty), N_(x.Qty));
        if (t > 0) take(x, t);
      });
      if (s > 0) rows.filter(x => N_(x.Qty) > 0 && sameItem_(it, x)).sort(FEFO_).forEach(x => {
        if (s <= 0) return;
        const t = Math.min(s, N_(x.Qty));
        if (t > 0) take(x, t);
      });
    }
    kurang += s;
    up_('PickItem', it._r, { QtyCek: q, CekStatus: q == N_(it.QtyOrder) ? 'Sesuai' : 'Selisih', SKU: sku || it.SKU, CekOleh: u.nama, CekWaktu: now_() });
  });
  stokBatchQty_(dirty);
  return { kurang: kurang };
}
function chkItem_(p, u) {
  const it = rd_('PickItem').find(x => x.ID == p.id);
  if (!it) throw new Error('Barang Tidak Ditemukan');
  if (it.CekStatus) throw new Error('Barang Sudah Dikonfirmasi');
  const pk = rd_('Picking').find(x => x.ID == it.PickID);
  if (!pk || pk.Status != 'Selesai') throw new Error('Toko Belum Selesai Picking Atau Sudah Selesai Dicek');
  if (p.qty === '' || p.qty == null || N_(p.qty) < 0) throw new Error('Qty Dicek Tidak Valid');
  return { kurang: chkApply_([{ it: it, q: N_(p.qty) }], pk, u).kurang };
}
function chkBatch_(p, u) {
  const M = {};
  rd_('PickItem').forEach(x => M[x.ID] = x);
  const todo = (p.items || []).map(r => ({ r: r, it: M[r.id] })).filter(o => o.it && !o.it.CekStatus);
  if (!todo.length) throw new Error('Tidak Ada Barang Yang Dapat Dikonfirmasi');
  const pk = rd_('Picking').find(x => x.ID == todo[0].it.PickID);
  if (!pk || pk.Status != 'Selesai') throw new Error('Toko Belum Selesai Picking Atau Sudah Selesai Dicek');
  todo.forEach(o => { if (o.r.qty === '' || o.r.qty == null || N_(o.r.qty) < 0) throw new Error('Qty Dicek Tidak Valid: ' + o.it.Nama); });
  const res = chkApply_(todo.map(o => ({ it: o.it, q: N_(o.r.qty) })), pk, u);
  return { n: todo.length, kurang: res.kurang };
}
function chkFinish_(p, u) {
  const its = rd_('PickItem').filter(x => x.PickID == p.id);
  if (its.some(x => !x.CekStatus)) throw new Error('Masih Ada Barang Yang Belum Dikonfirmasi');
  const r = rd_('Picking').find(x => x.ID == p.id);
  up_('Picking', r._r, { Status: 'Selesai Dicek', CekOleh: u.nama, CekWaktu: now_() });
}

/* ---------- Stok Opname (Sesi / Batch) ---------- */
const BKEY_ = (id, bid) => String(bid || '') + '|' + String(id);
function bOpen_(bid) {
  if (!bid) return;
  const b = rd_('OpnameBatch').find(x => x.ID == bid);
  if (!b) throw new Error('Sesi Opname Tidak Ditemukan');
  if (b.Status == 'Ditutup') throw new Error('Sesi Opname Sudah Ditutup. Buka Kembali Untuk Mengubah');
}
function opList_() {
  const stk = {};
  rd_('Stok').forEach(x => stk[String(x.ID)] = x);
  const man = {}, items = [];
  const mk = (s, c, bid) => ({
    k: BKEY_(s.ID, bid), id: s.ID, bid: bid || '', sku: String(s.SKU), nama: s.Nama, unit: s.Unit, zona: s.Zona, bin: s.Bin, exp: s.Exp, sis: N_(s.Qty),
    akt: (c && c.Aktual !== '' && c.Aktual != null) ? N_(c.Aktual) : '', alasan: c ? c.Alasan : '', waktu: c ? c.Waktu : '', oleh: c ? c.Oleh : '',
    ver: !!(c && c.Status == 'Verified'), adj: !!(c && c.Status == 'Adjusted'), vo: c ? c.VerOleh : '', vw: c ? c.VerWaktu : ''
  });
  rd_('Opname').forEach(c => {
    if (!c.BatchID) man[String(c.StokID)] = c;
    else { const s = stk[String(c.StokID)]; if (s) items.push(mk(s, c, c.BatchID)); }
  });
  Object.keys(stk).forEach(id => items.push(mk(stk[id], man[id], '')));
  const batches = rd_('OpnameBatch').map(b => ({ id: b.ID, judul: b.Judul, jenis: b.Jenis, waktu: b.Waktu, oleh: b.Oleh, st: b.Status || 'Buka' })).reverse();
  return { items: items, batches: batches };
}
function opUpsert_(ocs, id, bid, q, alasan, u) {
  const r = ocs.find(x => String(x.StokID) == String(id) && String(x.BatchID || '') == String(bid || ''));
  const o = { StokID: id, BatchID: bid || '', Aktual: q, Alasan: alasan || '', Waktu: now_(), Oleh: u.nama, Status: '', VerOleh: '', VerWaktu: '' };
  if (r) up_('Opname', r._r, o); else ap_('Opname', o);
}
function opSet_(p, u) {
  bOpen_(p.bid);
  const s = rd_('Stok').find(x => x.ID == p.id);
  if (!s) throw new Error('Data Stok Tidak Ditemukan');
  if (p.qty === '' || p.qty == null || isNaN(parseFloat(p.qty)) || N_(p.qty) < 0) throw new Error('Isi Stok Aktual (Angka 0 Atau Lebih)');
  const q = N_(p.qty);
  if (q != N_(s.Qty) && !String(p.alasan || '').trim()) throw new Error('Alasan Selisih Wajib Diisi');
  opUpsert_(rd_('Opname'), s.ID, p.bid, q, p.alasan, u);
}
function opClear_(p) {
  bOpen_(p.bid);
  const r = rd_('Opname').find(x => String(x.StokID) == String(p.id) && String(x.BatchID || '') == String(p.bid || ''));
  if (!r) return;
  if (p.bid) up_('Opname', r._r, { Aktual: '', Alasan: '', Waktu: '', Oleh: '', Status: '', VerOleh: '', VerWaktu: '' });
  else del_('Opname', r._r);
}
function opAdjust_(p, u) {
  const its = p.items || [], oc = {}, st = {}, bt = {};
  rd_('Opname').forEach(x => oc[BKEY_(x.StokID, x.BatchID)] = x);
  rd_('Stok').forEach(x => st[String(x.ID)] = x);
  rd_('OpnameBatch').forEach(x => bt[x.ID] = x);
  its.forEach(i => { if (i.bid && bt[i.bid] && bt[i.bid].Status == 'Ditutup') throw new Error('Sesi "' + bt[i.bid].Judul + '" Sudah Ditutup'); });
  const has = c => c && c.Aktual !== '' && c.Aktual != null;
  its.forEach(i => {
    const c = oc[BKEY_(i.id, i.bid)], s = st[String(i.id)];
    if (has(c) && s && N_(c.Aktual) != N_(s.Qty) && !String(c.Alasan || '').trim()) throw new Error('Alasan Selisih Wajib Diisi: ' + s.Nama);
  });
  const del = []; let n = 0;
  its.forEach(i => {
    const c = oc[BKEY_(i.id, i.bid)], s = st[String(i.id)];
    if (!has(c) || !s) return;
    const lama = N_(s.Qty), baru = N_(c.Aktual), d = baru - lama;
    if (d === 0) return;
    const judul = i.bid && bt[i.bid] ? bt[i.bid].Judul : 'Manual';
    up_('Stok', s._r, { Qty: baru }); s.Qty = baru;
    ap_('OpnameLog', { ID: id_(), Waktu: now_(), Oleh: u.nama, SKU: s.SKU, Nama: s.Nama, Zona: s.Zona, Bin: s.Bin, QtyLama: lama, QtyBaru: baru, Selisih: d, Alasan: c.Alasan, Batch: judul });
    log_('ADJ', s.SKU, s.Nama, d, 'Opname ' + judul + ': ' + c.Alasan, u);
    if (i.bid) up_('Opname', c._r, { Status: 'Adjusted' }); else del.push(c._r);
    n++;
  });
  del.sort((a, b) => b - a).forEach(r => del_('Opname', r));
  return { n: n };
}
function opVerify_(p, u) {
  const its = p.items || [], oc = {}, st = {}, bt = {};
  rd_('Opname').forEach(x => oc[BKEY_(x.StokID, x.BatchID)] = x);
  rd_('Stok').forEach(x => st[String(x.ID)] = x);
  rd_('OpnameBatch').forEach(x => bt[x.ID] = x);
  its.forEach(i => { if (i.bid && bt[i.bid] && bt[i.bid].Status == 'Ditutup') throw new Error('Sesi "' + bt[i.bid].Judul + '" Sudah Ditutup'); });
  let n = 0;
  its.forEach(i => {
    const c = oc[BKEY_(i.id, i.bid)], s = st[String(i.id)];
    if (!c || !s || c.Aktual === '' || c.Aktual == null || N_(c.Aktual) != N_(s.Qty)) return;
    up_('Opname', c._r, { Status: 'Verified', VerOleh: u.nama, VerWaktu: now_() });
    ap_('OpnameLog', { ID: id_(), Waktu: c.Waktu || now_(), Oleh: c.Oleh || u.nama, SKU: s.SKU, Nama: s.Nama, Zona: s.Zona, Bin: s.Bin, QtyLama: N_(s.Qty), QtyBaru: N_(c.Aktual), Selisih: 0, Alasan: 'Klop (Diverifikasi ' + u.nama + ')', Batch: i.bid && bt[i.bid] ? bt[i.bid].Judul : 'Manual' });
    n++;
  });
  return { n: n };
}
function opImport_(p, u) {
  const judul = String(p.judul || '').trim();
  if (!judul) throw new Error('Judul Stok Opname Wajib Diisi');
  const st = rd_('Stok'), gagal = [], ok = [], seen = {};
  const S = v => String(v == null ? '' : v).trim().toLowerCase();
  (p.rows || []).forEach((r, i) => {
    const b = 'Baris ' + (i + 2) + ' (' + r.sku + '): ';
    const m = st.filter(x => S(x.SKU) == S(r.sku) && (!S(r.zona) || S(x.Zona) == S(r.zona)) && (!S(r.bin) || S(x.Bin) == S(r.bin)) && (!S(r.exp) || S(x.Exp) == S(r.exp)));
    if (!m.length) { gagal.push(b + 'SKU/Lokasi Tidak Ditemukan Di Stok'); return; }
    if (m.length > 1) { gagal.push(b + 'Ada Beberapa Lokasi/Batch. Isi Zona, Lokasi Bin, Dan Expired Date'); return; }
    const s = m[0], hasQ = !(r.qty === '' || r.qty == null);
    if (hasQ && (isNaN(parseFloat(r.qty)) || N_(r.qty) < 0)) { gagal.push(b + 'Stok Aktual Tidak Valid'); return; }
    if (seen[s.ID]) { gagal.push(b + 'Baris Ganda Untuk Barang Yang Sama'); return; }
    if (hasQ && N_(r.qty) != N_(s.Qty) && !S(r.alasan)) { gagal.push(b + 'Alasan Selisih Kosong'); return; }
    seen[s.ID] = 1; ok.push({ s: s, hasQ: hasQ, q: N_(r.qty), alasan: r.alasan });
  });
  if (!ok.length) return { n: 0, gagal: gagal, batchId: '' };
  const bid = id_(), final = judul + ' \u2014 ' + Utilities.formatDate(new Date(), TZ_, 'dd/MM/yyyy HH:mm');
  ap_('OpnameBatch', { ID: bid, Judul: final, Jenis: p.jenis || 'Lainnya', Waktu: now_(), Oleh: u.nama, Status: 'Buka' });
  apMany_('Opname', ok.map(o => ({ StokID: o.s.ID, BatchID: bid, Aktual: o.hasQ ? o.q : '', Alasan: o.alasan || '', Waktu: o.hasQ ? now_() : '', Oleh: o.hasQ ? u.nama : '', Status: '', VerOleh: '', VerWaktu: '' })));
  return { n: ok.length, gagal: gagal, batchId: bid };
}
function opFill_(p, u) {
  const bid = p.bid || '';
  bOpen_(bid);
  const stk = rd_('Stok'), ocs = rd_('Opname'), S = v => String(v == null ? '' : v).trim().toLowerCase();
  let pool = stk;
  if (bid) { const ids = new Set(ocs.filter(x => x.BatchID == bid).map(x => String(x.StokID))); pool = stk.filter(x => ids.has(String(x.ID))); }
  const gagal = [], seen = {};
  let n = 0, skip = 0;
  (p.rows || []).forEach((r, i) => {
    const b = 'Baris ' + (i + 2) + ' (' + r.sku + '): ', rb = S(r.batch);
    if (rb && rb != 'manual' && rb != S(bid)) { gagal.push(b + 'Batch ID Tidak Sama Dengan Sesi Ini'); return; }
    if (r.qty === '' || r.qty == null) { skip++; return; }
    if (isNaN(parseFloat(r.qty)) || N_(r.qty) < 0) { gagal.push(b + 'Qty Aktual Tidak Valid'); return; }
    const m = pool.filter(x => S(x.SKU) == S(r.sku) && (!S(r.zona) || S(x.Zona) == S(r.zona)) && (!S(r.bin) || S(x.Bin) == S(r.bin)) && (!S(r.exp) || S(x.Exp) == S(r.exp)));
    if (!m.length) { gagal.push(b + 'Tidak Ditemukan Di Sesi Ini'); return; }
    if (m.length > 1) { gagal.push(b + 'Ada Beberapa Lokasi/Batch. Isi Zona, Lokasi Bin, Dan Expired Date'); return; }
    const s = m[0], q = N_(r.qty);
    if (seen[s.ID]) { gagal.push(b + 'Baris Ganda Untuk Barang Yang Sama'); return; }
    if (q != N_(s.Qty) && !S(r.alasan)) { gagal.push(b + 'Catatan Wajib Diisi Karena Ada Selisih'); return; }
    opUpsert_(ocs, s.ID, bid, q, r.alasan, u); seen[s.ID] = 1; n++;
  });
  return { n: n, skip: skip, gagal: gagal };
}
function opBatchSet_(p) {
  const b = rd_('OpnameBatch').find(x => x.ID == p.id);
  if (!b) throw new Error('Sesi Opname Tidak Ditemukan');
  up_('OpnameBatch', b._r, { Status: p.status == 'Ditutup' ? 'Ditutup' : 'Buka' });
}
function opBatchDel_(p) {
  rd_('Opname').filter(x => x.BatchID == p.id).sort((a, b) => b._r - a._r).forEach(x => del_('Opname', x._r));
  const b = rd_('OpnameBatch').find(x => x.ID == p.id);
  if (b) del_('OpnameBatch', b._r);
}

/* ---------- Scrap ---------- */
const SPEND_ = 'Menunggu Keputusan';
function getFolder_(nama) {
  const it = DriveApp.getFoldersByName(nama);
  return it.hasNext() ? it.next() : DriveApp.createFolder(nama);
}
function foto_(f, id) {
  if (!f || !f.data) return '';
  const file = getFolder_('YIMS Foto Scrap').createFile(Utilities.newBlob(Utilities.base64Decode(f.data), f.mime || 'image/jpeg', 'scrap_' + id + '.jpg'));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return file.getId();
}
function scNorm_(st) { return (!st || st == 'Menunggu Konfirmasi') ? SPEND_ : st == 'Pemusnahan Selesai' ? 'Dimusnahkan' : st; }
function scrapList_() {
  return rd_('Scrap').reverse().map(x => ({ id: x.ID, tgl: x.Tanggal, sku: String(x.SKU), nama: x.Nama, unit: x.Unit, qty: N_(x.Qty), zona: x.Zona, bin: x.Bin, ket: x.Keterangan, foto: x.Foto, st: scNorm_(x.Status), oleh: x.Oleh, po: x.PutusOleh || '', pw: x.PutusWaktu || '', pc: x.PutusCatatan || '', sid: x.StokID || '', fn: x.FileName || '', fu: x.FileUrl || '', fi: x.FileId || '' }));
}
/* Daftar lokasi stok (zona/bin/exp/sisa) untuk satu SKU, diurutkan FEFO */
function stokBySku_(p) {
  const s = String(p.sku || '').trim().toLowerCase();
  return rd_('Stok').filter(x => String(x.SKU).toLowerCase() == s).sort(FEFO_)
    .map(x => ({ id: x.ID, sku: String(x.SKU), nama: x.Nama, unit: x.Unit, z: x.Zona, b: x.Bin, e: x.Exp, q: N_(x.Qty) }));
}
function scrapAdd_(p, u) {
  const q = N_(p.qty);
  if (!p.nama || q <= 0) throw new Error('Nama Barang Dan Qty Wajib Diisi');
  const sku = String(p.sku || '').trim();
  let s = null;
  if (p.stokId) {
    s = rd_('Stok').find(x => String(x.ID) == String(p.stokId));
    if (!s) throw new Error('Lokasi Stok Tidak Ditemukan');
    if (sku && String(s.SKU).toLowerCase() != sku.toLowerCase()) throw new Error('Lokasi Stok Tidak Sesuai Dengan SKU');
  } else if (sku) {
    const rows = rd_('Stok').filter(x => String(x.SKU).toLowerCase() == sku.toLowerCase());
    if (rows.length > 1) throw new Error('SKU Ini Memiliki Beberapa Lokasi. Pilih Bin Yang Tepat');
    s = rows[0] || null;
  }
  if (s && q > N_(s.Qty)) throw new Error('Qty Rusak (' + q + ') Melebihi Sisa Stok Di Bin Ini (' + N_(s.Qty) + ')');
  const id = id_();
  // Stok BELUM dikurangi; baru berkurang (tepat di StokID ini) setelah atasan menentukan Retur / Dimusnahkan
  ap_('Scrap', { ID: id, Tanggal: today_(), SKU: sku || (s ? s.SKU : ''), Nama: p.nama, Unit: p.unit || (s ? s.Unit : ''), Qty: q, Zona: s ? s.Zona : '', Bin: s ? s.Bin : '', Keterangan: p.ket || '', Foto: foto_(p.foto, id), Status: SPEND_, Oleh: u.nama, Token: Utilities.getUuid(), StokID: s ? s.ID : '' });
  return { id: id };
}
function scrapDecide_(id, aksi, by, catatan, via) {
  const s = rd_('Scrap').find(x => x.ID == id);
  if (!s) throw new Error('Data Tidak Ditemukan');
  if (scNorm_(s.Status) != SPEND_) throw new Error('Keputusan Sudah Dicatat: ' + scNorm_(s.Status));
  const st = aksi == 'retur' ? 'Retur ke Supplier' : aksi == 'musnah' ? 'Dimusnahkan' : '';
  if (!st) throw new Error('Pilihan Tidak Valid');
  const legacy = s.Status == 'Menunggu Konfirmasi';  // data lama: stok sudah dikurangi saat dilaporkan
  let kurang = 0;
  if (!legacy) {
    const q = N_(s.Qty), x = s.StokID ? rd_('Stok').find(r => String(r.ID) == String(s.StokID)) : null;
    const ket = st + (via ? ' (' + via + ')' : '') + ': ' + (s.Keterangan || '-');
    if (x) {  // kurangi tepat di bin yang dipilih
      const t = Math.min(q, N_(x.Qty));
      stokBatchQty_({ [String(x.ID)]: N_(x.Qty) - t });
      kurang = q - t;
      log_('SCRAP', x.SKU, s.Nama, t, ket + ' | Zona ' + (x.Zona || '-') + ' • Bin ' + (x.Bin || '-'), { nama: by });
    } else {
      const r = stokKurang_(s.SKU, s.Nama, q, s.Zona, s.Bin);
      kurang = q - r.n;
      log_('SCRAP', r.sku || s.SKU || '', s.Nama, r.n, ket, { nama: by });
    }
  }
  up_('Scrap', s._r, { Status: st, PutusOleh: by, PutusWaktu: now_(), PutusCatatan: catatan || '' });
  return { st: st, kurang: kurang };
}
/* Lampiran Berita Acara (PDF / XLS / XLSX) -> folder Drive "YIMS Berita Acara" */
function scrapFile_(p, u) {
  const s = rd_('Scrap').find(x => x.ID == p.id);
  if (!s) throw new Error('Data Tidak Ditemukan');
  const nm = String(p.name || 'berita_acara').replace(/[\\/:*?"<>|]+/g, '_').slice(0, 120), ext = (nm.split('.').pop() || '').toLowerCase();
  if (['pdf', 'xls', 'xlsx'].indexOf(ext) < 0) throw new Error('Format File Harus PDF, XLS, Atau XLSX');
  if (!p.data) throw new Error('File Kosong');
  const bytes = Utilities.base64Decode(p.data);
  if (bytes.length > 8 * 1024 * 1024) throw new Error('Ukuran File Maksimal 8 MB');
  const mime = ext == 'pdf' ? 'application/pdf' : ext == 'xls' ? 'application/vnd.ms-excel' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const file = getFolder_('YIMS Berita Acara').createFile(Utilities.newBlob(bytes, mime, 'BA_' + s.ID + '_' + nm));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  if (s.FileId) { try { DriveApp.getFileById(s.FileId).setTrashed(true); } catch (e) {} }
  up_('Scrap', s._r, { FileName: nm, FileUrl: file.getUrl(), FileId: file.getId() });
  return { fn: nm, fu: file.getUrl(), fi: file.getId() };
}
function scrapDecideApi_(p, u) { return scrapDecide_(p.id, p.aksi, u.nama, p.catatan, 'Aplikasi'); }
function scrapEmail_(p, u) {
  const s = rd_('Scrap').find(x => x.ID == p.id);
  if (!s) throw new Error('Data Tidak Ditemukan');
  if (!/^\S+@\S+\.\S+$/.test(p.to || '')) throw new Error('Alamat Email Tujuan Tidak Valid');
  if (!s.Token) { s.Token = Utilities.getUuid(); up_('Scrap', s._r, { Token: s.Token }); }
  const link = ScriptApp.getService().getUrl() + '?putusan=' + encodeURIComponent(s.ID) + '&t=' + encodeURIComponent(s.Token);
  const E = v => String(v == null ? '' : v).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
  const row = (a, b) => '<tr><td style="padding:6px 10px"><b>' + a + '</b></td><td style="padding:6px 10px">' + E(b) + '</td></tr>';
  const o = {
    to: p.to, name: 'YIMS', subject: '[YIMS] Laporan Barang Rusak: ' + s.Nama,
    htmlBody: '<h3>Laporan Barang Rusak / Scrap</h3><table border="1" cellpadding="0" style="border-collapse:collapse">' +
      row('Tanggal', s.Tanggal) + row('Kode SKU', s.SKU) + row('Nama Barang', s.Nama) + row('Qty', s.Qty + ' ' + s.Unit) +
      row('Zona / Bin', s.Zona + ' / ' + s.Bin) + row('Keterangan', s.Keterangan) + row('Dilaporkan Oleh', s.Oleh) + '</table>' +
      '<p>Mohon tentukan tindak lanjut barang ini: <b>Retur ke Supplier / Vendor</b> atau <b>Dimusnahkan</b>. Setelah dikonfirmasi, stok aktual otomatis dikurangi.</p>' +
      '<p><a href="' + link + '" style="background:#5e9423;color:#fff;padding:12px 22px;border-radius:8px;text-decoration:none;font-weight:bold;display:inline-block">Buka &amp; Tentukan Keputusan</a></p>' +
      '<p style="color:#666;font-size:12px">Jika tombol tidak berfungsi, salin link berikut ke browser:<br>' + link + '</p>'
  };
  if (s.Foto) { try { o.attachments = [DriveApp.getFileById(s.Foto).getBlob()]; } catch (e) {} }
  MailApp.sendEmail(o);
}
/* Halaman keputusan atasan (tanpa login, dilindungi token unik di link email) */
function pusRow_(id, t) {
  const s = rd_('Scrap').find(x => x.ID == id);
  if (!s || !t || String(s.Token) !== String(t)) throw new Error('Link Tidak Valid Atau Sudah Tidak Berlaku');
  return s;
}
function putusanGet(id, t) {
  const s = pusRow_(id, t);
  let foto = '';
  if (s.Foto) { try { foto = 'data:image/jpeg;base64,' + Utilities.base64Encode(DriveApp.getFileById(s.Foto).getBlob().getBytes()); } catch (e) {} }
  return { nama: s.Nama, sku: String(s.SKU), unit: s.Unit, qty: N_(s.Qty), zona: s.Zona, bin: s.Bin, ket: s.Keterangan, tgl: s.Tanggal, oleh: s.Oleh, st: scNorm_(s.Status), po: s.PutusOleh || '', pw: s.PutusWaktu || '', pc: s.PutusCatatan || '', foto: foto };
}
function putusanSet(id, t, aksi, nama, catatan) {
  const lk = LockService.getScriptLock();
  lk.waitLock(25000);
  try {
    pusRow_(id, t);
    if (!String(nama || '').trim()) throw new Error('Nama Pemberi Keputusan Wajib Diisi');
    return scrapDecide_(id, aksi, String(nama).trim() + ' (via Email)', String(catatan || '').slice(0, 500), 'Link Email');
  } finally { lk.releaseLock(); }
}

/* ---------- Edit Massal Stok / Jenis Produk (batch) ---------- */
function stokBulk_(p, u) {
  const rows = p.rows || [];
  if (!rows.length) throw new Error('Tidak Ada Perubahan');
  rows.forEach(r => {
    if (!String(r.nama || '').trim()) throw new Error('Nama Barang Wajib Diisi (SKU ' + r.sku + ')');
    if (r.id && (r.qty === '' || r.qty == null || isNaN(parseFloat(r.qty)) || N_(r.qty) < 0)) throw new Error('Qty Tidak Valid: ' + r.nama);
  });
  const logs = [], byId = {}, bySku = {};
  rows.forEach(r => { if (r.id) byId[String(r.id)] = r; bySku[String(r.sku)] = r; });
  const sh = SS_.getSheetByName('Stok'), n = sh.getLastRow() - 1;
  if (n >= 1 && Object.keys(byId).length) {
    const rng = sh.getRange(2, 1, n, SH.Stok.length), vals = rng.getValues();  // ID,SKU,Nama,Unit,Qty,Zona,Bin,Exp
    vals.forEach(v => {
      const r = byId[String(v[0])];
      if (!r) return;
      const lama = N_(v[4]), baru = N_(r.qty);
      v[2] = String(r.nama).trim(); v[3] = String(r.unit || '').trim(); v[4] = baru;
      v[5] = String(r.zona || '').trim(); v[6] = String(r.bin || '').trim(); v[7] = String(r.exp || '').trim();
      if (baru != lama) logs.push({ Waktu: now_(), Tipe: 'ADJ', SKU: v[1], Nama: v[2], Qty: baru - lama, Ref: 'Edit Massal Stok', Oleh: u.nama });
    });
    rng.setValues(vals);
  }
  const psh = SS_.getSheetByName('Produk'), pn = psh.getLastRow() - 1;
  if (pn >= 1) {
    const prng = psh.getRange(2, 1, pn, SH.Produk.length), pv = prng.getValues();  // SKU,Nama,Unit,Min,Kategori
    pv.forEach(v => {
      const r = bySku[String(v[0])];
      if (!r) return;
      v[1] = String(r.nama).trim(); v[2] = String(r.unit || '').trim(); v[4] = String(r.kategori || '').trim();
    });
    prng.setValues(pv);
  }
  apMany_('Riwayat', logs);
  delete MEM_['Stok']; delete MEM_['Produk'];
  return { n: rows.length, adj: logs.length };
}
/* ---------- KPI Tim Warehouse (hanya role warehouse; admin dikecualikan) ---------- */
const KPI_ = { pick: 50, chk: 50, masuk: 10, opname: 30 };  // target per hari (ubah sesuai kebutuhan)
function kpiGet_(p) {
  const td = today_();
  let from, to, label;
  if (/^\d{4}-\d{2}-\d{2}$/.test(p.tanggal || '')) { from = to = p.tanggal; label = 'Tanggal ' + p.tanggal; }
  else {
    const b = /^\d{4}-\d{2}$/.test(p.bulan || '') ? p.bulan : td.slice(0, 7), y = +b.slice(0, 4), m = +b.slice(5, 7), dim = new Date(y, m, 0).getDate();
    from = b + '-01'; to = b + '-' + ('0' + dim).slice(-2); label = 'Bulan ' + b;
  }
  const end = to < td ? to : td, days = Math.max(1, Math.round((Date.parse(end) - Date.parse(from)) / 864e5) + 1);
  const inR = s => { const d = String(s || '').slice(0, 10); return d.length == 10 && d >= from && d <= to; };
  const US = {}, names = [];
  rd_('Users').filter(x => x.Role == 'warehouse' && x.Status == 'Aktif').forEach(x => {
    if (!US[x.Nama]) { US[x.Nama] = { nama: x.Nama, foto: x.Foto || '', pick: 0, pickToko: 0, chk: 0, chkToko: 0, masuk: 0, opname: 0, scrap: 0 }; names.push(x.Nama); }
  });
  const inc = (n, k) => { if (US[n]) US[n][k]++; };
  rd_('PickItem').forEach(x => {
    if (x.PickOk == 'Ok' && x.PickOleh && inR(x.PickWaktu)) inc(x.PickOleh, 'pick');
    if (x.CekStatus && x.CekOleh && inR(x.CekWaktu)) inc(x.CekOleh, 'chk');
  });
  rd_('Picking').forEach(x => {
    if (x.SelesaiOleh && inR(x.Selesai)) inc(x.SelesaiOleh, 'pickToko');
    if (x.CekOleh && inR(x.CekWaktu)) inc(x.CekOleh, 'chkToko');
  });
  rd_('Masuk').forEach(x => { if (inR(x.Tanggal)) inc(x.Oleh, 'masuk'); });
  rd_('Opname').forEach(x => { if (x.Aktual !== '' && x.Aktual != null && x.Oleh && inR(x.Waktu)) inc(x.Oleh, 'opname'); });
  rd_('Scrap').forEach(x => { if (inR(x.Tanggal)) inc(x.Oleh, 'scrap'); });
  const K = ['pick', 'chk', 'masuk', 'opname'];
  const all = Object.keys(US).map(n => {
    const u = US[n], pc = {};
    K.forEach(k => pc[k] = Math.round(u[k] / (KPI_[k] * days) * 100));
    u.pct = pc; u.skor = Math.round(K.reduce((a, k) => a + Math.min(100, pc[k]), 0) / K.length);
    return u;
  }).sort((a, b) => b.skor - a.skor || (b.pick + b.chk) - (a.pick + a.chk));
  const tg = {}; K.forEach(k => tg[k] = KPI_[k] * days);
  return { label: label, from: from, to: to, days: days, tg: tg, perDay: KPI_, names: names, list: p.user ? all.filter(u => u.nama == p.user) : all, all: all.map(u => ({ nama: u.nama, skor: u.skor })), top: all.filter(u => u.skor > 0).slice(0, 3) };
}

/* ---------- Pengguna ---------- */
function userList_() { return rd_('Users').map(x => ({ nama: x.Nama, email: x.Email, role: x.Role, status: x.Status })); }
function userSet_(p, u) {
  if (p.email == u.email) throw new Error('Tidak Dapat Mengubah Akun Sendiri');
  const r = rd_('Users').find(x => x.Email == p.email);
  if (!r) throw new Error('Pengguna Tidak Ditemukan');
  const o = {};
  if (p.role) o.Role = p.role; if (p.status) o.Status = p.status;
  up_('Users', r._r, o);
  bumpUv_();
}
function userDel_(p, u) {
  if (p.email == u.email) throw new Error('Tidak Dapat Menghapus Akun Sendiri');
  const r = rd_('Users').find(x => x.Email == p.email);
  if (r) del_('Users', r._r);
  bumpUv_();
}

/* ---------- Daftar Aksi: [fungsi, hak akses ('a' = admin, '*' = semua), menulis data] ---------- */
const ACT_ = {
  me: [me_, '*'], profilFoto: [profilFoto_, '*', 1], produk: [produk_, '*'],
  masukSave: [masukSave_, '*', 1], masukList: [masukList_, '*'], masukConfirm: [masukConfirm_, 'a', 1], masukDel: [masukDel_, 'a', 1],
  pickList: [pickList_, '*'], pickSave: [pickSave_, 'a', 1], pickDel: [pickDel_, 'a', 1], pickItemDel: [pickItemDel_, 'a', 1],
  pickQty: [pickQty_, '*', 1], opList: [opList_, '*'], opSet: [opSet_, '*', 1], opClear: [opClear_, '*', 1], opAdjust: [opAdjust_, '*', 1], opImport: [opImport_, 'a', 1], opVerify: [opVerify_, '*', 1], opBatchSet: [opBatchSet_, 'a', 1], opFill: [opFill_, 'a', 1], opBatchDel: [opBatchDel_, 'a', 1], pickOk: [pickOk_, '*', 1], chkBatch: [chkBatch_, '*', 1], pickFinish: [pickFinish_, '*', 1],
  chkList: [chkList_, '*'], chkItem: [chkItem_, '*', 1], chkFinish: [chkFinish_, '*', 1],
  stokList: [stokList_, 'a'], stokBulk: [stokBulk_, 'a', 1], stokBySku: [stokBySku_, '*'], kpiGet: [kpiGet_, '*'], stokHist: [stokHist_, 'a'], stokUpdate: [stokUpdate_, 'a', 1], stokDel: [stokDel_, 'a', 1],
  scrapList: [scrapList_, '*'], scrapAdd: [scrapAdd_, '*', 1], scrapDecide: [scrapDecideApi_, 'a', 1], scrapFile: [scrapFile_, 'a', 1], scrapEmail: [scrapEmail_, '*'],
  userList: [userList_, 'a'], userSet: [userSet_, 'a', 1], userDel: [userDel_, 'a', 1]
};

/* Aksi yang boleh dipanggil sebelum login: [fungsi, perlu kunci tulis] */
const PRE_ = { login: [login_, 1], register: [register_, 1], loginDevice: [loginDevice_, 0], forgetDevice: [forgetDevice_, 1], googleStart: [googleStart_, 0], googleFinish: [googleFinish_, 1], googleRegister: [googleRegister_, 1] };
