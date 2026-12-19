/** YIMS - Yotta Inventory Management System | Code.gs (Runtime V8) */
const SS_ = SpreadsheetApp.getActiveSpreadsheet();
const TZ_ = Session.getScriptTimeZone();
const SH = {
  Users:['Email','Nama','Hash','Salt','Role','Status','Dibuat'],
  Produk:['SKU','Nama','Unit','Min'],
  Stok:['ID','SKU','Nama','Unit','Qty','Zona','Bin','Exp'],
  Masuk:['ID','Tanggal','Supplier','Driver','SKU','Nama','Unit','Qty','Exp','Zona','Bin','Oleh','Status','TerimaOleh','TerimaWaktu'],
  Picking:['ID','Toko','NoTransfer','Tanggal','Status','Dibuat','Oleh','Selesai'],
  PickItem:['ID','PickID','SKU','Nama','Unit','QtyOrder','QtyPick','QtyCek','CekStatus','PickOk'],
  Riwayat:['Waktu','Tipe','SKU','Nama','Qty','Ref','Oleh'],
  Opname:['StokID','Aktual','Alasan','Waktu','Oleh','Status','VerOleh','VerWaktu','BatchID'],
  OpnameBatch:['ID','Judul','Jenis','Waktu','Oleh','Status'],
  OpnameLog:['ID','Waktu','Oleh','SKU','Nama','Zona','Bin','QtyLama','QtyBaru','Selisih','Alasan','Batch'],
  Scrap:['ID','Tanggal','SKU','Nama','Unit','Qty','Zona','Bin','Keterangan','Foto','Status','Oleh']
};
const STOK_MIN_ = 50;  // stok menipis jika total stok SKU kurang dari nilai ini
const N_ = v => { const n = parseFloat(v); return isNaN(n) ? 0 : n; };
const id_ = () => Utilities.getUuid().slice(0, 8);
const fmt_ = ms => Utilities.formatDate(new Date(ms), TZ_, 'yyyy-MM-dd');
const today_ = () => fmt_(Date.now());
const tk_ = s => String(s || '').replace(/\s+(Required Date|Transfer Request|Transfer Date|Cost Center|Origin Branch|Category Type|Project)\b.*$/i, '').trim();
const now_ = () => Utilities.formatDate(new Date(), TZ_, 'yyyy-MM-dd HH:mm:ss');

function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('YIMS - Yotta Inventory Management System')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Menyisipkan file HTML lain (Style.html, Script.html) ke dalam Index.html */
function include(nama) {
  return HtmlService.createHtmlOutputFromFile(nama).getContent();
}

/* ---------- Helper Sheet ---------- */
function ensure_() {
  const c = CacheService.getScriptCache();
  if (c.get('ok5')) return;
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
  c.put('ok5', '1', 3600);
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
function register_(p) {
  const e = String(p.email || '').trim().toLowerCase(), nama = String(p.nama || '').trim();
  if (!nama) throw new Error('Nama Wajib Diisi');
  if (!/^[a-z0-9._+-]+@gmail\.com$/.test(e)) throw new Error('Gunakan Alamat Gmail Yang Valid');
  if (String(p.pw || '').length < 6) throw new Error('Kata Sandi Minimal 6 Karakter');
  const us = rd_('Users');
  if (us.some(x => String(x.Email).toLowerCase() == e)) throw new Error('Email Sudah Terdaftar');
  const salt = id_() + id_(), first = us.length == 0;
  ap_('Users', { Email: e, Nama: nama, Hash: hash_(p.pw, salt), Salt: salt, Role: first ? 'admin' : 'warehouse', Status: first ? 'Aktif' : 'Menunggu', Dibuat: now_() });
  if (!first) {
    try {
      const ad = us.filter(x => x.Role == 'admin' && x.Status == 'Aktif').map(x => x.Email);
      if (ad.length) MailApp.sendEmail(ad.join(','), '[YIMS] Pendaftaran Pengguna Baru', nama + ' (' + e + ') menunggu persetujuan di menu Manajemen Pengguna.');
    } catch (x) {}
  }
  return first ? 'Pendaftaran Berhasil. Anda Adalah Admin Pertama, Silakan Masuk' : 'Pendaftaran Berhasil. Mohon Tunggu Persetujuan Admin';
}
function login_(p) {
  const e = String(p.email || '').trim().toLowerCase();
  const u = rd_('Users').find(x => String(x.Email).toLowerCase() == e);
  if (!u || hash_(String(p.pw || ''), u.Salt) != u.Hash) throw new Error('Email Atau Kata Sandi Salah');
  if (u.Status == 'Menunggu') throw new Error('Akun Anda Masih Menunggu Persetujuan Admin');
  if (u.Status != 'Aktif') throw new Error('Akun Anda Ditolak Atau Nonaktif. Hubungi Admin');
  const t = Utilities.getUuid();
  const ch = CacheService.getScriptCache();
  ch.put('t_' + t, JSON.stringify({ email: u.Email, nama: u.Nama, role: u.Role, v: ch.get('uv') || '0' }), 21600);
  return { token: t, user: { email: u.Email, nama: u.Nama, role: u.Role } };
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
    if (act == 'login') return { ok: true, d: login_(p) };
    if (act == 'register') return { ok: true, d: register_(p) };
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
  const lg = !!p.langsung;  // true = Input Cepat (stok langsung masuk); false = Barang Masuk (menunggu konfirmasi admin)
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
  pr.forEach(p => P[String(p.SKU)] = { n: p.Nama, u: p.Unit, m: p.Min === '' ? 5 : N_(p.Min) });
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
    return { id: x.ID, sku: k, nama: x.Nama, unit: x.Unit, qty: q, zona: x.Zona, bin: x.Bin, exp: exp, min: m, st: s, f: f };
  });
  const ada = new Set(st.map(x => String(x.SKU)));
  pr.forEach(p => {
    const k = String(p.SKU);
    if (!ada.has(k)) rows.push({ id: '', sku: k, nama: p.Nama, unit: p.Unit, qty: 0, zona: '', bin: '', exp: '', min: P[k].m, st: 'Habis', f: ['habis'].concat(top.has(k) ? ['top'] : []) });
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
  const k = {}, n = {};
  rd_('Stok').forEach(x => { const q = N_(x.Qty), a = String(x.SKU), nm = String(x.Nama).toLowerCase(); k[a] = (k[a] || 0) + q; n[nm] = (n[nm] || 0) + q; });
  return { k: k, n: n };
}
function stokOf_(S, x) { return (x.SKU !== '' && x.SKU != null) ? (S.k[String(x.SKU)] || 0) : (S.n[String(x.Nama).toLowerCase()] || 0); }
function pickList_() {
  const m = {}, S = stokMap_();
  rd_('PickItem').forEach(x => (m[x.PickID] = m[x.PickID] || []).push({ id: x.ID, sku: String(x.SKU), nama: x.Nama, unit: x.Unit, qo: N_(x.QtyOrder), qp: N_(x.QtyPick), qc: x.QtyCek === '' ? '' : N_(x.QtyCek), cs: x.CekStatus, ok: x.PickOk == 'Ok', stok: stokOf_(S, x) }));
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
      ap_('PickItem', { ID: i.id || id_(), PickID: id, SKU: i.sku || byN[String(i.nama).toLowerCase()] || '', Nama: i.nama, Unit: i.unit, QtyOrder: N_(i.qo), QtyPick: o.QtyPick || 0, QtyCek: o.QtyCek === undefined ? '' : o.QtyCek, CekStatus: o.CekStatus || '', PickOk: o.PickOk || '' });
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
  up_('PickItem', it._r, { QtyPick: Math.max(0, N_(p.qty)), PickOk: '' });
}
function pickFinish_(p) {
  const r = rd_('Picking').find(x => x.ID == p.id);
  if (!r) throw new Error('Data Picking Tidak Ditemukan');
  up_('Picking', r._r, { Status: 'Selesai', Selesai: now_() });
}
function chkList_() { return pickList_().filter(x => x.st != 'Menunggu'); }
function chkItem_(p, u) {
  const it = rd_('PickItem').find(x => x.ID == p.id);
  if (!it) throw new Error('Barang Tidak Ditemukan');
  if (it.CekStatus) throw new Error('Barang Sudah Dikonfirmasi');
  const pk = rd_('Picking').find(x => x.ID == it.PickID);
  if (!pk || pk.Status != 'Selesai') throw new Error('Toko Belum Selesai Picking Atau Sudah Selesai Dicek');
  if (p.qty === '' || p.qty == null || N_(p.qty) < 0) throw new Error('Qty Dicek Tidak Valid');
  const q = N_(p.qty);
  const r = q > 0 ? stokKurang_(it.SKU, it.Nama, q) : { n: 0, sku: it.SKU };
  if (r.n > 0) log_('OUT', r.sku || it.SKU, it.Nama, r.n, tk_(pk.Toko) + ' (' + pk.NoTransfer + ')', u);
  up_('PickItem', it._r, { QtyCek: q, CekStatus: q == N_(it.QtyOrder) ? 'Sesuai' : 'Selisih', SKU: r.sku || it.SKU });
  return { kurang: q - r.n };
}
function pickOk_(p) {
  const s = new Set(p.ids || []), its = rd_('PickItem').filter(x => s.has(x.ID));
  let blok = 0;
  if (p.ok) {
    const S = stokMap_(), okk = its.filter(x => stokOf_(S, x) >= N_(x.QtyOrder));
    blok = its.length - okk.length;
    if (blok && !okk.length) throw new Error('Stok Sistem Kurang. Barang Tidak Dapat Dikonfirmasi');
    okk.forEach(x => up_('PickItem', x._r, { PickOk: 'Ok' }));
  } else its.forEach(x => up_('PickItem', x._r, { PickOk: '' }));
  return { blok: blok };
}
function chkBatch_(p, u) {
  const M = {};
  rd_('PickItem').forEach(x => M[x.ID] = x);
  const todo = (p.items || []).map(r => ({ r: r, it: M[r.id] })).filter(o => o.it && !o.it.CekStatus);
  if (!todo.length) throw new Error('Tidak Ada Barang Yang Dapat Dikonfirmasi');
  const pk = rd_('Picking').find(x => x.ID == todo[0].it.PickID);
  if (!pk || pk.Status != 'Selesai') throw new Error('Toko Belum Selesai Picking Atau Sudah Selesai Dicek');
  todo.forEach(o => { if (o.r.qty === '' || o.r.qty == null || N_(o.r.qty) < 0) throw new Error('Qty Dicek Tidak Valid: ' + o.it.Nama); });
  const stok = rd_('Stok'), dirty = {};
  let kurang = 0;
  todo.forEach(o => {
    const it = o.it, q = N_(o.r.qty);
    let s = q, sku = it.SKU;
    if (q > 0) {
      stok.filter(x => N_(x.Qty) > 0 && (it.SKU ? String(x.SKU) == String(it.SKU) : String(x.Nama).toLowerCase() == String(it.Nama).toLowerCase()))
        .sort((a, b) => String(a.Exp || '9999').localeCompare(String(b.Exp || '9999')))
        .forEach(x => { if (s <= 0) return; const t = Math.min(s, N_(x.Qty)); x.Qty = N_(x.Qty) - t; dirty[x._r] = x; s -= t; sku = sku || x.SKU; });
    }
    kurang += s;
    if (q - s > 0) log_('OUT', sku || it.SKU, it.Nama, q - s, tk_(pk.Toko) + ' (' + pk.NoTransfer + ')', u);
    up_('PickItem', it._r, { QtyCek: q, CekStatus: q == N_(it.QtyOrder) ? 'Sesuai' : 'Selisih', SKU: sku || it.SKU });
  });
  Object.keys(dirty).forEach(r => up_('Stok', dirty[r]._r, { Qty: dirty[r].Qty }));
  return { n: todo.length, kurang: kurang };
}
function chkFinish_(p) {
  const its = rd_('PickItem').filter(x => x.PickID == p.id);
  if (its.some(x => !x.CekStatus)) throw new Error('Masih Ada Barang Yang Belum Dikonfirmasi');
  const r = rd_('Picking').find(x => x.ID == p.id);
  up_('Picking', r._r, { Status: 'Selesai Dicek' });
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
function foto_(f, id) {
  if (!f || !f.data) return '';
  const it = DriveApp.getFoldersByName('YIMS Foto Scrap');
  const fo = it.hasNext() ? it.next() : DriveApp.createFolder('YIMS Foto Scrap');
  const file = fo.createFile(Utilities.newBlob(Utilities.base64Decode(f.data), f.mime || 'image/jpeg', 'scrap_' + id + '.jpg'));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return file.getId();
}
function scrapList_() {
  return rd_('Scrap').reverse().map(x => ({ id: x.ID, tgl: x.Tanggal, sku: String(x.SKU), nama: x.Nama, unit: x.Unit, qty: N_(x.Qty), zona: x.Zona, bin: x.Bin, ket: x.Keterangan, foto: x.Foto, st: x.Status, oleh: x.Oleh }));
}
function scrapAdd_(p, u) {
  const q = N_(p.qty);
  if (!p.nama || q <= 0) throw new Error('Nama Barang Dan Qty Wajib Diisi');
  const id = id_();
  ap_('Scrap', { ID: id, Tanggal: today_(), SKU: p.sku || '', Nama: p.nama, Unit: p.unit || '', Qty: q, Zona: p.zona || '', Bin: p.bin || '', Keterangan: p.ket || '', Foto: foto_(p.foto, id), Status: 'Menunggu Konfirmasi', Oleh: u.nama });
  const r = stokKurang_(p.sku, p.nama, q, p.zona, p.bin);
  log_('SCRAP', r.sku || p.sku || '', p.nama, q, 'Barang Rusak: ' + (p.ket || '-'), u);
}
function scrapStatus_(p) {
  const r = rd_('Scrap').find(x => x.ID == p.id);
  if (!r) throw new Error('Data Tidak Ditemukan');
  up_('Scrap', r._r, { Status: p.status });
}
function scrapEmail_(p, u) {
  const s = rd_('Scrap').find(x => x.ID == p.id);
  if (!s) throw new Error('Data Tidak Ditemukan');
  if (!/^\S+@\S+\.\S+$/.test(p.to || '')) throw new Error('Alamat Email Tujuan Tidak Valid');
  const row = (a, b) => '<tr><td><b>' + a + '</b></td><td>' + b + '</td></tr>';
  const o = {
    to: p.to, subject: '[YIMS] Laporan Barang Rusak: ' + s.Nama,
    htmlBody: '<h3>Laporan Barang Rusak / Scrap</h3><table border="1" cellpadding="6" style="border-collapse:collapse">' +
      row('Tanggal', s.Tanggal) + row('Kode SKU', s.SKU) + row('Nama Barang', s.Nama) + row('Qty', s.Qty + ' ' + s.Unit) +
      row('Zona / Bin', s.Zona + ' / ' + s.Bin) + row('Keterangan', s.Keterangan) + row('Status', s.Status) + row('Dilaporkan Oleh', u.nama) + '</table>'
  };
  if (s.Foto) { try { o.attachments = [DriveApp.getFileById(s.Foto).getBlob()]; } catch (e) {} }
  MailApp.sendEmail(o);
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
  me: [(p, u) => u, '*'], produk: [produk_, '*'],
  masukSave: [masukSave_, 'a', 1], masukList: [masukList_, 'a'], masukConfirm: [masukConfirm_, 'a', 1], masukDel: [masukDel_, 'a', 1],
  pickList: [pickList_, '*'], pickSave: [pickSave_, 'a', 1], pickDel: [pickDel_, 'a', 1], pickItemDel: [pickItemDel_, 'a', 1],
  pickQty: [pickQty_, '*', 1], opList: [opList_, '*'], opSet: [opSet_, '*', 1], opClear: [opClear_, '*', 1], opAdjust: [opAdjust_, '*', 1], opImport: [opImport_, 'a', 1], opVerify: [opVerify_, '*', 1], opBatchSet: [opBatchSet_, 'a', 1], opFill: [opFill_, 'a', 1], opBatchDel: [opBatchDel_, 'a', 1], pickOk: [pickOk_, '*', 1], chkBatch: [chkBatch_, '*', 1], pickFinish: [pickFinish_, '*', 1],
  chkList: [chkList_, '*'], chkItem: [chkItem_, '*', 1], chkFinish: [chkFinish_, '*', 1],
  stokList: [stokList_, 'a'], stokHist: [stokHist_, 'a'], stokUpdate: [stokUpdate_, 'a', 1], stokDel: [stokDel_, 'a', 1],
  scrapList: [scrapList_, 'a'], scrapAdd: [scrapAdd_, 'a', 1], scrapStatus: [scrapStatus_, 'a', 1], scrapEmail: [scrapEmail_, 'a'],
  userList: [userList_, 'a'], userSet: [userSet_, 'a', 1], userDel: [userDel_, 'a', 1]
};
