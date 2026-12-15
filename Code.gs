/** Inventaris & Peminjaman - Sie Perlengkapan Bidang II 2026 | Backend API (container-bound Apps Script) */
const TZ = 'Asia/Makassar';
const LOG_P = 'Log_Peminjaman', LOG_M = 'Log_Mutasi_Kondisi', DASH = 'Dashboard';
// sheet -> [prefix ID, lokasi default, kategori default]
const INV = {
  Inv_Sekretariat: ['SEK', 'Sekretariat', 'Kesekretariatan'],
  Inv_Depan_Sekretariat: ['DSK', 'Depan Sekretariat', 'Kesekretariatan'],
  Inv_Gudang_Umum: ['GDG', 'Gudang', 'Pertukangan & Umum'],
  Inv_Divisi_Tenda_Gunung: ['TND', 'Gudang', 'Tenda & Tidur'],
  Inv_Alat_Masak: ['MSK', 'Gudang', 'Alat Masak']
};
const KONDISI = ['Baik', 'Sedang', 'Buruk', 'Rusak', 'Hilang'];
const INV_H = ['ID_Barang', 'Kode_Unik', 'Nama_Barang', 'Kategori/Divisi', 'Lokasi_Simpan', 'Merek', 'Warna_Detail', 'Jumlah_Total', 'Jumlah_Tersedia', 'Jumlah_Dipinjam', 'Kondisi', 'Catatan_Spesifik', 'Link_Foto'];
const MUT_H = ['Tanggal', 'ID_Barang', 'Nama_Barang', 'Jenis_Update', 'Jumlah', 'Keterangan_Update', 'PIC'];
const LOAN_H = ['ID_Peminjaman', 'Tanggal_Pinjam', 'Rencana_Kembali', 'Tanggal_Kembali_Aktual', 'Nama_Peminjam', 'NIM/No_HP', 'Divisi/Kegiatan', 'ID_Barang', 'Nama_Barang', 'Jumlah_Pinjam', 'Kondisi_Saat_Pinjam', 'Kondisi_Saat_Kembali', 'Status', 'Catatan_Kembali'];
const IK = ['id', 'kode', 'nama', 'kategori', 'lokasi', 'merek', 'warna', 'total', 'tersedia', 'dipinjam', 'kondisi', 'catatan', 'foto'];
const LK = ['id', 'tglPinjam', 'rencana', 'tglKembali', 'nama', 'kontak', 'kegiatan', 'idBarang', 'namaBarang', 'jumlah', 'kPinjam', 'kKembali', 'status', 'catatan'];

const SS = () => SpreadsheetApp.getActiveSpreadsheet();
const now = () => Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
const dstr = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v || '');

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Perlengkapan')
    .addItem('1. Setup database', 'setup').addItem('2. Impor data katalog PDF', 'importKatalog').addToUi();
}
/* ---------- API JSON (dipanggil frontend GitHub Pages lewat fetch POST) ---------- */
const API_FN = { api_load, api_submitLoan, api_approve, api_reject, api_return, api_saveItem, api_deleteItem };
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function doGet() { return json_({ ok: true, data: 'API Inventaris Sie Perlengkapan aktif' }); }
function doPost(e) {
  try {
    const r = JSON.parse(e.postData.contents), f = API_FN[r.fn];
    if (!f) throw new Error('Fungsi tidak dikenal');
    return json_({ ok: true, data: f.apply(null, r.args || []) });
  } catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
}

/* ---------- SETUP ---------- */
function setup() {
  const ss = SS();
  const mk = (n, h) => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#166534').setFontColor('#ffffff');
    s.setFrozenRows(1); return s;
  };
  const dv = list => SpreadsheetApp.newDataValidation().requireValueInList(list, true).build();
  Object.keys(INV).forEach(n => {
    const s = mk(n, INV_H); fillFormulas(s, 2, 300);
    s.getRange('K2:K1000').setDataValidation(dv(KONDISI));
  });
  const m = mk(LOG_M, MUT_H);
  m.getRange('A2:A5000').setNumberFormat('@');
  m.getRange('D2:D5000').setDataValidation(dv(['Perubahan Kondisi', 'Penghapusan', 'Penambahan', 'Penggantian']));
  const l = mk(LOG_P, LOAN_H);
  ['B2:D5000', 'F2:F5000'].forEach(r => l.getRange(r).setNumberFormat('@'));
  l.getRange('M2:M5000').setDataValidation(dv(['Menunggu Approval', 'Dipinjam', 'Dikembalikan', 'Terlambat', 'Bermasalah']));
  buildDash();
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('ADMIN_PIN')) p.setProperty('ADMIN_PIN', 'ganti-pin-2026');
  SpreadsheetApp.getUi().alert('Setup selesai. PIN admin awal: ganti-pin-2026 (ganti lewat fungsi setAdminPin).');
}
// Jumlah_Dipinjam = total pinjaman aktif di Log_Peminjaman; Jumlah_Tersedia = Total - Dipinjam
function fillFormulas(s, r1, r2) {
  const f = [];
  for (let r = r1; r <= r2; r++) {
    const sf = st => `SUMIFS(${LOG_P}!$J:$J,${LOG_P}!$H:$H,$A${r},${LOG_P}!$M:$M,"${st}")`;
    f.push([`=IF($A${r}="","",$H${r}-$J${r})`, `=IF($A${r}="","",${sf('Dipinjam')}+${sf('Terlambat')})`]);
  }
  s.getRange(r1, 9, r2 - r1 + 1, 2).setValues(f);
}
function buildDash() {
  const s = SS().getSheetByName(DASH) || SS().insertSheet(DASH, 0);
  s.clear();
  const rows = [['Sheet', 'Lokasi', 'Total Unit', 'Tersedia', 'Dipinjam', 'Unit Baik', 'Unit Sedang', 'Unit Buruk/Rusak']];
  Object.keys(INV).forEach(n => {
    const r = c => `${n}!${c}2:${c}`;
    rows.push([n, INV[n][1], `=SUM(${r('H')})`, `=SUM(${r('I')})`, `=SUM(${r('J')})`,
      `=SUMIF(${r('K')},"Baik",${r('H')})`, `=SUMIF(${r('K')},"Sedang",${r('H')})`,
      `=SUMIF(${r('K')},"Buruk",${r('H')})+SUMIF(${r('K')},"Rusak",${r('H')})`]);
  });
  const n = rows.length;
  rows.push(['TOTAL', '', ...'CDEFGH'.split('').map(c => `=SUM(${c}2:${c}${n})`)]);
  s.getRange(1, 1, rows.length, 8).setValues(rows);
  s.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#166534').setFontColor('#ffffff');
  s.getRange(rows.length, 1, 1, 8).setFontWeight('bold');
}
function setAdminPin() { // ubah 'ISI_PIN_BARU' lalu jalankan sekali dari editor
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', 'ISI_PIN_BARU');
}
function seed() {
  const L = a => a.map(n => ['', n, '', '', 1, 'Baik', '']);
  const sb = []; for (let i = 1; i <= 13; i++) sb.push(['SB-' + i, 'Sleeping Bag ' + i, '', 'C: - | O: - | I: -', 1, 'Baik', '']);
  const D = {
    Inv_Sekretariat: L(['Bendera WD', 'Panji', 'Ikrar', 'Plangkiran', 'Proyektor', 'CCTV', 'Monitor', 'Sound System', 'Piala', 'Piagam']),
    Inv_Depan_Sekretariat: L(['Galon', 'Dispenser', 'Showcase', 'Gerinda Duduk', 'Terpal', 'Meja Besi', 'Teko Pemanas']),
    Inv_Gudang_Umum: L(['Alat Pertukangan', 'Alat Kebersihan', 'Alat Kelistrikan', 'Dumbell', 'Barbell', 'Hanging Board']),
    Inv_Divisi_Tenda_Gunung: [].concat(
      [['T-1', 'Tenda Utuh 1', '', '', 1, 'Baik', ''], ['', 'Frame Set Tenda', '', '', 1, 'Baik', ''],
       ['', 'Bagian Tenda - Single Layer', '', '', 1, 'Baik', 'Kapasitas: - | Atap: - | Resleting: - | Kerusakan: -'],
       ['', 'Bagian Tenda - Inner', '', '', 1, 'Baik', 'Kapasitas: - | Atap: - | Resleting: - | Kerusakan: -'],
       ['', 'Bagian Tenda - Outer/Flysheet', '', '', 1, 'Baik', 'Kapasitas: - | Atap: - | Resleting: - | Kerusakan: -']],
      sb, [['S-1', 'Kompor Lapangan', '', '', 1, 'Baik', ''], ['', 'Nesting', '', '', 1, 'Baik', '']]),
    Inv_Alat_Masak: L(['Cobek', 'Wajan', 'Panci', 'Gelas', 'Piring', 'Sendok', 'Tabung Gas 3 KG'])
  };
  Object.keys(D).forEach(n => {
    const s = SS().getSheetByName(n); if (!s || lastRow(s) > 1) return;
    const p = INV[n][0];
    D[n].forEach((d, i) => {
      const r = i + 2;
      s.getRange(r, 1, 1, 8).setValues([[p + '-' + ('000' + (i + 1)).slice(-3), d[0], d[1], INV[n][2], INV[n][1], d[2], d[3], d[4]]]);
      s.getRange(r, 11, 1, 3).setValues([[d[5], d[6], '']]);
    });
  });
}
function markLate() { // opsional: pasang trigger harian
  const s = SS().getSheetByName(LOG_P);
  readLoans().forEach(o => { if (o.status === 'Terlambat') s.getRange(o.row, 13).setValue('Terlambat'); });
}

/* ---------- HELPER ---------- */
function lastRow(s) {
  const v = s.getRange('A1:A').getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][0] !== '') return i + 1;
  return 1;
}
function appendRows(s, rows) { s.getRange(lastRow(s) + 1, 1, rows.length, rows[0].length).setValues(rows); }
function logMut(id, nama, jenis, jml, ket, pic) {
  appendRows(SS().getSheetByName(LOG_M), [[now(), id, nama, jenis, jml, ket, pic || 'Admin']]);
}
function withLock(fn) {
  const l = LockService.getScriptLock(); l.waitLock(20000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); }
}
const isAdmin = pin => !!pin && String(pin) === PropertiesService.getScriptProperties().getProperty('ADMIN_PIN');
const need = a => { if (!isAdmin(a && a.pin)) throw new Error('Akses ditolak: PIN admin salah.'); };
function readInv() {
  const out = [];
  Object.keys(INV).forEach(n => {
    const s = SS().getSheetByName(n); if (!s) return;
    const lr = s.getLastRow(); if (lr < 2) return;
    s.getRange(2, 1, lr - 1, 13).getValues().forEach((r, i) => {
      if (r[0] === '') return;
      const o = { sheet: n, row: i + 2 }; IK.forEach((k, j) => o[k] = r[j]);
      ['total', 'tersedia', 'dipinjam'].forEach(k => o[k] = Number(o[k]) || 0);
      out.push(o);
    });
  });
  return out;
}
function readLoans() {
  const s = SS().getSheetByName(LOG_P), lr = s.getLastRow(); if (lr < 2) return [];
  const t = now();
  return s.getRange(2, 1, lr - 1, 14).getValues().map((r, i) => {
    const o = { row: i + 2 }; LK.forEach((k, j) => o[k] = r[j]);
    ['tglPinjam', 'rencana', 'tglKembali'].forEach(k => o[k] = dstr(o[k]));
    o.kontak = String(o.kontak); o.jumlah = Number(o.jumlah) || 0;
    if (o.status === 'Dipinjam' && o.rencana && o.rencana < t) o.status = 'Terlambat';
    return o;
  }).filter(o => o.id !== '');
}
function readMut() {
  const s = SS().getSheetByName(LOG_M), lr = s.getLastRow(); if (lr < 2) return [];
  return s.getRange(Math.max(2, lr - 299), 1, Math.min(300, lr - 1), 7).getValues()
    .map(r => ({ tgl: dstr(r[0]), id: r[1], nama: r[2], jenis: r[3], jumlah: r[4], ket: r[5], pic: r[6] })).reverse();
}
function nextId(n) {
  const p = INV[n][0]; let m = 0;
  readInv().forEach(o => { if (String(o.id).indexOf(p + '-') === 0) m = Math.max(m, parseInt(String(o.id).slice(4), 10) || 0); });
  return p + '-' + ('000' + (m + 1)).slice(-3);
}

/* ---------- API (dipanggil frontend) ---------- */
function api_load(pin) {
  const adm = isAdmin(pin);
  let loans = readLoans();
  if (!adm) loans = loans.map(o => { const c = Object.assign({}, o); delete c.kontak; return c; });
  return { admin: adm, today: now(), inv: readInv(), loans: loans, mut: adm ? readMut() : [] };
}

function api_submitLoan(f) {
  if (!f || !f.nama || !f.kontak || !f.kegiatan || !f.rencana || !f.items || !f.items.length)
    throw new Error('Lengkapi semua data formulir dan pilih minimal 1 barang.');
  const tgl = f.tglPinjam || now();
  if (f.rencana < tgl) throw new Error('Rencana kembali tidak boleh sebelum tanggal pinjam.');
  return withLock(() => {
    const by = {}; readInv().forEach(o => by[o.id] = o);
    const id = 'PJM-' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmmss'), rows = [], warnings = [];
    f.items.forEach(it => {
      const b = by[it.id], q = Math.floor(Number(it.qty));
      if (!b || !(q > 0)) throw new Error('Barang/jumlah tidak valid.');
      if (b.kondisi === 'Rusak' || b.kondisi === 'Hilang') throw new Error(b.nama + ' berstatus ' + b.kondisi + ' dan tidak dapat dipinjam.');
      if (q > b.tersedia) throw new Error('Stok ' + b.nama + ' tidak cukup (tersedia ' + b.tersedia + ').');
      if (b.kondisi === 'Buruk') warnings.push(b.nama + ' berkondisi Buruk');
      rows.push([id, tgl, f.rencana, '', f.nama, f.kontak, f.kegiatan, b.id, b.nama, q, b.kondisi, '', 'Menunggu Approval', '']);
    });
    appendRows(SS().getSheetByName(LOG_P), rows);
    return { id: id, warnings: warnings };
  });
}

function api_approve(a, id) {
  need(a);
  return withLock(() => {
    const s = SS().getSheetByName(LOG_P);
    const ls = readLoans().filter(o => o.id === id && o.status === 'Menunggu Approval');
    if (!ls.length) throw new Error('Pengajuan tidak ditemukan atau sudah diproses.');
    const by = {}; readInv().forEach(o => by[o.id] = o);
    ls.forEach(o => { const b = by[o.idBarang]; if (!b || o.jumlah > b.tersedia) throw new Error('Stok ' + o.namaBarang + ' tidak mencukupi.'); });
    ls.forEach(o => s.getRange(o.row, 13).setValue('Dipinjam')); // stok otomatis lewat rumus
    return true;
  });
}

function api_reject(a, id) {
  need(a);
  return withLock(() => {
    const s = SS().getSheetByName(LOG_P);
    readLoans().filter(o => o.id === id && o.status === 'Menunggu Approval').sort((x, y) => y.row - x.row).forEach(o => s.deleteRow(o.row));
    return true;
  });
}

function api_return(a, id, rets) {
  need(a);
  return withLock(() => {
    const s = SS().getSheetByName(LOG_P);
    const ls = readLoans().filter(o => o.id === id && (o.status === 'Dipinjam' || o.status === 'Terlambat'));
    if (!ls.length) throw new Error('Peminjaman aktif tidak ditemukan.');
    const by = {}; readInv().forEach(o => by[o.id] = o);
    ls.forEach(o => {
      const r = (rets || []).find(x => x.idBarang === o.idBarang);
      if (!r || KONDISI.indexOf(r.kondisi) < 0) throw new Error('Isi kondisi kembali untuk ' + o.namaBarang);
      const bad = r.kondisi === 'Rusak' || r.kondisi === 'Hilang', cat = r.catatan || '';
      s.getRange(o.row, 4).setValue(now());
      s.getRange(o.row, 12, 1, 3).setValues([[r.kondisi, bad ? 'Bermasalah' : 'Dikembalikan', cat]]);
      const b = by[o.idBarang]; if (!b) return;
      const sh = SS().getSheetByName(b.sheet);
      if (r.kondisi === 'Hilang') {
        const nt = Math.max(0, b.total - o.jumlah);
        sh.getRange(b.row, 8).setValue(nt);
        if (nt === 0) sh.getRange(b.row, 11).setValue('Hilang');
        logMut(b.id, b.nama, 'Penghapusan', o.jumlah, 'Hilang saat dipinjam (' + id + '). ' + cat, a.pic);
      } else if (KONDISI.indexOf(r.kondisi) > KONDISI.indexOf(b.kondisi)) {
        logMut(b.id, b.nama, 'Perubahan Kondisi', o.jumlah, b.kondisi + ' → ' + r.kondisi + ' saat dikembalikan (' + id + '). ' + cat, a.pic);
        if (o.jumlah >= b.total) sh.getRange(b.row, 11).setValue(r.kondisi);
        else sh.getRange(b.row, 12).setValue((b.catatan ? b.catatan + ' | ' : '') + o.jumlah + ' unit ' + r.kondisi + ' (' + now() + ')');
      }
    });
    return true;
  });
}

function api_saveItem(a, it) {
  need(a);
  return withLock(() => {
    const total = Math.floor(Number(it.total));
    if (!it.nama || KONDISI.indexOf(it.kondisi) < 0 || !(total >= 0)) throw new Error('Nama, jumlah total, dan kondisi wajib valid.');
    let s, row, id = it.id, old = null;
    if (id) {
      old = readInv().find(o => o.id === id); if (!old) throw new Error('Barang tidak ditemukan.');
      if (total < old.dipinjam) throw new Error('Jumlah total tidak boleh kurang dari yang sedang dipinjam (' + old.dipinjam + ').');
      s = SS().getSheetByName(old.sheet); row = old.row;
    } else {
      if (!INV[it.sheet]) throw new Error('Sheet tujuan tidak valid.');
      s = SS().getSheetByName(it.sheet); id = nextId(it.sheet); row = lastRow(s) + 1;
    }
    const d = INV[(old ? old.sheet : it.sheet)];
    s.getRange(row, 1, 1, 8).setValues([[id, it.kode || '', it.nama, it.kategori || d[2], it.lokasi || d[1], it.merek || '', it.warna || '', total]]);
    s.getRange(row, 11, 1, 3).setValues([[it.kondisi, it.catatan || '', it.foto || '']]);
    fillFormulas(s, row, row);
    const k = it.ket || '';
    if (!old) logMut(id, it.nama, 'Penambahan', total, 'Barang baru. ' + k, a.pic);
    else {
      if (old.kondisi !== it.kondisi) logMut(id, it.nama, 'Perubahan Kondisi', old.total, old.kondisi + ' → ' + it.kondisi + '. ' + k, a.pic);
      if (it.jenis === 'Penggantian') logMut(id, it.nama, 'Penggantian', total, 'Penggantian barang. ' + k, a.pic);
      else if (total > old.total) logMut(id, it.nama, 'Penambahan', total - old.total, 'Penambahan stok. ' + k, a.pic);
      else if (total < old.total) logMut(id, it.nama, 'Penghapusan', old.total - total, 'Pengurangan stok/rongsok. ' + k, a.pic);
    }
    return id;
  });
}

function api_deleteItem(a, id, ket) {
  need(a);
  return withLock(() => {
    const o = readInv().find(x => x.id === id); if (!o) throw new Error('Barang tidak ditemukan.');
    if (o.dipinjam > 0) throw new Error('Barang sedang dipinjam, tidak bisa dihapus.');
    logMut(id, o.nama, 'Penghapusan', o.total, ket || 'Dihapus / rongsok', a.pic);
    SS().getSheetByName(o.sheet).deleteRow(o.row);
    return true;
  });
}
