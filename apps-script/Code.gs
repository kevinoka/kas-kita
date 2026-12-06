/**
 * API kecil untuk aplikasi "Kas Kita".
 * Ditempel di Google Sheet "Catatan Keuangan" lewat Extensions > Apps Script.
 *
 * Ganti PIN di bawah sebelum deploy. PIN ini yang nanti diketik di aplikasi.
 */
const PIN = 'GANTI_PIN_INI';

const SHEET_TRANSAKSI = 'Transaksi';
const SHEET_KATEGORI = 'Kategori';
const BULAN_DIAMBIL = 13; // riwayat yang dikirim ke aplikasi
const SHEET_INVESTASI = 'Investasi';
const FAKTOR_EMAS_DEFAULT = 10000 / 28490; // perkiraan sebelum dikalibrasi

function doGet(e) {
  return handle_((e && e.parameter) || {});
}

/**
 * Jalankan fungsi ini dari editor (pilih cekKoneksi lalu Run) untuk mengecek
 * skrip bisa membaca sheet. Hasilnya muncul di Execution log.
 */
function cekKoneksi() {
  const ss = ss_();
  if (!ss) throw new Error('Skrip ini belum terikat ke Google Sheet. Buka lewat Ekstensi > Apps Script dari sheet Catatan Keuangan.');
  Logger.log('Sheet: ' + ss.getName());
  Logger.log('Kategori: ' + kategori_().length + ', transaksi 13 bulan terakhir: ' + transaksi_().length);
}

function doPost(e) {
  let body = {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ ok: false, error: 'Format permintaan tidak valid' });
  }
  return handle_(body);
}

function handle_(p) {
  if (!p.pin || String(p.pin) !== PIN) {
    Utilities.sleep(800);
    return json_({ ok: false, error: 'PIN salah' });
  }
  try {
    switch (p.action) {
      case 'ping':
        return json_({ ok: true });
      case 'data':
        const tr = transaksi_();
        return json_({ ok: true, kategori: kategori_(), transaksi: tr.list, saldoAwal: saldoAwalSheet_() + tr.sebelum, investasi: investasi_() });
      case 'add':
        return json_(tambah_(p.items || [p.item]));
      case 'update':
        return json_(ubah_(p.item));
      case 'invSave':
        return json_(invSave_(p.item));
      case 'invDelete':
        return json_(invDelete_(p.id));
      case 'delete':
        return json_(hapus_(p.id));
      default:
        return json_({ ok: false, error: 'Aksi tidak dikenal' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function kategori_() {
  const sh = ss_().getSheetByName(SHEET_KATEGORI);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 2).getValues()
    .filter(r => r[0] && r[1])
    .map(r => ({ nama: String(r[0]), jenis: String(r[1]) }));
}

function lastDataRow_(sh) {
  const col = sh.getRange('A:A').getValues();
  for (let i = col.length - 1; i >= 0; i--) {
    if (col[i][0] !== '' && col[i][0] !== null) return i + 1;
  }
  return 1;
}

function transaksi_() {
  const sh = ss_().getSheetByName(SHEET_TRANSAKSI);
  const last = lastDataRow_(sh);
  if (last < 2) return { list: [], sebelum: 0 };
  const rows = sh.getRange(2, 1, last - 1, 9).getValues();
  let sebelum = 0;
  const batas = new Date();
  batas.setMonth(batas.getMonth() - BULAN_DIAMBIL);
  batas.setDate(1);
  const tz = ss_().getSpreadsheetTimeZone();
  const out = [];
  rows.forEach((r, i) => {
    const tgl = r[0];
    if (!(tgl instanceof Date)) return;
    if (tgl < batas) { sebelum += kasDelta_(String(r[1]), String(r[2]), Number(r[4]) || 0); return; }
    out.push({
      row: i + 2,
      tanggal: Utilities.formatDate(tgl, tz, 'yyyy-MM-dd'),
      jenis: String(r[1] || ''),
      kategori: String(r[2] || ''),
      keterangan: String(r[3] || ''),
      jumlah: Number(r[4]) || 0,
      metode: String(r[5] || ''),
      oleh: String(r[7] || ''),
      id: String(r[8] || '')
    });
  });
  return { list: out, sebelum: sebelum };
}

// Perubahan saldo kas: beli investasi mengurangi, jual investasi menambah, top up netral.
function kasDelta_(jenis, kategori, jumlah) {
  if (jenis === 'Pemasukan') return jumlah;
  if (jenis === 'Pengeluaran') return -jumlah;
  if (jenis === 'Transfer') {
    if (/beli investasi/i.test(kategori)) return -jumlah;
    if (/jual investasi/i.test(kategori)) return jumlah;
  }
  return 0;
}

// Saldo sebelum mulai mencatat, dari sel "Saldo awal" di tab Ringkasan.
function saldoAwalSheet_() {
  const sh = ss_().getSheetByName('Ringkasan');
  if (!sh) return 0;
  const v = sh.getRange('B3').getValue();
  return typeof v === 'number' ? v : 0;
}

function tambah_(items) {
  const valid = ['Pemasukan', 'Pengeluaran', 'Transfer'];
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = ss_().getSheetByName(SHEET_TRANSAKSI);
    const sudahAda = {};
    const last = lastDataRow_(sh);
    if (last >= 2) {
      sh.getRange(2, 9, last - 1, 1).getValues().forEach(r => { if (r[0]) sudahAda[r[0]] = true; });
    }
    const baru = [];
    items.forEach(it => {
      if (!it || !it.id || sudahAda[it.id]) return; // cegah dobel saat kirim ulang offline
      if (valid.indexOf(it.jenis) < 0) throw new Error('Jenis tidak valid');
      const jumlah = Number(it.jumlah);
      if (!(jumlah > 0)) throw new Error('Jumlah harus lebih dari 0');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(it.tanggal))) throw new Error('Tanggal tidak valid');
      const tgl = Utilities.parseDate(String(it.tanggal), ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
      baru.push([tgl, it.jenis, String(it.kategori || ''), String(it.keterangan || '').slice(0, 200),
        jumlah, String(it.metode || ''), null, String(it.oleh || ''), String(it.id)]);
      sudahAda[it.id] = true;
    });
    if (baru.length) {
      const start = last + 1;
      // kolom G diisi ARRAYFORMULA, jadi ditulis terpisah A:F dan H:I
      sh.getRange(start, 1, baru.length, 6).setValues(baru.map(r => r.slice(0, 6)));
      sh.getRange(start, 8, baru.length, 2).setValues(baru.map(r => r.slice(7, 9)));
    }
    return { ok: true, ditambah: baru.length };
  } finally {
    lock.releaseLock();
  }
}

function cekItem_(it) {
  if (['Pemasukan', 'Pengeluaran', 'Transfer'].indexOf(it.jenis) < 0) throw new Error('Jenis tidak valid');
  if (!(Number(it.jumlah) > 0)) throw new Error('Jumlah harus lebih dari 0');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(it.tanggal))) throw new Error('Tanggal tidak valid');
  const tgl = Utilities.parseDate(String(it.tanggal), ss_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return [tgl, it.jenis, String(it.kategori || ''), String(it.keterangan || '').slice(0, 200), Number(it.jumlah), String(it.metode || '')];
}

function ubah_(it) {
  if (!it || !it.id) return { ok: false, error: 'ID kosong' };
  const baris = cekItem_(it);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = ss_().getSheetByName(SHEET_TRANSAKSI);
    const last = lastDataRow_(sh);
    if (last < 2) return { ok: false, error: 'Transaksi tidak ditemukan' };
    const ids = sh.getRange(2, 9, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(it.id)) {
        sh.getRange(i + 2, 1, 1, 6).setValues([baris]);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Transaksi tidak ditemukan' };
  } finally {
    lock.releaseLock();
  }
}

function hapus_(id) {
  if (!id) return { ok: false, error: 'ID kosong' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = ss_().getSheetByName(SHEET_TRANSAKSI);
    const last = lastDataRow_(sh);
    if (last < 2) return { ok: false, error: 'Transaksi tidak ditemukan' };
    const ids = sh.getRange(2, 9, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(id)) {
        sh.deleteRow(i + 2);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Transaksi tidak ditemukan' };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- investasi ---------- */
function investasi_() {
  const sh = ss_().getSheetByName(SHEET_INVESTASI);
  if (!sh) return [];
  const last = lastDataRow_(sh);
  if (last < 2) return [];
  const tz = ss_().getSpreadsheetTimeZone();
  return sh.getRange(2, 1, last - 1, 13).getValues()
    .filter(r => r[0] && r[1])
    .map(r => ({
      id: String(r[0]), jenis: String(r[1]), aplikasi: String(r[2] || ''), kode: String(r[3] || ''),
      jumlah: Number(r[4]) || 0, modal: Number(r[5]) || 0, manual: Number(r[6]) || 0, pemilik: String(r[7] || ''),
      diperbarui: r[8] instanceof Date ? Utilities.formatDate(r[8], tz, 'yyyy-MM-dd') : '',
      harga: typeof r[9] === 'number' ? r[9] : null,
      nilai: typeof r[10] === 'number' ? r[10] : null,
      produk: String(r[12] || '')
    }));
}

function invSave_(it) {
  if (!it || !it.id) return { ok: false, error: 'ID kosong' };
  if (['Emas', 'Saham', 'Reksadana', 'Obligasi'].indexOf(it.jenis) < 0) throw new Error('Jenis investasi tidak valid');
  const kode = String(it.kode || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (it.jenis === 'Saham' && !/^[A-Z]{4}$/.test(kode)) throw new Error('Kode saham harus 4 huruf, misalnya BBCA');
  const jumlah = Number(it.jumlah) || 0, modal = Number(it.modal) || 0, manual = Number(it.manual) || 0, acuanBaru = Number(it.acuanBaru) || 0;
  if (jumlah < 0 || modal < 0 || manual < 0) throw new Error('Angka tidak boleh negatif');
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = ss_().getSheetByName(SHEET_INVESTASI);
    if (!sh) throw new Error('Tab Investasi tidak ditemukan');
    const last = lastDataRow_(sh);
    let row = 0;
    if (last >= 2) {
      const ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(it.id)) { row = i + 2; break; }
    }
    if (!row) row = Math.max(last, 1) + 1;
    let faktor = sh.getRange(row, 12).getValue();
    const manualJenis = it.jenis === 'Reksadana' || it.jenis === 'Obligasi';
    const produk = manualJenis ? String(it.produk || '').slice(0, 40) : '';
    let g = manualJenis ? manual : (sh.getRange(row, 7).getValue() || '');
    if (it.jenis === 'Emas') {
      if (acuanBaru > 0) {
        const live = sh.getRange('O1').getValue();
        if (typeof live === 'number' && live > 0) faktor = acuanBaru / live;
        g = acuanBaru;
      }
      if (typeof faktor !== 'number' || !(faktor > 0)) faktor = FAKTOR_EMAS_DEFAULT;
    } else {
      faktor = '';
      if (it.jenis === 'Saham') g = '';
    }
    sh.getRange(row, 1, 1, 9).setValues([[String(it.id), it.jenis, String(it.aplikasi || ''), kode, jumlah, modal, g, String(it.pemilik || ''), new Date()]]);
    const f = it.jenis === 'Saham'
      ? ['=GOOGLEFINANCE("IDX:"&D' + row + ')', '=E' + row + '*100*J' + row]
      : it.jenis === 'Emas'
        ? ['=O$1*L' + row, '=E' + row + '*J' + row]
        : ['', '=G' + row];
    sh.getRange(row, 10, 1, 2).setFormulas([f]);
    sh.getRange(row, 12, 1, 2).setValues([[faktor, produk]]);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function invDelete_(id) {
  if (!id) return { ok: false, error: 'ID kosong' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = ss_().getSheetByName(SHEET_INVESTASI);
    const last = lastDataRow_(sh);
    if (last < 2) return { ok: false, error: 'Aset tidak ditemukan' };
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(id)) { sh.getRange(i + 2, 1, 1, 13).clearContent(); return { ok: true }; }
    }
    return { ok: false, error: 'Aset tidak ditemukan' };
  } finally {
    lock.releaseLock();
  }
}
