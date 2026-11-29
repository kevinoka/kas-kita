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
        return json_({ ok: true, kategori: kategori_(), transaksi: transaksi_() });
      case 'add':
        return json_(tambah_(p.items || [p.item]));
      case 'update':
        return json_(ubah_(p.item));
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
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, 9).getValues();
  const batas = new Date();
  batas.setMonth(batas.getMonth() - BULAN_DIAMBIL);
  batas.setDate(1);
  const tz = ss_().getSpreadsheetTimeZone();
  const out = [];
  rows.forEach((r, i) => {
    const tgl = r[0];
    if (!(tgl instanceof Date) || tgl < batas) return;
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
  return out;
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
