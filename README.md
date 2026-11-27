# Kas Kita: cara pasang

Isi paket:
- `apps-script/Code.gs`: jembatan antara aplikasi dan Google Sheet "Catatan Keuangan".
- `web/`: aplikasinya (index.html, config.js, sw.js, manifest.json, ikon). Folder ini yang diupload ke hosting.

## 1. Pasang Apps Script (sekali saja)

1. Buka Google Sheet **Catatan Keuangan**, lalu pilih menu **Ekstensi → Apps Script**.
2. Hapus semua isi `Code.gs` di editor, lalu tempel isi `apps-script/Code.gs`.
3. Di baris paling atas, ganti `GANTI_PIN_INI` dengan PIN pilihan kalian. Pakai minimal 6 digit dan jangan tanggal lahir. Simpan dengan Ctrl+S.
4. Klik **Terapkan (Deploy) → Deployment baru**. Di ikon roda gigi, pilih **Aplikasi web**, lalu isi:
   - Jalankan sebagai: **Saya**
   - Yang memiliki akses: **Siapa saja**
5. Klik **Terapkan**, lalu **Beri akses**. Pilih akun Google kamu. Kalau muncul "Google belum memverifikasi aplikasi ini", klik **Lanjutan → Buka (tidak aman)**. Itu wajar, karena skrip ini buatan kamu sendiri.
6. Salin **URL aplikasi web** yang berakhiran `/exec`.

"Siapa saja" di sini artinya alamatnya bisa dipanggil tanpa login Google. Isi sheet tetap tidak bisa dibaca atau diubah tanpa PIN yang benar.

## 2. Isi config.js

Buka `web/config.js`, lalu tempel URL tadi di `apiUrl`:

```js
apiUrl: 'https://script.google.com/macros/s/AKfy.../exec',
```

Jangan taruh PIN di file ini. PIN cuma diketik di HP masing-masing.

## 3. Upload ke hosting

Caranya sama seperti Cerita Kita:
- **GitHub Pages:** bikin repo baru, misalnya `kas-kita`, lalu upload semua isi folder `web/`. Buka **Settings → Pages**, pilih branch `main` dan folder `/root`.
- Atau **Netlify Drop:** seret folder `web/` ke app.netlify.com/drop.

Repo publik aman, karena di dalamnya tidak ada PIN dan tidak ada data keuangan.

## 4. Pasang di iPhone (kamu dan Nanda)

1. Buka link GitHub Pages atau Netlify di **Safari**.
2. Ketuk **Bagikan → Tambahkan ke Layar Utama**.
3. Buka dari ikon Kas Kita, pilih nama (Kevin atau Nanda), lalu masukkan PIN.

## Catatan

- **Offline:** transaksi yang dicatat tanpa sinyal ditandai "belum terkirim", lalu otomatis terkirim begitu online. Kalau aplikasi terkirim dua kali, tidak akan dobel.
- **Kategori baru:** tambah baris di tab **Kategori** di Sheets, lalu ketuk Sinkron di aplikasi.
- **Hapus transaksi:** bisa dari aplikasi untuk transaksi yang dicatat lewat aplikasi. Baris yang diketik langsung di Sheets dihapus dari Sheets.
- **Ganti PIN:** ubah di `Code.gs`, lalu pilih **Terapkan → Kelola deployment → Edit (ikon pensil) → Versi: Versi baru → Terapkan**. URL-nya tetap sama. Setelah itu kedua HP akan diminta login ulang.
- **Kalau Code.gs diubah**, perubahan baru berlaku setelah deploy versi baru seperti langkah di atas.
