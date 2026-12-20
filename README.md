# Website argUMent

Website komunitas debat argUMent: pendataan anggota, info lomba, prestasi, ATC, kalender proker, absensi, survei, dan video.

| File | Tempatnya |
| --- | --- |
| `index.html` | GitHub, tampil lewat GitHub Pages |
| `Kode.gs` | Disalin ke Google Apps Script, menyimpan data ke Google Sheets |

## 1. Siapkan penyimpanan data

1. Buat Google Sheets baru, lalu buka **Ekstensi > Apps Script**.
2. Hapus isi bawaan, tempel seluruh isi `Kode.gs`, lalu simpan.
3. Pilih fungsi `siapkan`, klik **Jalankan**, lalu izinkan aksesnya.
4. Klik **Terapkan > Penerapan baru > Aplikasi web**. Jalankan sebagai **Saya**, akses **Siapa saja**.
5. Salin URL yang berakhiran `/exec`.

## 2. Sambungkan website

Buka `index.html` di GitHub, klik ikon pensil, cari `ALAMAT_DATA`, lalu tempel URL tadi di antara tanda kutip:

```js
const ALAMAT_DATA = 'https://script.google.com/macros/s/.../exec';
```

Klik **Commit changes**. Selama `ALAMAT_DATA` kosong, website berjalan dalam mode coba dengan data contoh.

## 3. Nyalakan GitHub Pages

**Settings > Pages > Deploy from a branch**, pilih `main` dan `/ (root)`, lalu **Save**. Beberapa menit kemudian website tampil di `https://NAMA-AKUN.github.io/NAMA-REPOSITORI/`.

## Mengelola

- Kode pengurus ada di tab **Pengaturan** di Google Sheets. Jangan ditulis di GitHub, karena repositori publik bisa dibaca siapa saja.
- Isi `kode_akses` di tab yang sama kalau website baru untuk internal. Kosongkan kalau sudah dibuka untuk umum.
- Warna bisa diganti di baris `:root` di bagian atas `index.html`: `--biru`, `--tomat`, dan `--muda`.
- Kalau `Kode.gs` diubah, tempel lagi di Apps Script lalu **Kelola penerapan > ikon pensil > Versi baru > Terapkan**. URL-nya tetap sama.
