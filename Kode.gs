/*
  SERVER DATA argUMent (Google Apps Script)
  Tampilan website ada di GitHub Pages (index.html). File ini menyimpan datanya ke Google Sheets.

  Cara memasang (sekali saja, dari laptop):
  1. Buat Google Sheets baru di akun argUMent, lalu buka menu Ekstensi > Apps Script.
  2. Hapus isi Kode.gs bawaan, tempel seluruh isi file ini, lalu simpan.
  3. Pilih fungsi "siapkan" di bagian atas, klik Jalankan, lalu izinkan aksesnya.
     Tab "Pengaturan" di Google Sheets sekarang berisi kode pengurus.
  4. Klik Terapkan > Penerapan baru > jenis Aplikasi web.
     Jalankan sebagai: Saya.   Yang memiliki akses: Siapa saja.   Klik Terapkan.
  5. Salin URL aplikasi web (berakhiran /exec) ke ALAMAT_DATA di index.html.

  Kalau nanti file ini diubah: Terapkan > Kelola penerapan > ikon pensil > Versi baru > Terapkan.
  Jangan menulis kode pengurus di GitHub. Simpan hanya di tab "Pengaturan".
*/
function siapkan() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SKEMA).forEach(t => ambilSheet(ss, t, kolomTabel(t)));
  if (!ss.getSheetByName('Pengaturan')) {
    const p = ss.insertSheet('Pengaturan', 0), acak = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
    p.getRange(1, 1, 3, 3).setNumberFormat('@').setValues([
      ['pengaturan', 'isi', 'keterangan'],
      ['kode_pengurus', acak, 'Rahasia. Dipakai pengurus untuk menambah lomba, agenda, mentor, survei, dan membuka absensi.'],
      ['kode_akses', '', 'Isi kalau website baru untuk internal. Kosongkan kalau sudah dibuka untuk umum.']]);
    p.getRange(1, 1, 1, 3).setFontWeight('bold'); p.setFrozenRows(1); p.setColumnWidth(1, 150); p.setColumnWidth(2, 180); p.setColumnWidth(3, 560);
  }
}
function ambilSheet(ss, nama, kolom) {
  let s = ss.getSheetByName(nama);
  if (!s) {
    s = ss.insertSheet(nama, ss.getSheets().length);
    s.getRange(1, 1, s.getMaxRows(), kolom.length).setNumberFormat('@');
    s.getRange(1, 1, 1, kolom.length).setValues([kolom]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function bukaDb() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), simpanan = {};
  const sheet = t => ambilSheet(ss, t, kolomTabel(t));
  const aman = v => { v = String(v == null ? '' : v); return /^[=+\-@']/.test(v) ? ' ' + v : v; }; // cegah teks terbaca sebagai rumus
  const id = () => Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  const tulis = (t, baris, r) => {
    const s = sheet(t), kol = kolomTabel(t);
    if (baris > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 200);
    s.getRange(baris, 1, 1, kol.length).setNumberFormat('@').setValues([kol.map(k => aman(r[k]))]);
  };
  const nomorBaris = (t, i) => sheet(t).getDataRange().getDisplayValues().findIndex((v, n) => n > 0 && v[0] === i) + 1;
  const db = {
    id: id,
    baca: t => {
      if (simpanan[t]) return simpanan[t];
      const kol = kolomTabel(t), hasil = [];
      sheet(t).getDataRange().getDisplayValues().slice(1).forEach((v, n) => {
        if (!v.some(x => x.trim())) return;
        const r = {}; kol.forEach((k, i) => { r[k] = String(v[i] || '').trim(); });
        if (!r.id) { r.id = id(); sheet(t).getRange(n + 2, 1).setValue(r.id); } // baris yang diketik langsung di Sheets
        hasil.push(r);
      });
      return simpanan[t] = hasil;
    },
    tambah: (t, d, kini) => {
      const r = Object.assign({ id: id(), dibuat: kini }, d), isi = db.baca(t);
      tulis(t, sheet(t).getLastRow() + 1, r); isi.push(r); return r;
    },
    ubah: (t, i, d) => {
      const r = db.baca(t).find(x => x.id === i), b = nomorBaris(t, i);
      if (r && b) { Object.assign(r, d); tulis(t, b, r); }
    },
    hapus: (t, i) => {
      const b = nomorBaris(t, i);
      if (b) { if (sheet(t).getMaxRows() <= 2) sheet(t).insertRowAfter(2); sheet(t).deleteRow(b); }
      simpanan[t] = db.baca(t).filter(x => x.id !== i);
    },
    atur: k => {
      if (!simpanan._p) simpanan._p = ss.getSheetByName('Pengaturan').getDataRange().getDisplayValues();
      const b = simpanan._p.find(x => x[0].trim() === k); return b ? b[1].trim() : '';
    }
  };
  return db;
}
function api(teks) {
  const kunci = LockService.getScriptLock(); kunci.waitLock(25000);
  try {
    const hasil = proses(bukaDb(), JSON.parse(teks), Utilities.formatDate(new Date(), 'Asia/Makassar', 'yyyy-MM-dd HH:mm'));
    SpreadsheetApp.flush();
    return JSON.stringify(hasil);
  } finally { kunci.releaseLock(); }
}
function doPost(e) { // dipanggil oleh website di GitHub Pages
  return ContentService.createTextOutput(api(e.postData.contents)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { // kalau URL /exec dibuka langsung
  if (!SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Pengaturan')) siapkan();
  try { return HtmlService.createHtmlOutputFromFile('Index').setTitle('argUMent').addMetaTag('viewport', 'width=device-width, initial-scale=1'); }
  catch (x) { return ContentService.createTextOutput('Server data argUMent aktif. Salin alamat halaman ini ke ALAMAT_DATA di index.html.'); }
}

// ===== Aturan data argUMent (dipakai sama persis oleh website dan server) =====
// k = nama kolom, l = label, t = tipe, w = wajib, o = pilihan, m = panjang maksimum, h = keterangan
const PERAN_ATC = ['Debater', 'Juri / adjudicator', 'Pemateri', 'Moderator', 'MC', 'Timekeeper', 'LO', 'Dokumentasi', 'Lainnya'];
const SKEMA = {
  anggota: { nama: 'anggota', kolom: [
    { k: 'nama', l: 'Nama lengkap', t: 'teks', w: 1, m: 80 },
    { k: 'status', l: 'Kamu siapa?', t: 'pilih', w: 1, o: ['argUMenter', 'Umum'] },
    { k: 'angkatan', l: 'argUMenter ke berapa', t: 'angka' },
    { k: 'wa', l: 'Nomor WhatsApp', t: 'wa', w: 1 },
    { k: 'izin', l: 'Nomor saya boleh dilihat sesama argUMenter', t: 'cek' }] },
  prestasi: { nama: 'prestasi', milik: 1, kolom: [
    { k: 'lomba', l: 'Nama lomba', t: 'teks', w: 1 },
    { k: 'capaian', l: 'Capaian', t: 'teks', w: 1, m: 80, h: 'Misalnya Juara 1, Semifinalis, Best Speaker' },
    { k: 'tingkat', l: 'Tingkat', t: 'pilih', w: 1, o: ['Kampus', 'Daerah', 'Nasional', 'Internasional'] },
    { k: 'tahun', l: 'Tahun', t: 'angka', w: 1 },
    { k: 'tim', l: 'Rekan tim', t: 'teks', h: 'Boleh dikosongkan' },
    { k: 'link', l: 'Link bukti atau dokumentasi', t: 'link' }] },
  lomba: { nama: 'info lomba', anak: ['peserta', 'lombaId'], kolom: [
    { k: 'judul', l: 'Nama lomba', t: 'teks', w: 1 },
    { k: 'penyelenggara', l: 'Penyelenggara', t: 'teks', w: 1 },
    { k: 'tingkat', l: 'Tingkat', t: 'pilih', w: 1, o: ['Kampus', 'Daerah', 'Nasional', 'Internasional'] },
    { k: 'batas', l: 'Batas pendaftaran', t: 'tanggal', w: 1 },
    { k: 'mulai', l: 'Tanggal lomba', t: 'tanggal' },
    { k: 'biaya', l: 'Biaya', t: 'teks', m: 80, h: 'Misalnya Gratis atau Rp150.000 per tim' },
    { k: 'link', l: 'Link pendaftaran atau panduan', t: 'link' },
    { k: 'catatan', l: 'Catatan', t: 'panjang' }] },
  peserta: { nama: 'minat lomba', milik: 1, induk: ['lomba', 'lombaId'], kolom: [
    { k: 'peran', l: 'Ikut sebagai', t: 'pilih', w: 1, o: ['Debater', 'Juri / adjudicator', 'Lainnya'] },
    { k: 'tim', l: 'Kondisi tim', t: 'pilih', w: 1, o: ['Masih cari tim', 'Sudah ada tim'] },
    { k: 'catatan', l: 'Catatan', t: 'teks', h: 'Misalnya posisi yang dicari' }] },
  talent: { nama: 'talent ATC', milik: 1, kolom: [
    { k: 'peran', l: 'Mau jadi apa', t: 'pilih', w: 1, o: PERAN_ATC },
    { k: 'catatan', l: 'Pengalaman atau catatan', t: 'teks' }] },
  mentor: { nama: 'mentor', kolom: [
    { k: 'nama', l: 'Nama mentor', t: 'teks', w: 1, m: 80 },
    { k: 'bidang', l: 'Bisa membantu soal', t: 'teks', w: 1 },
    { k: 'wa', l: 'Nomor WhatsApp', t: 'wa', h: 'Isi setelah mentor mengizinkan' },
    { k: 'catatan', l: 'Waktu yang cocok dihubungi', t: 'teks' }] },
  agenda: { nama: 'agenda', anak: ['absensi', 'agendaId'], kolom: [
    { k: 'judul', l: 'Nama kegiatan', t: 'teks', w: 1 },
    { k: 'jenis', l: 'Jenis', t: 'pilih', w: 1, o: ['ATC', 'Latihan', 'Proker', 'Rapat'] },
    { k: 'mulai', l: 'Tanggal mulai', t: 'tanggal', w: 1 },
    { k: 'selesai', l: 'Tanggal selesai', t: 'tanggal', h: 'Kosongkan kalau hanya sehari' },
    { k: 'kepastian', l: 'Kepastian tanggal', t: 'pilih', w: 1, o: ['Perkiraan', 'Pasti'] },
    { k: 'tempat', l: 'Tempat dan jam', t: 'teks' },
    { k: 'absen', l: 'Absensi', t: 'pilih', w: 1, o: ['Belum dibuka', 'Dibuka', 'Ditutup'] },
    { k: 'kodeHadir', l: 'Kode hadir', t: 'teks', m: 20, h: 'Opsional. Sebutkan di lokasi supaya hanya yang datang bisa absen' },
    { k: 'catatan', l: 'Catatan', t: 'panjang' }] },
  absensi: { nama: 'absensi', milik: 1, induk: ['agenda', 'agendaId'], kolom: [
    { k: 'status', l: 'Kehadiran', t: 'pilih', w: 1, o: ['Hadir', 'Izin', 'Sakit'] },
    { k: 'catatan', l: 'Keterangan', t: 'teks', h: 'Hanya terlihat olehmu dan pengurus' }] },
  survei: { nama: 'survei', kolom: [
    { k: 'judul', l: 'Judul survei', t: 'teks', w: 1 },
    { k: 'jenis', l: 'Untuk', t: 'pilih', w: 1, o: ['Agenda berikutnya', 'Evaluasi'] },
    { k: 'link', l: 'Link survei', t: 'link', w: 1 },
    { k: 'batas', l: 'Diisi paling lambat', t: 'tanggal' },
    { k: 'catatan', l: 'Keterangan', t: 'teks' }] },
  video: { nama: 'video', milik: 1, kolom: [
    { k: 'judul', l: 'Judul video', t: 'teks', w: 1 },
    { k: 'jenis', l: 'Jenis', t: 'pilih', w: 1, o: ['Karya argUMenter', 'Rekap kegiatan'] },
    { k: 'link', l: 'Link video', t: 'link', w: 1, h: 'YouTube, Instagram, TikTok, atau Google Drive' },
    { k: 'catatan', l: 'Keterangan', t: 'teks' }] }
};
// Kolom di tiap tabel penyimpanan
function kolomTabel(t) {
  const s = SKEMA[t], awal = ['id', 'dibuat'];
  if (s.milik) awal.push('anggotaId', 'namaAnggota');
  if (s.induk) awal.push(s.induk[1], 'judulInduk');
  return awal.concat(s.kolom.map(c => c.k), t === 'anggota' ? ['token'] : []);
}
function gagal(pesan, sesi) { const e = new Error(pesan); e.argu = 1; e.sesi = sesi; throw e; }
function rapikanNomor(v) {
  let d = String(v || '').replace(/\D/g, '');
  if (d[0] === '0') d = '62' + d.slice(1); else if (d[0] === '8') d = '62' + d;
  return /^\d{10,15}$/.test(d) ? d : '';
}
function samaTeks(a, b) { const f = x => String(x || '').toLowerCase().replace(/\s+/g, ' ').trim(); return f(a) === f(b); }
function periksa(t, d) {
  const hasil = {};
  SKEMA[t].kolom.forEach(c => {
    let v = d[c.k];
    if (c.t === 'cek') { hasil[c.k] = v === true || v === 'Ya' ? 'Ya' : 'Tidak'; return; }
    v = String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]+/g, ' ').trim();
    if (!v) { if (c.w) gagal(c.l + ' belum diisi.'); hasil[c.k] = ''; return; }
    const maks = c.m || (c.t === 'panjang' ? 600 : c.t === 'link' ? 500 : 160);
    if (v.length > maks) gagal(c.l + ' terlalu panjang (maksimum ' + maks + ' karakter).');
    if (c.t === 'pilih' && c.o.indexOf(v) < 0) gagal(c.l + ' tidak sesuai pilihan.');
    if (c.t === 'angka' && !/^\d{1,4}$/.test(v)) gagal(c.l + ' harus berupa angka.');
    if (c.t === 'tanggal' && !/^\d{4}-\d{2}-\d{2}$/.test(v)) gagal(c.l + ' belum benar.');
    if (c.t === 'link' && !/^https:\/\/[^\s"'<>]+$/i.test(v)) gagal(c.l + ' harus diawali https://');
    if (c.t === 'wa') { v = rapikanNomor(v); if (!v) gagal(c.l + ' belum benar. Contoh: 081234567890'); }
    hasil[c.k] = v;
  });
  if (t === 'anggota') {
    if (hasil.status !== 'argUMenter') hasil.angkatan = '';
    else if (!hasil.angkatan) gagal('Isi kamu argUMenter ke berapa.');
  }
  if (t === 'agenda' && hasil.selesai && hasil.selesai < hasil.mulai) gagal('Tanggal selesai lebih awal dari tanggal mulai.');
  return hasil;
}
// Yang boleh dilihat seorang pengunjung
function lihat(db, saya, pengurus) {
  const bolehNomor = pengurus || saya.status === 'argUMenter', h = { pengurus: !!pengurus };
  h.saya = { id: saya.id, nama: saya.nama, status: saya.status, angkatan: saya.angkatan, wa: saya.wa, izin: saya.izin };
  h.anggota = db.baca('anggota').map(a => ({ id: a.id, dibuat: a.dibuat, nama: a.nama, status: a.status, angkatan: a.angkatan,
    wa: pengurus || a.id === saya.id || (bolehNomor && a.izin === 'Ya') ? a.wa : '' }));
  Object.keys(SKEMA).forEach(t => {
    if (t === 'anggota') return;
    h[t] = db.baca(t).map(r => {
      const x = Object.assign({}, r);
      if (t === 'agenda') { x.pakaiKode = !!x.kodeHadir; if (!pengurus) delete x.kodeHadir; }
      if (t === 'absensi' && !pengurus && x.anggotaId !== saya.id) delete x.catatan;
      if (t === 'mentor' && !bolehNomor) x.wa = '';
      return x;
    });
  });
  return h;
}
function jalankan(db, q, kini) {
  const aksi = q.aksi, isi = q.data || {};
  if (aksi === 'info') return { butuhKode: !!db.atur('kode_akses') };
  if (aksi === 'daftar') {
    const d = periksa('anggota', isi), ada = db.baca('anggota').find(x => x.wa === d.wa);
    if (ada) {
      if (!samaTeks(ada.nama, d.nama)) gagal('Nomor ini sudah terdaftar dengan nama lain. Pakai nama yang sama seperti waktu pertama mengisi.');
      return Object.assign({ token: ada.token }, lihat(db, ada, false));
    }
    const perlu = db.atur('kode_akses');
    if (perlu && !samaTeks(perlu, isi.kodeAkses)) gagal('Kode akses belum cocok. Tanyakan ke pengurus argUMent.');
    d.token = db.id() + db.id();
    const baru = db.tambah('anggota', d, kini);
    return Object.assign({ token: baru.token }, lihat(db, baru, false));
  }
  const saya = q.token && db.baca('anggota').find(x => x.token === q.token);
  if (!saya) gagal('Isi data diri dulu untuk masuk.', 1);
  const kunci = db.atur('kode_pengurus'), pengurus = !!kunci && q.kode === kunci;
  if (aksi === 'pengurus' && !pengurus) gagal('Kode pengurus belum cocok.');
  if (aksi === 'profil') {
    const d = periksa('anggota', isi);
    if (db.baca('anggota').some(x => x.wa === d.wa && x.id !== saya.id)) gagal('Nomor ini sudah dipakai anggota lain.');
    db.ubah('anggota', saya.id, d); Object.assign(saya, d);
  } else if (aksi === 'simpan') simpan(db, saya, pengurus, q, isi, kini);
  else if (aksi === 'hapus') {
    if (!Object.prototype.hasOwnProperty.call(SKEMA, q.t)) gagal('Data tidak dikenal.');
    const r = db.baca(q.t).find(x => x.id === q.id);
    if (!r) gagal('Data ini sudah tidak ada.');
    const diri = q.t === 'anggota' && r.id === saya.id;
    if (!pengurus && !diri && !(SKEMA[q.t].milik && r.anggotaId === saya.id)) gagal('Hanya pemilik atau pengurus yang bisa menghapus ini.');
    const anak = SKEMA[q.t].anak;
    if (anak) db.baca(anak[0]).filter(x => x[anak[1]] === r.id).forEach(x => db.hapus(anak[0], x.id));
    if (q.t === 'anggota') Object.keys(SKEMA).filter(t => SKEMA[t].milik).forEach(t => db.baca(t).filter(x => x.anggotaId === r.id).forEach(x => db.hapus(t, x.id)));
    db.hapus(q.t, r.id);
    if (diri) return { keluar: 1 };
  } else if (aksi !== 'muat' && aksi !== 'pengurus') gagal('Perintah tidak dikenal.');
  return lihat(db, saya, pengurus);
}
function simpan(db, saya, pengurus, q, isi, kini) {
  const t = q.t;
  if (!Object.prototype.hasOwnProperty.call(SKEMA, t) || t === 'anggota') gagal('Data tidak dikenal.');
  const s = SKEMA[t], d = periksa(t, isi);
  let lama = q.id ? db.baca(t).find(x => x.id === q.id) : null;
  if (q.id && !lama) gagal('Data ini sudah tidak ada.');
  if (!s.milik && !pengurus) gagal('Bagian ini hanya bisa diisi pengurus.');
  if (t === 'video' && d.jenis === 'Rekap kegiatan' && !pengurus) gagal('Rekap kegiatan diisi oleh pengurus. Pilih Karya argUMenter.');
  if (s.induk) {
    const induk = db.baca(s.induk[0]).find(x => x.id === isi[s.induk[1]]);
    if (!induk) gagal('Kegiatan atau lombanya sudah tidak ada.');
    if (t === 'absensi') {
      if (induk.absen !== 'Dibuka') gagal('Absensi kegiatan ini sedang tidak dibuka.');
      if (induk.kodeHadir && d.status === 'Hadir' && !samaTeks(induk.kodeHadir, isi.kode)) gagal('Kode hadir belum cocok.');
    }
    d[s.induk[1]] = induk.id; d.judulInduk = induk.judul;
    lama = db.baca(t).find(x => x[s.induk[1]] === induk.id && x.anggotaId === saya.id) || null; // satu orang satu isian
  }
  if (t === 'talent' && !lama) lama = db.baca(t).find(x => x.anggotaId === saya.id && x.peran === d.peran) || null;
  if (lama) {
    if (s.milik && !pengurus && lama.anggotaId !== saya.id) gagal('Hanya pemilik atau pengurus yang bisa mengubah ini.');
    db.ubah(t, lama.id, d);
  } else {
    if (s.milik) { d.anggotaId = saya.id; d.namaAnggota = saya.nama; }
    db.tambah(t, d, kini);
  }
}
function proses(db, q, kini) {
  try { return Object.assign({ ok: 1 }, jalankan(db, q, kini)); }
  catch (e) { if (e.argu) return { ok: 0, pesan: e.message, sesi: e.sesi || 0 }; throw e; }
}
