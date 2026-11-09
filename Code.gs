/**
 * Ujian Online CBT — soal pilihan ganda, timer, acak soal, nilai otomatis, analisis butir.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>            halaman siswa
 *   <url web app>?page=guru  dashboard guru (password)
 */

var SH = { cfg: 'Pengaturan', soal: 'Soal', peserta: 'Peserta', hasil: 'Hasil' };
var KOL_SOAL = ['No', 'Pertanyaan', 'A', 'B', 'C', 'D', 'Kunci', 'Gambar (URL)', 'Bobot'];
var KOL_HASIL = ['Mulai', 'Selesai', 'NIS', 'Nama', 'Kelas', 'Benar', 'Salah', 'Kosong', 'Nilai', 'Pelanggaran', 'Jawaban'];
var TZ = 'Asia/Jakarta';
var OPSI = ['A', 'B', 'C', 'D'];

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'guru' ? 'Guru' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Guru' ? 'Guru · ' : '') + (cfg.nama_ujian || 'Ujian Online'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(nama) { return HtmlService.createHtmlOutputFromFile(nama).getContent(); }

// ========================= Setup =========================

function setup() {
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  if (cfg.getLastRow() === 0) {
    var isi = [
      ['Kunci', 'Nilai', 'Keterangan'],
      ['nama_ujian', 'Ulangan Harian IPA Kelas 8', 'Judul ujian'],
      ['mata_pelajaran', 'IPA', ''],
      ['nama_guru', 'Bu Laras', ''],
      ['durasi_menit', '30', 'Lama ujian (menit)'],
      ['token_ujian', 'IPA8A', 'Kode yang dibagikan guru saat ujian dimulai'],
      ['ujian_dibuka', 'YA', 'YA / TIDAK'],
      ['acak_soal', 'YA', 'Urutan soal diacak per siswa'],
      ['acak_opsi', 'YA', 'Urutan pilihan A-D diacak per siswa'],
      ['tampilkan_nilai', 'YA', 'Siswa melihat nilai setelah selesai'],
      ['tampilkan_pembahasan', 'YA', 'Siswa melihat jawaban benar setelah selesai'],
      ['kkm', '75', 'Nilai ketuntasan minimal'],
      ['batas_pelanggaran', '3', 'Ujian otomatis dikumpulkan setelah sekian kali keluar tab (0 = tidak dibatasi)'],
      ['password_guru', 'guru123', 'WAJIB DIGANTI. Untuk ?page=guru'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#1e1033').setFontColor('#ffffff');
    cfg.setFrozenRows(1);
  }
  var heads = [[SH.soal, KOL_SOAL], [SH.peserta, ['NIS', 'Nama', 'Kelas']], [SH.hasil, KOL_HASIL]];
  heads.forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#1e1033').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.peserta).getRange('A:A').setNumberFormat('@');
  ss.getSheetByName(SH.hasil).getRange('A:E').setNumberFormat('@');
  ss.getSheetByName(SH.hasil).getRange('K:K').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan dan Soal, lalu Deploy sebagai Web app.';
}

// ========================= Data =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg), cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) cfg[String(r[0]).trim()] = String(r[1]).trim(); });
  return cfg;
}

function ya_(v) { return String(v || '').toUpperCase() === 'YA'; }

function bacaSoal_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.soal);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_SOAL.length).getValues()
    .filter(function (r) { return String(r[1]).trim() && OPSI.indexOf(String(r[6]).trim().toUpperCase()) >= 0; })
    .map(function (r, i) {
      return {
        id: 'S' + (i + 1), no: Number(r[0]) || i + 1, tanya: String(r[1]),
        opsi: { A: String(r[2]), B: String(r[3]), C: String(r[4]), D: String(r[5]) },
        kunci: String(r[6]).trim().toUpperCase(),
        gambar: /^https:\/\//.test(String(r[7])) ? String(r[7]) : '',
        bobot: Number(r[8]) > 0 ? Number(r[8]) : 1,
      };
    });
}

function bacaPeserta_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.peserta);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().filter(function (r) { return r[0]; })
    .map(function (r) { return { nis: String(r[0]).trim(), nama: String(r[1]).trim(), kelas: String(r[2]).trim() }; });
}

function bacaHasil_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.hasil);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_HASIL.length).getValues().filter(function (r) { return r[2]; }).map(function (r, i) {
    return { baris: i + 2, mulai: String(r[0]), selesai: String(r[1]), nis: String(r[2]), nama: String(r[3]), kelas: String(r[4]), benar: Number(r[5]), salah: Number(r[6]), kosong: Number(r[7]), nilai: Number(r[8]), pelanggaran: Number(r[9]), jawaban: String(r[10] || '{}') };
  });
}

function waktu_(ms) { return Utilities.formatDate(new Date(ms || Date.now()), TZ, 'yyyy-MM-dd HH:mm:ss'); }

function acak_(arr, seed) {
  var a = arr.slice(), s = seed;
  for (var i = a.length - 1; i > 0; i--) {
    s = (Math.imul(s, 1103515245) + 12345) >>> 0;
    var j = s % (i + 1), t = a[i]; a[i] = a[j]; a[j] = t;
  }
  return a;
}

function seed_(teks) { var h = 7; for (var i = 0; i < teks.length; i++) h = (h * 31 + teks.charCodeAt(i)) % 2147483647; return h; }

// ========================= Siswa =========================

function getInfo() {
  var cfg = bacaPengaturan_(), soal = bacaSoal_();
  return {
    nama: cfg.nama_ujian || 'Ujian Online', mapel: cfg.mata_pelajaran || '', guru: cfg.nama_guru || '',
    durasi: Number(cfg.durasi_menit) || 30, jumlahSoal: soal.length, dibuka: ya_(cfg.ujian_dibuka) && soal.length > 0,
    pakaiDaftar: bacaPeserta_().length > 0, batasPelanggaran: Number(cfg.batas_pelanggaran) || 0,
  };
}

/** Mulai (atau lanjutkan) ujian. Soal dikirim tanpa kunci jawaban. */
function mulaiUjian(data) {
  var cfg = bacaPengaturan_();
  if (!ya_(cfg.ujian_dibuka)) throw new Error('Ujian belum dibuka oleh guru.');
  if (String(data.token || '').trim().toUpperCase() !== String(cfg.token_ujian || '').toUpperCase()) throw new Error('Token ujian salah. Tanyakan ke guru.');
  var nis = String(data.nis || '').trim(), nama = String(data.nama || '').trim().replace(/\s+/g, ' '), kelas = String(data.kelas || '').trim();
  if (!/^[\w\-]{3,20}$/.test(nis)) throw new Error('NIS tidak valid.');
  var daftar = bacaPeserta_();
  if (daftar.length) {
    var p = daftar.filter(function (x) { return x.nis === nis; })[0];
    if (!p) throw new Error('NIS tidak terdaftar di ujian ini.');
    nama = p.nama; kelas = p.kelas;
  }

  if (bacaHasil_().some(function (h) { return h.nis === nis; })) throw new Error('NIS ini sudah mengumpulkan ujian.');

  var cache = CacheService.getScriptCache(), key = 'sesi_' + nis;
  var sesi = JSON.parse(cache.get(key) || 'null');
  var durasi = Number(cfg.durasi_menit) || 30;
  if (!sesi && !daftar.length && (nama.length < 3 || !kelas)) throw new Error('Isi nama lengkap dan kelas.');
  if (!sesi) sesi = { nis: nis, nama: nama, kelas: kelas, mulai: Date.now(), jawaban: {}, ragu: {}, pelanggaran: 0 };
  cache.put(key, JSON.stringify(sesi), Math.min(21600, durasi * 60 + 1800));

  var semua = bacaSoal_(), s = seed_(nis + cfg.token_ujian);
  var urut = ya_(cfg.acak_soal) ? acak_(semua, s) : semua;
  return {
    token: buatToken_('siswa.' + nis, durasi + 30), nama: sesi.nama, kelas: sesi.kelas,
    sisaDetik: Math.max(0, Math.round((sesi.mulai + durasi * 60000 - Date.now()) / 1000)),
    jawaban: sesi.jawaban, ragu: sesi.ragu, pelanggaran: sesi.pelanggaran,
    soal: urut.map(function (q, i) {
      var opsi = ya_(cfg.acak_opsi) ? acak_(OPSI, s + i * 97) : OPSI;
      return { id: q.id, tanya: q.tanya, gambar: q.gambar, opsi: opsi.map(function (k) { return { k: k, teks: q.opsi[k] }; }) };
    }),
  };
}

function sesi_(token) {
  var nis = cekToken_(token, 'siswa');
  var sesi = JSON.parse(CacheService.getScriptCache().get('sesi_' + nis) || 'null');
  if (!sesi) throw new Error('Sesi ujian berakhir. Masuk lagi dengan NIS yang sama.');
  return sesi;
}

function simpanSesi_(sesi) {
  var durasi = Number(bacaPengaturan_().durasi_menit) || 30;
  CacheService.getScriptCache().put('sesi_' + sesi.nis, JSON.stringify(sesi), Math.min(21600, durasi * 60 + 1800));
}

/** Autosave tiap jawaban. */
function simpanJawaban(token, id, pilihan, ragu) {
  var sesi = sesi_(token);
  var durasi = Number(bacaPengaturan_().durasi_menit) || 30;
  if (Date.now() > sesi.mulai + (durasi * 60 + 30) * 1000) throw new Error('Waktu ujian sudah habis.');
  if (!/^S\d+$/.test(String(id))) throw new Error('Soal tidak valid.');
  if (pilihan && OPSI.indexOf(pilihan) < 0) throw new Error('Pilihan tidak valid.');
  if (pilihan) sesi.jawaban[id] = pilihan; else delete sesi.jawaban[id];
  if (ragu) sesi.ragu[id] = true; else delete sesi.ragu[id];
  simpanSesi_(sesi);
  return Object.keys(sesi.jawaban).length;
}

function catatPelanggaran(token) {
  var sesi = sesi_(token);
  sesi.pelanggaran = (sesi.pelanggaran || 0) + 1;
  simpanSesi_(sesi);
  var batas = Number(bacaPengaturan_().batas_pelanggaran) || 0;
  return { jumlah: sesi.pelanggaran, paksaSelesai: batas > 0 && sesi.pelanggaran >= batas };
}

/** Kumpulkan: nilai dihitung di server dari jawaban yang tersimpan. */
function kumpulkan(token) {
  var sesi = sesi_(token), cfg = bacaPengaturan_(), soal = bacaSoal_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var hasil;
  try {
    if (bacaHasil_().some(function (h) { return h.nis === sesi.nis; })) throw new Error('Ujian ini sudah dikumpulkan.');
    var benar = 0, salah = 0, kosong = 0, skor = 0, total = 0;
    soal.forEach(function (q) {
      total += q.bobot;
      var j = sesi.jawaban[q.id];
      if (!j) kosong++; else if (j === q.kunci) { benar++; skor += q.bobot; } else salah++;
    });
    var nilai = total ? Math.round(skor / total * 1000) / 10 : 0;
    SpreadsheetApp.getActive().getSheetByName(SH.hasil).appendRow([
      waktu_(sesi.mulai), waktu_(), sesi.nis, sesi.nama, sesi.kelas, benar, salah, kosong, nilai, sesi.pelanggaran || 0, JSON.stringify(sesi.jawaban),
    ]);
    SpreadsheetApp.flush();
    hasil = { benar: benar, salah: salah, kosong: kosong, nilai: nilai, jumlah: soal.length };
  } finally {
    lock.releaseLock();
  }
  CacheService.getScriptCache().remove('sesi_' + sesi.nis);
  var out = { nama: sesi.nama, tampilNilai: ya_(cfg.tampilkan_nilai), kkm: Number(cfg.kkm) || 0 };
  if (out.tampilNilai) { out.benar = hasil.benar; out.salah = hasil.salah; out.kosong = hasil.kosong; out.nilai = hasil.nilai; out.jumlah = hasil.jumlah; }
  if (ya_(cfg.tampilkan_pembahasan)) {
    out.pembahasan = soal.map(function (q) { return { tanya: q.tanya, kunci: q.kunci, teksKunci: q.opsi[q.kunci], jawab: sesi.jawaban[q.id] || '', teksJawab: q.opsi[sesi.jawaban[q.id]] || '' }; });
  }
  return out;
}

// ========================= Token =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}

function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }

function buatToken_(subjek, menit) {
  var cfg = bacaPengaturan_();
  var isi = subjek + '.' + (Date.now() + menit * 60000);
  return isi + '.' + tanda_(isi, subjek.indexOf('guru') === 0 ? cfg.password_guru : cfg.token_ujian);
}

/** Mengembalikan NIS (siswa) atau 'guru'. Ganti token ujian/password = sesi lama batal. */
function cekToken_(token, peran) {
  var b = String(token || '').split('.');
  if (b.length !== 4 || b[0] !== peran) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[2]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
  var cfg = bacaPengaturan_();
  if (tanda_(b[0] + '.' + b[1] + '.' + b[2], peran === 'guru' ? cfg.password_guru : cfg.token_ujian) !== b[3]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  return b[1];
}

function masukGuru(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_guru') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_guru || '')) { cache.put('gagal_guru', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_guru');
  return buatToken_('guru.x', 12 * 60);
}

// ========================= Guru =========================

function getRekap(token) {
  cekToken_(token, 'guru');
  var cfg = bacaPengaturan_(), soal = bacaSoal_(), hasil = bacaHasil_(), kkm = Number(cfg.kkm) || 0;
  var nilai = hasil.map(function (h) { return h.nilai; });
  var rata = nilai.length ? Math.round(nilai.reduce(function (a, b) { return a + b; }, 0) / nilai.length * 10) / 10 : 0;
  var histo = [0, 0, 0, 0, 0];
  nilai.forEach(function (n) { histo[Math.min(4, Math.floor(n / 20))]++; });
  var butir = soal.map(function (q) {
    var dist = { A: 0, B: 0, C: 0, D: 0, kosong: 0 };
    hasil.forEach(function (h) { var j = (JSON.parse(h.jawaban || '{}'))[q.id]; if (j) dist[j]++; else dist.kosong++; });
    var pct = hasil.length ? Math.round(dist[q.kunci] / hasil.length * 100) : 0;
    return { no: q.no, tanya: q.tanya, kunci: q.kunci, dist: dist, benarPct: pct, level: pct >= 70 ? 'Mudah' : pct >= 30 ? 'Sedang' : 'Sulit' };
  });
  return {
    ujian: { nama: cfg.nama_ujian, mapel: cfg.mata_pelajaran, token: cfg.token_ujian, dibuka: ya_(cfg.ujian_dibuka), durasi: Number(cfg.durasi_menit) || 30, kkm: kkm },
    jumlahSoal: soal.length, peserta: hasil.length, rata: rata,
    tertinggi: nilai.length ? Math.max.apply(null, nilai) : 0, terendah: nilai.length ? Math.min.apply(null, nilai) : 0,
    tuntas: nilai.filter(function (n) { return n >= kkm; }).length, histo: histo, butir: butir,
    hasil: hasil.sort(function (a, b) { return b.nilai - a.nilai; }).map(function (h) {
      return { nis: h.nis, nama: h.nama, kelas: h.kelas, benar: h.benar, salah: h.salah, kosong: h.kosong, nilai: h.nilai, pelanggaran: h.pelanggaran, selesai: h.selesai };
    }),
  };
}

/** Izinkan siswa mengulang (hapus hasilnya). */
function resetPeserta(token, nis) {
  cekToken_(token, 'guru');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var h = bacaHasil_().filter(function (x) { return x.nis === String(nis); })[0];
    if (!h) throw new Error('Hasil tidak ditemukan.');
    SpreadsheetApp.getActive().getSheetByName(SH.hasil).deleteRow(h.baris);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  CacheService.getScriptCache().remove('sesi_' + nis);
  return true;
}

function eksporNilai(token) {
  cekToken_(token, 'guru');
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var out = [['NIS', 'Nama', 'Kelas', 'Benar', 'Salah', 'Kosong', 'Nilai', 'Pelanggaran', 'Selesai'].map(sel).join(';')];
  bacaHasil_().forEach(function (h) { out.push([h.nis, h.nama, h.kelas, h.benar, h.salah, h.kosong, String(h.nilai).replace('.', ','), h.pelanggaran, h.selesai].map(sel).join(';')); });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive();
  var soal = [
    [1, 'Organ yang berfungsi memompa darah ke seluruh tubuh adalah...', 'Paru-paru', 'Jantung', 'Hati', 'Ginjal', 'B', '', 1],
    [2, 'Proses tumbuhan membuat makanan sendiri dengan bantuan cahaya matahari disebut...', 'Respirasi', 'Transpirasi', 'Fotosintesis', 'Germinasi', 'C', '', 1],
    [3, 'Satuan gaya dalam SI adalah...', 'Joule', 'Watt', 'Pascal', 'Newton', 'D', '', 1],
    [4, 'Planet terbesar di tata surya adalah...', 'Jupiter', 'Saturnus', 'Bumi', 'Neptunus', 'A', '', 1],
    [5, 'Zat yang mempercepat reaksi kimia tanpa ikut bereaksi disebut...', 'Reaktan', 'Katalis', 'Produk', 'Pelarut', 'B', '', 1],
    [6, 'Perubahan wujud dari gas menjadi cair disebut...', 'Menguap', 'Membeku', 'Mengembun', 'Menyublim', 'C', '', 1],
    [7, 'Bagian sel yang mengatur seluruh kegiatan sel adalah...', 'Inti sel', 'Membran sel', 'Sitoplasma', 'Vakuola', 'A', '', 1],
    [8, 'Energi yang dimiliki benda karena geraknya disebut energi...', 'Potensial', 'Kimia', 'Panas', 'Kinetik', 'D', '', 1],
    [9, 'Lensa yang digunakan penderita rabun jauh (miopi) adalah lensa...', 'Cembung', 'Cekung', 'Rangkap', 'Silinder', 'B', '', 2],
    [10, 'Rumus massa jenis yang benar adalah...', 'm × V', 'V ÷ m', 'm ÷ V', 'm + V', 'C', '', 2],
  ];
  ss.getSheetByName(SH.soal).getRange(2, 1, soal.length, KOL_SOAL.length).setValues(soal);
  var nama = ['Aditya', 'Bella', 'Cahyo', 'Dinda', 'Eko', 'Fira', 'Galih', 'Hesti', 'Irfan', 'Jihan', 'Kevin', 'Laila', 'Miko', 'Nadia', 'Oscar', 'Putri', 'Raka', 'Salsa', 'Tegar', 'Vania', 'Wildan', 'Yasmin', 'Zidan', 'Aulia', 'Bagas', 'Citra', 'Dafa', 'Elsa'];
  var rows = [], kunci = soal.map(function (s) { return s[6]; });
  nama.forEach(function (n, i) {
    var jawab = {}, benar = 0, salah = 0, kosong = 0, skor = 0;
    kunci.forEach(function (k, j) {
      var r = (i * 7 + j * 13) % 10;
      var tepat = r < (j === 8 ? 3 : j === 9 ? 4 : 8 - (i % 3));
      var pilih = tepat ? k : (r === 9 ? '' : OPSI[(OPSI.indexOf(k) + 1 + (r % 3)) % 4]);
      if (pilih) jawab['S' + (j + 1)] = pilih;
      if (!pilih) kosong++; else if (pilih === k) { benar++; skor += soal[j][8]; } else salah++;
    });
    var mulai = Date.now() - (3 * 3600000) + i * 40000;
    rows.push([waktu_(mulai), waktu_(mulai + (18 + (i % 10)) * 60000), '2024' + ('00' + (i + 1)).slice(-3), n + ' ' + ['Pratama', 'Lestari', 'Saputra', 'Wulandari'][i % 4], '8' + 'ABC'.charAt(i % 3), benar, salah, kosong, Math.round(skor / 12 * 1000) / 10, i % 9 === 0 ? 1 : 0, JSON.stringify(jawab)]);
  });
  ss.getSheetByName(SH.hasil).getRange(2, 1, rows.length, KOL_HASIL.length).setValues(rows);
  return soal.length + ' soal dan ' + rows.length + ' hasil contoh ditambahkan.';
}
