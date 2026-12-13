// Ranel Finance - Google Apps Script untuk database Google Sheets (versi 6)
// Pemasangan baru:
// 1) Spreadsheet baru > Ekstensi > Apps Script, hapus semua isi editor, tempel kode ini, lalu simpan.
// 2) Deploy > Deployment baru > Aplikasi web: "Jalankan sebagai: Saya", akses "Siapa saja".
// 3) Salin URL berakhiran /exec ke aplikasi Ranel Finance (menu Pengaturan).
// Memperbarui dari versi lama:
// Ganti seluruh kode lama dengan kode ini, simpan, lalu Deploy > Kelola deployment > Edit (pensil) >
// Versi: "Versi baru" > Deploy. URL aplikasi web tidak berubah.
// Perubahan versi 3: dua kolom baru ditambahkan di belakang kolom yang sudah ada, yaitu "rekening" (tempat uang disimpan:
// tunai atau non-tunai) dan "sumberUang" (asal uang, misalnya suami atau istri). Pada lembar buatan versi 2, kedua judul itu
// ditambahkan otomatis di kolom J dan K saat pertama kali tersambung, dan hanya bila kolom J dan K masih kosong.
// Perubahan versi 4: satu kolom baru ditambahkan di belakangnya, yaitu "rekeningTujuan" (rekening tujuan pindah saldo; baris
// jenisnya "transfer"). Pada lembar buatan versi 3 judul itu ditambahkan otomatis di kolom L, dan pada lembar buatan versi 2
// ketiga kolom baru ditambahkan di kolom J, K, dan L, selalu hanya bila kolom tersebut masih kosong.
// Perubahan versi 5: target tabungan ikut disimpan di spreadsheet, masing-masing pada halaman (lembar) sendiri yang dinamai
// menurut nama targetnya. Baris 1 halaman itu adalah penanda "Ranel Finance - Target Tabungan", baris 2 sampai 9 memuat
// keterangan target (id, nama, jumlah target, tenggat, sumber uang, catatan, waktu dibuat, waktu diperbarui), baris 12 ke bawah
// memuat riwayat setor dan tarik (id, tanggal, jenis, jumlah, catatan). Kolom D dan E pada baris 3 sampai 6 memuat ringkasan
// dengan rumus (sudah terkumpul, kekurangan, persentase, status). Keterangan target dan baris riwayat boleh diubah langsung di
// halamannya; perubahan itu muncul di aplikasi setelah sinkronisasi. Baris baru ditulis pada baris kosong di bawah tabel
// (tanggal, jenis setor atau tarik, jumlah tanpa tanda negatif). Nama halaman mengikuti nama target; halaman target yang dihapus
// dari spreadsheet dibuat ulang oleh aplikasi, dan menghapus target dilakukan dari aplikasi. Jangan mengubah sel ID target (B2)
// maupun judul tabel pada baris 12.
// Perubahan versi 6: rencana menabung target (nominal yang disisihkan tiap hari, minggu, atau bulan) ikut disimpan pada
// halaman targetnya, yaitu nominal pada sel E7 dan frekuensinya ("hari", "minggu", atau "bulan") pada sel E8, dengan labelnya
// di kolom D. Letaknya di bawah ringkasan pada baris 3 sampai 6, sehingga keterangan target (baris 2 sampai 9) dan tabel
// riwayat (baris 12 ke bawah) tidak bergeser. Kedua sel itu boleh diubah langsung di spreadsheet.
var SCRIPT_VERSION = 6;
var SHEET_NAME = 'Transaksi';
var HEADERS = ['id', 'jenis', 'tanggal', 'kategori', 'jumlah', 'catatan', 'sumber', 'createdAt', 'updatedAt', 'rekening', 'sumberUang', 'rekeningTujuan'];
var HEADERS_V2 = HEADERS.slice(0, 9); // susunan kolom sampai versi 2
// Susunan judul kolom menurut versi aplikasi yang membuat lembar: versi 2 (9 kolom) dan versi 3 (11 kolom).
var SUSUNAN_LAMA = [HEADERS_V2, HEADERS.slice(0, 11)];
// Halaman target tabungan (satu halaman per target). Baris 2 sampai 9: label di kolom A, nilainya di kolom B.
var TARGET_TITLE = 'Ranel Finance - Target Tabungan';
var TARGET_INFO = [['id', 'ID target'], ['nama', 'Nama target'], ['target', 'Jumlah target'], ['tenggat', 'Tenggat'],
  ['sumberUang', 'Sumber uang'], ['catatan', 'Catatan'], ['createdAt', 'Dibuat'], ['updatedAt', 'Diperbarui']];
var TARGET_ROW_HEAD = 12; // baris judul tabel riwayat; baris data mulai di bawahnya
var TARGET_COLS = ['id', 'tanggal', 'jenis', 'jumlah', 'catatan'];
// Rencana menabung pada halaman target: label di kolom D, nilainya di kolom E, mulai baris TARGET_RENCANA_BARIS (nominal, lalu
// frekuensi). Baris 1 sampai 9 kolom A sampai E dibaca bersama-sama, jadi rencana ikut terbaca tanpa permintaan tambahan.
var TARGET_RENCANA_BARIS = 7;
var TARGET_LEBAR = 5; // jumlah kolom halaman target yang dipakai (A sampai E)
var TARGET_JENIS_TARIK = ['tarik', 'tarikan', 'penarikan', 'ambil', 'keluar', 'withdraw'];
var TARGET_JENIS_SETOR = ['setor', 'setoran', 'deposit', 'masuk', 'nabung'];

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    return sh;
  }
  perbaruiJudul_(sh);
  return sh;
}

// Menambahkan judul kolom yang belum ada pada lembar buatan versi lama (versi 2 atau 3). Selalu dijalankan di dalam kunci skrip.
// Aman untuk lembar apa pun: bila baris judulnya bukan susunan versi lama, tidak ada yang diubah (cekKepala_ yang menjelaskan
// masalahnya); bila kolom yang akan dipakai sudah berisi sesuatu yang lain, proses dihentikan tanpa menulis apa pun.
function perbaruiJudul_(sh) {
  var lama = susunanLama_(sh);
  if (!lama) return;
  var maks = sh.getMaxColumns();
  var awalBaru = lama.length + 1; // kolom pertama yang belum ada pada susunan lama itu
  var jumlah = HEADERS.length - awalBaru + 1;
  // Kolom yang akan dipakai harus kosong sampai baris terakhir yang berisi.
  var last = sh.getLastRow();
  if (maks >= awalBaru && last > 0) {
    var isi = sh.getRange(1, awalBaru, last, Math.min(jumlah, maks - lama.length)).getValues();
    for (var r = 0; r < isi.length; r++) {
      for (var c = 0; c < isi[r].length; c++) {
        if (asText_(isi[r][c]).trim() !== '') {
          throw new Error('Lembar "' + SHEET_NAME + '" sudah berisi data lain di kolom ' + kolomHuruf_(awalBaru + c) +
            ', tempat kolom baru "' + HEADERS[awalBaru - 1 + c] + '" akan diletakkan. Pindahkan data itu ke kolom lain (misalnya ke kolom ' +
            kolomHuruf_(HEADERS.length + 1) + ' dan seterusnya), lalu sinkronkan ulang.');
        }
      }
    }
  }
  if (maks < HEADERS.length) sh.insertColumnsAfter(lama.length, HEADERS.length - maks);
  sh.getRange(1, awalBaru, 1, jumlah).setValues([HEADERS.slice(lama.length)]);
}

// Mengembalikan susunan judul versi lama yang persis dipakai lembar itu, atau null bila lembar sudah memakai susunan terbaru
// ataupun judulnya bukan susunan mana pun. Susunan yang lebih baru diperiksa lebih dahulu, karena lembar 11 kolom juga cocok
// dengan sembilan kolom pertama susunan 9 kolom.
function susunanLama_(sh) {
  var maks = sh.getMaxColumns();
  var kepala = maks > 0 ? sh.getRange(1, 1, 1, Math.min(maks, HEADERS.length)).getValues()[0] : [];
  var teks = HEADERS.map(function (_, i) { return i < kepala.length ? asText_(kepala[i]).trim().toLowerCase() : ''; });
  var sama = function (n) {
    for (var i = 0; i < n; i++) if (teks[i] !== HEADERS[i].toLowerCase()) return false;
    return true;
  };
  if (sama(HEADERS.length)) return null;
  for (var s = SUSUNAN_LAMA.length - 1; s >= 0; s--) {
    if (sama(SUSUNAN_LAMA[s].length)) return SUSUNAN_LAMA[s];
  }
  return null;
}

function kolomHuruf_(n) { return String.fromCharCode(64 + n); } // hanya dipakai untuk kolom J sampai M

// Tanggal ditulis menurut zona waktu spreadsheet agar hari yang terbaca sama dengan yang terlihat di lembar.
function asText_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  return v === null || v === undefined ? '' : String(v);
}

// Judul kolom harus tetap seperti semula; jika bergeser (misalnya ada kolom yang disisipkan), data akan terbaca ke kolom yang salah.
function cekKepala_(sh) {
  var kepala;
  try {
    kepala = sh.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  } catch (err) {
    throw new Error('Lembar "' + SHEET_NAME + '" tidak lagi memiliki ' + HEADERS.length + ' kolom. Kembalikan susunan kolom seperti semula: ' + HEADERS.join(', ') + '.');
  }
  for (var i = 0; i < HEADERS.length; i++) {
    if (asText_(kepala[i]).trim().toLowerCase() !== HEADERS[i].toLowerCase()) {
      throw new Error('Judul kolom ke-' + (i + 1) + ' pada lembar "' + SHEET_NAME + '" seharusnya "' + HEADERS[i] + '", bukan "' + asText_(kepala[i]) + '". Kembalikan judul kolom seperti semula.');
    }
  }
}

// Baris baru yang diketik langsung di spreadsheet belum memiliki id dan nilai bawaan.
// Kolom rekening dibiarkan kosong: aplikasi membacanya sebagai uang tunai.
function lengkapiBaris_(r, ts) {
  r[0] = Utilities.getUuid();
  if (asText_(r[1]).trim() === '') r[1] = 'keluar';
  if (asText_(r[6]).trim() === '') r[6] = 'manual';
  if (!Number(r[7])) r[7] = String(ts);
  if (!Number(r[8])) r[8] = String(ts);
}

// Ada isinya di kolom jenis sampai catatan (dengan kata lain: bukan baris kosong).
function adaIsi_(r) {
  for (var c = 1; c <= 5; c++) if (asText_(r[c]).trim() !== '') return true;
  return false;
}

// Menulis kembali baris-baris yang berubah (indeks = posisi di dalam "data", baris lembar = awal + indeks).
// Baris yang berurutan ditulis sekali; baris lain ditulis satu per satu agar sel yang sedang diketik tidak ikut tertimpa.
// "kolom" = jumlah kolom yang ditulis (kolom lembar transaksi, atau 5 kolom tabel riwayat target).
function tulisBaris_(sh, awal, data, indeks, kolom) {
  var i = 0;
  while (i < indeks.length) {
    var j = i;
    while (j + 1 < indeks.length && indeks[j + 1] === indeks[j] + 1) j++;
    var dari = indeks[i], sampai = indeks[j];
    sh.getRange(awal + dari, 1, sampai - dari + 1, kolom).setValues(data.slice(dari, sampai + 1));
    i = j + 1;
  }
}

function readRows_(sh) {
  cekKepala_(sh);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS.length).getValues()
    .filter(function (r) { return String(r[0]).trim() !== ''; })
    .map(function (r) {
      var o = {};
      HEADERS.forEach(function (h, i) { o[h] = asText_(r[i]); });
      return o;
    });
}

// Memberi id kepada baris yang ditambahkan langsung di spreadsheet (diketik manual, ditempel, atau dari program lain),
// sehingga baris itu dikenali aplikasi. Selalu dipanggil di dalam kunci skrip agar dua perangkat yang membaca
// bersamaan tidak memberikan id berbeda untuk baris yang sama.
function lengkapiId_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return;
  var data = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var ts = Date.now();
  var berubah = [];
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim() !== '' || !adaIsi_(data[i])) continue;
    lengkapiBaris_(data[i], ts);
    berubah.push(i);
  }
  if (berubah.length) tulisBaris_(sh, 2, data, berubah, HEADERS.length);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Menjalankan fn sambil memegang kunci skrip: permintaan dari beberapa perangkat tidak saling menggeser baris.
function denganKunci_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function upsert_(sh, rows) {
  var existing = readRows_(sh);
  var index = {};
  existing.forEach(function (r, i) { index[String(r.id)] = i + 2; });
  var toAppend = [];
  (rows || []).forEach(function (r) {
    var values = HEADERS.map(function (h) { return r[h] === undefined || r[h] === null ? '' : String(r[h]); });
    var baris = index[String(r.id)];
    if (baris) {
      // Aplikasi versi lama belum mengenal kolom "rekening", "sumberUang", dan "rekeningTujuan", sehingga baris yang dikirimnya
      // tidak memuat kolom-kolom itu. Isi kolom tersebut di lembar dipertahankan agar tidak ikut terhapus.
      for (var c = HEADERS_V2.length; c < HEADERS.length; c++) {
        if (!Object.prototype.hasOwnProperty.call(r, HEADERS[c])) values[c] = existing[baris - 2][HEADERS[c]];
      }
      sh.getRange(baris, 1, 1, HEADERS.length).setValues([values]);
    } else toAppend.push(values);
  });
  if (toAppend.length) sh.getRange(sh.getLastRow() + 1, 1, toAppend.length, HEADERS.length).setValues(toAppend);
}

function remove_(sh, ids) {
  var existing = readRows_(sh);
  var set = {};
  (ids || []).forEach(function (id) { set[String(id)] = true; });
  for (var i = existing.length - 1; i >= 0; i--) {
    if (set[String(existing[i].id)]) sh.deleteRow(i + 2);
  }
}

// ===================== Halaman target tabungan (satu halaman per target) =====================
var TARGET_ROW_AWAL = TARGET_ROW_HEAD + 1; // baris data pertama pada tabel riwayat
function adalahJudulTarget_(v) {
  var judul = asText_(v).trim().toLowerCase();
  return judul.indexOf('ranel finance') === 0 && judul.indexOf('target tabungan') > 0;
}
function adalahLembarTarget_(sh) {
  try { return adalahJudulTarget_(sh.getRange(1, 1, 1, 1).getValues()[0][0]); } catch (err) { return false; }
}

// Nama halaman mengikuti nama target dengan aturan Google Sheets: tidak boleh kosong, tidak lebih dari 100 huruf, tidak boleh
// memuat [ ] : * ? / \ atau tanda petik, dan tidak boleh sama dengan nama halaman lain. Bila nama itu sudah dipakai halaman lain,
// ditambahkan " (2)", " (3)", dan seterusnya. "kecuali" = halaman yang boleh memakai nama itu (halaman target itu sendiri).
function namaDasarTarget_(nama) {
  return String(nama || '').replace(/[\[\]\:\*\?\/\\']/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 100).trim() || 'Target';
}
function namaLembarTarget_(nama, kecuali) {
  var dasar = namaDasarTarget_(nama);
  var dipakai = {};
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (s) { if (s !== kecuali) dipakai[s.getName().toLowerCase()] = true; });
  var hasil = dasar, n = 2, akhir;
  while (dipakai[hasil.toLowerCase()] && n < 1000) {
    akhir = ' (' + n + ')';
    hasil = dasar.slice(0, 100 - akhir.length).trim() + akhir;
    n++;
  }
  return hasil;
}

// Daftar halaman target: { id target: lembar }. Halaman target yang id-nya kosong atau sama dengan halaman lain (misalnya hasil
// salin halaman) diberi id baru di tempat, sehingga salinan itu menjadi target tersendiri dan tidak menimpa aslinya.
// Selalu dipanggil di dalam kunci skrip.
function indeksLembarTarget_() {
  var index = {};
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (sh) {
    var atas;
    try { atas = sh.getRange(1, 1, 2, 2).getValues(); } catch (err) { return; }
    if (!adalahJudulTarget_(atas[0][0])) return;
    var id = String(asText_(atas[1][1]).trim());
    if (!id || index[id]) {
      id = Utilities.getUuid();
      sh.getRange(2, 2, 1, 1).setValues([[id]]);
    }
    index[id] = sh;
  });
  return index;
}

// Judul tabel riwayat harus tetap seperti semula; jika bergeser (misalnya ada kolom yang disisipkan), baris akan terbaca ke
// kolom yang salah.
function cekKepalaTarget_(sh) {
  var kepala;
  try { kepala = sh.getRange(TARGET_ROW_HEAD, 1, 1, TARGET_COLS.length).getValues()[0]; } catch (err) { kepala = []; }
  for (var i = 0; i < TARGET_COLS.length; i++) {
    if (!kepala || asText_(kepala[i]).trim().toLowerCase() !== TARGET_COLS[i].toLowerCase()) {
      throw new Error('Judul kolom ke-' + (i + 1) + ' pada baris ' + TARGET_ROW_HEAD + ' halaman target "' + sh.getName() +
        '" seharusnya "' + TARGET_COLS[i] + '", bukan "' + asText_(kepala && kepala[i]) + '". Kembalikan judul kolom seperti semula.');
    }
  }
}

// Ada isinya pada kolom tanggal sampai catatan (dengan kata lain: bukan baris kosong).
function adaIsiTarget_(r) {
  for (var c = 1; c < TARGET_COLS.length; c++) if (asText_(r[c]).trim() !== '') return true;
  return false;
}

// Baris riwayat yang ditambahkan atau diubah langsung di spreadsheet belum tentu lengkap: baris tanpa id diberi id baru, jenisnya
// dibakukan menjadi "setor" atau "tarik" (jenis yang tidak dikenal ditentukan dari tanda jumlahnya), dan jumlah ditulis tanpa
// tanda negatif. Mengembalikan true bila barisnya berubah sehingga perlu ditulis kembali.
function lengkapiBarisTarget_(r) {
  var berubah = false;
  if (!String(asText_(r[0]).trim())) { r[0] = Utilities.getUuid(); berubah = true; }
  var jenis = asText_(r[2]).trim().toLowerCase();
  var baku = TARGET_JENIS_TARIK.indexOf(jenis) >= 0 ? 'tarik' : TARGET_JENIS_SETOR.indexOf(jenis) >= 0 ? 'setor' : '';
  if (!baku) baku = Number(r[3]) < 0 ? 'tarik' : 'setor';
  if (jenis !== baku) { r[2] = baku; berubah = true; }
  if (Number(r[3]) < 0) { r[3] = -Number(r[3]); berubah = true; }
  return berubah;
}

// Membaca tabel riwayat satu halaman target sekaligus mencatat nomor barisnya di lembar. Baris tanpa id dilengkapi, dan baris
// yang id-nya sama dengan baris lain diberi id baru agar tidak tercampur (baris hasil salin menjadi catatan tersendiri).
// Hasil: daftar { baris: nomor baris di lembar, r: nilai kolom sesuai TARGET_COLS } untuk setiap baris yang ada isinya.
// Selalu dipanggil di dalam kunci skrip.
function bacaTabelTarget_(sh) {
  var last = sh.getLastRow();
  if (last < TARGET_ROW_AWAL) return [];
  cekKepalaTarget_(sh);
  var data = sh.getRange(TARGET_ROW_AWAL, 1, last - TARGET_ROW_HEAD, TARGET_COLS.length).getValues();
  var terlihat = {}, berubah = [], hasil = [];
  data.forEach(function (r, i) {
    if (!adaIsiTarget_(r)) return;
    var ubah = lengkapiBarisTarget_(r);
    if (terlihat[String(r[0])]) { r[0] = Utilities.getUuid(); ubah = true; }
    terlihat[String(r[0])] = true;
    if (ubah) berubah.push(i);
    hasil.push({ baris: TARGET_ROW_AWAL + i, r: r });
  });
  if (berubah.length) tulisBaris_(sh, TARGET_ROW_AWAL, data, berubah, TARGET_COLS.length);
  return hasil;
}
function bacaRiwayatTarget_(sh) {
  return bacaTabelTarget_(sh).map(function (x) {
    var o = {};
    TARGET_COLS.forEach(function (h, c) { o[h] = asText_(x.r[c]); });
    return o;
  });
}

// Bagian atas halaman target (baris 1 sampai 9, kolom A sampai E) dibaca sekali. Halaman yang kolomnya belum sampai E (misalnya
// dibuat sendiri di spreadsheet dengan sedikit kolom) dibaca dengan dua kolom saja; kolomnya dilengkapi saat halaman itu ditulis.
function bacaAtasTarget_(sh) {
  try { return sh.getRange(1, 1, TARGET_INFO.length + 1, TARGET_LEBAR).getValues(); }
  catch (err) { return sh.getRange(1, 1, TARGET_INFO.length + 1, 2).getValues(); }
}

// Isi satu halaman target: keterangan target (baris 2 sampai 9), rencana menabung (E7 dan E8), dan daftar riwayatnya. "atas" =
// isi kolom A sampai E pada baris 1 sampai 9 yang sudah dibaca (lihat bacaSemuaTarget_); bila tidak diberikan, dibaca di sini.
function bacaTarget_(sh, atas) {
  if (!atas) atas = bacaAtasTarget_(sh);
  var o = {};
  TARGET_INFO.forEach(function (k, i) { o[k[0]] = atas[i + 1] ? asText_(atas[i + 1][1]) : ''; });
  // Rencana menabung: nominal pada kolom E baris 7 dan frekuensinya pada kolom E baris 8. Halaman buatan versi 5 belum memuatnya
  // (kosong), yang berarti target itu tidak mempunyai rencana.
  var selRencana_ = function (baris) { var r = atas[baris - 1]; return r && r.length > 4 ? asText_(r[4]) : ''; };
  o.rencanaNominal = selRencana_(TARGET_RENCANA_BARIS);
  o.rencanaSatuan = selRencana_(TARGET_RENCANA_BARIS + 1);
  // Waktu "Dibuat" dan "Diperbarui" yang kosong atau tidak terbaca (halaman dibuat sendiri, atau selnya terhapus) diisi ulang.
  // Tanpa waktu "Diperbarui", perubahan keterangan yang dibuat di halaman tidak dapat dibedakan dari keadaan yang sudah
  // tersinkronkan.
  if (!Number(o.updatedAt)) { o.updatedAt = String(Date.now()); sh.getRange(9, 2, 1, 1).setValues([[o.updatedAt]]); }
  if (!Number(o.createdAt)) { o.createdAt = o.updatedAt; sh.getRange(8, 2, 1, 1).setValues([[o.createdAt]]); }
  o.riwayat = bacaRiwayatTarget_(sh);
  // Nama halaman mengikuti nama target, sehingga pengguna menemukan targetnya menurut namanya. Nama halaman hanya diperiksa
  // terhadap halaman lain bila sudah berbeda dari nama targetnya; bila tetap tidak bisa diganti (misalnya nama itu sedang
  // dipakai halaman lain), halaman tetap dikenali lewat id-nya. Tanpa nama target, halaman dianggap belum dipakai.
  var dasar = asText_(o.nama).trim() ? namaDasarTarget_(o.nama) : '';
  if (dasar && sh.getName() !== dasar) {
    try { sh.setName(namaLembarTarget_(o.nama, sh)); } catch (err) { /* nama lama dipertahankan */ }
  }
  return o;
}

// Membaca seluruh halaman target untuk dikirim ke aplikasi. Bagian atas setiap halaman (baris 1 sampai 9) dibaca sekali,
// sehingga setiap halaman hanya memerlukan sedikit permintaan ke spreadsheet. Halaman target yang id-nya kosong atau sama
// dengan halaman lain diberi id baru di tempat, seperti pada indeksLembarTarget_. Selalu dipanggil di dalam kunci skrip.
function bacaSemuaTarget_() {
  var index = {}, hasil = [];
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (sh) {
    var atas;
    try { atas = bacaAtasTarget_(sh); } catch (err) { return; }
    if (!adalahJudulTarget_(atas[0][0])) return;
    var id = String(asText_(atas[1][1]).trim());
    if (!id || index[id]) {
      id = Utilities.getUuid();
      sh.getRange(2, 2, 1, 1).setValues([[id]]);
      atas[1][1] = id;
    }
    index[id] = sh;
    hasil.push(bacaTarget_(sh, atas));
  });
  return hasil;
}

// Menulis bagian tetap halaman target: penanda pada baris 1, label keterangan, ringkasan berformula (kolom D dan E), serta judul
// tabel riwayat. Rumus ringkasan menghitung sendiri dari baris riwayat, sehingga nilainya di lembar tetap mutakhir.
function kerangkaTarget_(sh) {
  var k = '$C$' + TARGET_ROW_AWAL + ':$C', j = '$D$' + TARGET_ROW_AWAL + ':$D';
  if (sh.getMaxColumns() < TARGET_LEBAR) sh.insertColumnsAfter(sh.getMaxColumns(), TARGET_LEBAR - sh.getMaxColumns());
  sh.getRange(1, 1, 1, 1).setValues([[TARGET_TITLE]]);
  sh.getRange(2, 1, TARGET_INFO.length, 1).setValues(TARGET_INFO.map(function (x) { return [x[1]]; }));
  sh.getRange(3, 4, 4, 2).setValues([
    ['Sudah terkumpul', '=SUMIF(' + k + ',"setor",' + j + ')-SUMIF(' + k + ',"tarik",' + j + ')'],
    ['Kekurangan', '=MAX(0,$B$4-E3)'],
    ['Persentase', '=IF($B$4>0,E3/$B$4,0)'],
    ['Status', '=IF(E3>=$B$4,"Tercapai","Belum tercapai")']
  ]);
  sh.getRange(TARGET_RENCANA_BARIS, 4, 2, 1).setValues([['Rencana menabung (Rp)'], ['Frekuensi menabung']]);
  sh.getRange(TARGET_ROW_HEAD - 1, 1, 1, 1).setValues([['Riwayat setor dan tarik. Tanggal ditulis YYYY-MM-DD; jenis: setor atau tarik; jumlah tanpa tanda negatif.']]);
  sh.getRange(TARGET_ROW_HEAD, 1, 1, TARGET_COLS.length).setValues([TARGET_COLS]);
  sh.getRange(4, 2, 1, 1).setNumberFormat('#,##0');
  sh.getRange(5, 2, 1, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(3, 5, 2, 1).setNumberFormat('#,##0');
  sh.getRange(5, 5, 1, 1).setNumberFormat('0.0%');
  sh.getRange(TARGET_RENCANA_BARIS, 5, 1, 1).setNumberFormat('#,##0');
  var barisFormat = Math.max(1, Math.min(2000, sh.getMaxRows() - TARGET_ROW_AWAL + 1)); // tidak melewati jumlah baris halaman
  sh.getRange(TARGET_ROW_AWAL, 2, barisFormat, 1).setNumberFormat('yyyy-mm-dd');
  sh.getRange(TARGET_ROW_AWAL, 4, barisFormat, 1).setNumberFormat('#,##0');
}

// Menulis (atau membuat) halaman satu target: keterangan target pada baris 2 sampai 9, lalu baris riwayat satu per satu menurut
// id-nya (baris yang sudah ada diperbarui di tempat, baris baru ditambahkan di bawah). Baris riwayat yang tidak dikirim tidak
// dihapus oleh fungsi ini; baris hanya dihapus bila diminta (hapusRiwayatTarget_), agar baris yang baru saja diketik pengguna
// tidak ikut hilang.
function tulisTarget_(index, t) {
  var id = String(t.id);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = index[id];
  if (!sh) {
    sh = ss.insertSheet(namaLembarTarget_(t.nama, null));
    index[id] = sh;
  } else {
    var ingin = namaLembarTarget_(t.nama, sh);
    if (sh.getName() !== ingin) {
      try { sh.setName(ingin); } catch (err) { /* nama lama dipertahankan; halaman tetap dikenali lewat id-nya */ }
    }
  }
  // Susunan kolom tabel diperiksa sebelum apa pun ditulis pada halaman yang sudah ada: bila kolomnya bergeser (misalnya ada
  // kolom yang disisipkan), menulis ulang judul kolom justru akan mencampurkan data ke kolom yang salah.
  if (sh.getLastRow() >= TARGET_ROW_HEAD) cekKepalaTarget_(sh);
  kerangkaTarget_(sh);
  var isi = TARGET_INFO.map(function (k) {
    var v = t[k[0]];
    if (k[0] === 'target') return [Number(v) || 0]; // ditulis sebagai angka agar rumus ringkasan dapat membandingkannya
    return [v === undefined || v === null ? '' : String(v)];
  });
  sh.getRange(2, 2, TARGET_INFO.length, 1).setValues(isi);
  // Rencana menabung: nominal ditulis sebagai angka (0 bila tidak ada rencana) dan frekuensinya sebagai teks. Aplikasi versi
  // lama tidak mengirim keduanya, sehingga rencana pada halaman itu dikosongkan.
  sh.getRange(TARGET_RENCANA_BARIS, 5, 2, 1).setValues([[Number(t.rencanaNominal) || 0], [String(t.rencanaSatuan === undefined || t.rencanaSatuan === null ? '' : t.rencanaSatuan).trim()]]);
  // Baris yang baru diketik pengguna (belum berid) diberi id lebih dahulu agar tidak tertimpa baris yang dikirim aplikasi.
  var tabel = bacaTabelTarget_(sh);
  var posisi = {};
  tabel.forEach(function (x) { var kunci = String(asText_(x.r[0]).trim()); if (kunci && posisi[kunci] === undefined) posisi[kunci] = x.baris; });
  var perbarui = [], tambahan = [];
  (t.riwayat || []).forEach(function (r) {
    var kunci = String(r.id || '');
    var baris = [kunci, asText_(r.tanggal), r.jenis === 'tarik' ? 'tarik' : 'setor', Math.abs(Number(r.jumlah)) || 0, asText_(r.catatan)];
    if (posisi[kunci]) perbarui.push({ baris: posisi[kunci], nilai: baris }); else tambahan.push(baris);
  });
  // Baris yang diperbarui ditulis menurut urutan barisnya; baris yang berurutan ditulis sekali.
  perbarui.sort(function (a, b) { return a.baris - b.baris; });
  var i = 0;
  while (i < perbarui.length) {
    var j = i;
    while (j + 1 < perbarui.length && perbarui[j + 1].baris === perbarui[j].baris + 1) j++;
    sh.getRange(perbarui[i].baris, 1, perbarui[j].baris - perbarui[i].baris + 1, TARGET_COLS.length)
      .setValues(perbarui.slice(i, j + 1).map(function (x) { return x.nilai; }));
    i = j + 1;
  }
  // Baris baru ditambahkan tepat di bawah baris tabel terakhir, tabel tetap rentet.
  if (tambahan.length) {
    var mulai = tabel.length ? tabel[tabel.length - 1].baris + 1 : TARGET_ROW_AWAL;
    sh.getRange(mulai, 1, tambahan.length, TARGET_COLS.length).setValues(tambahan);
  }
}

// Perubahan yang dibuat langsung pada halaman target: bila pengguna mengubah keterangan target (kolom B baris 3 sampai 7)
// atau rencana menabung (kolom E baris 7 dan 8), waktu "Diperbarui" (B9) dicatat ulang agar aplikasi mengetahui adanya
// perubahan. Baris riwayat yang diubah dilengkapi seperti pada pembacaan (id untuk baris baru, jenis dibakukan), dan baris
// hasil salin yang id-nya sama dengan baris lain diberi id baru.
function suntingLembarTarget_(sh, range) {
  var c1 = range.getColumn(), c2 = range.getLastColumn(), r1 = range.getRow(), r2 = range.getLastRow();
  var ubahKeterangan = (c1 <= 2 && c2 >= 2 && r1 <= 7 && r2 >= 3) || (c1 <= TARGET_LEBAR && c2 >= TARGET_LEBAR && r1 <= TARGET_RENCANA_BARIS + 1 && r2 >= TARGET_RENCANA_BARIS);
  if (ubahKeterangan) sh.getRange(9, 2, 1, 1).setValues([[String(Date.now())]]);
  var awal = Math.max(r1, TARGET_ROW_AWAL), akhir = Math.min(r2, sh.getLastRow(), awal + 199);
  if (awal > akhir || c1 > TARGET_COLS.length) return;
  var data = sh.getRange(awal, 1, akhir - awal + 1, TARGET_COLS.length).getValues();
  var last = sh.getLastRow();
  var idSemua = last >= TARGET_ROW_AWAL ? sh.getRange(TARGET_ROW_AWAL, 1, last - TARGET_ROW_HEAD, 1).getValues() : [];
  var jumlahId = {};
  idSemua.forEach(function (x) { var kunci = String(asText_(x[0]).trim()); if (kunci) jumlahId[kunci] = (jumlahId[kunci] || 0) + 1; });
  var berubah = [];
  data.forEach(function (r, i) {
    var id = String(asText_(r[0]).trim());
    if (id && jumlahId[id] <= 1) { if (lengkapiBarisTarget_(r)) berubah.push(i); return; }
    if (!id && !adaIsiTarget_(r)) return;
    r[0] = Utilities.getUuid();
    lengkapiBarisTarget_(r);
    berubah.push(i);
  });
  if (berubah.length) tulisBaris_(sh, awal, data, berubah, TARGET_COLS.length);
}

function hapusTarget_(index, ids) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  (ids || []).forEach(function (id) {
    var sh = index[String(id)];
    if (!sh) return;
    ss.deleteSheet(sh);
    delete index[String(id)];
  });
}

// Menghapus baris riwayat yang diminta (d.riwayat = daftar id riwayat) dari halaman targetnya (d.target = id target).
function hapusRiwayatTarget_(index, daftar) {
  (daftar || []).forEach(function (d) {
    var sh = index[String(d.target)];
    if (!sh) return;
    var last = sh.getLastRow();
    if (last < TARGET_ROW_AWAL) return;
    cekKepalaTarget_(sh);
    var hapus = {};
    (d.riwayat || []).forEach(function (id) { hapus[String(id)] = true; });
    var data = sh.getRange(TARGET_ROW_AWAL, 1, last - TARGET_ROW_HEAD, 1).getValues();
    for (var i = data.length - 1; i >= 0; i--) {
      if (hapus[String(asText_(data[i][0]).trim())]) sh.deleteRow(TARGET_ROW_AWAL + i);
    }
  });
}

// Pemicu sederhana: berjalan ketika sel diubah langsung di spreadsheet (perubahan oleh skrip ini tidak memicunya).
// Baris yang diubah manual diberi waktu "updatedAt" terbaru supaya aplikasi mengetahuinya, dan baris baru yang diketik
// manual langsung diberi id. Perubahan yang lolos dari pemicu ini (misalnya baris hasil tempel massal) tetap
// ditangani: baris tanpa id dilengkapi saat dibaca, dan aplikasi memakai versi spreadsheet untuk baris yang tidak diubahnya.
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet();
    if (!sh) return;
    if (sh.getName() !== SHEET_NAME) {
      // Perubahan pada halaman target tabungan ditangani terpisah (keterangan target dan baris riwayat).
      if (adalahLembarTarget_(sh)) suntingLembarTarget_(sh, e.range);
      return;
    }
    // Lembar lama belum memiliki kolom J, K, dan L; kolom itu ditambahkan saat aplikasi membaca lembar ini.
    if (sh.getMaxColumns() < HEADERS.length) return;
    var awal = Math.max(e.range.getRow(), 2);
    var akhir = Math.min(e.range.getLastRow(), sh.getLastRow(), awal + 199);
    if (awal > akhir) return;
    var data = sh.getRange(awal, 1, akhir - awal + 1, HEADERS.length).getValues();
    var last = sh.getLastRow();
    var idSemua = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
    var ts = Date.now();
    var jumlahId = null;
    var berubah = [];
    for (var i = 0; i < data.length; i++) {
      var r = data[i];
      var id = String(r[0]).trim();
      if (id) {
        // Baris hasil salin-tempel masih membawa id milik baris lain, jadi diberi id baru.
        if (!jumlahId) {
          jumlahId = {};
          for (var k = 0; k < idSemua.length; k++) {
            var kunci = String(idSemua[k][0]).trim();
            if (kunci) jumlahId[kunci] = (jumlahId[kunci] || 0) + 1;
          }
        }
        if (jumlahId[id] > 1) lengkapiBaris_(r, ts);
        else r[8] = String(ts);
      } else {
        if (!adaIsi_(r)) continue;
        lengkapiBaris_(r, ts);
      }
      r[8] = String(ts);
      berubah.push(i);
    }
    if (berubah.length) tulisBaris_(sh, awal, data, berubah, HEADERS.length);
  } catch (err) {
    // Jangan mengganggu pengeditan. Jika pemicu ini gagal, baris tetap dilengkapi saat dibaca aplikasi.
  }
}

function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === 'read') {
      var hasil = denganKunci_(function () {
        var sh = getSheet_();
        lengkapiId_(sh);
        // Target tabungan dibaca dari halaman-halamannya sendiri (satu halaman per target).
        return { rows: readRows_(sh), targets: bacaSemuaTarget_() };
      });
      hasil.status = 'ok';
      hasil.script = SCRIPT_VERSION;
      return json_(hasil);
    }
    return json_({ status: 'ok', script: SCRIPT_VERSION, message: 'Ranel Finance terhubung ke Google Sheets' });
  } catch (err) {
    return json_({ status: 'error', message: String(err) });
  }
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var total = denganKunci_(function () {
      var sh = getSheet_();
      if (data.action === 'upsert') upsert_(sh, data.rows);
      else if (data.action === 'delete') remove_(sh, data.ids);
      else if (data.action === 'targets') {
        // Halaman target: hapus lebih dahulu, lalu hapus baris riwayat yang diminta, lalu tulis target yang dikirim.
        var idx = indeksLembarTarget_();
        hapusTarget_(idx, data.hapus);
        hapusRiwayatTarget_(idx, data.hapusRiwayat);
        (data.simpan || []).forEach(function (t) { if (t && String(t.id || '').trim()) tulisTarget_(idx, t); });
        // Jumlah halaman target setelah perubahan: halaman yang dibuat tulisTarget_ sudah masuk daftar, yang dihapus sudah keluar.
        return Object.keys(idx).length;
      }
      else return null;
      return readRows_(sh).length;
    });
    if (total === null) return json_({ status: 'error', message: 'Aksi tidak dikenal: ' + data.action });
    return json_({ status: 'ok', script: SCRIPT_VERSION, total: total });
  } catch (err) {
    return json_({ status: 'error', message: String(err) });
  }
}
