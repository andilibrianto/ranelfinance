// Ranel Finance - Google Apps Script untuk database Google Sheets (versi 4)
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
var SCRIPT_VERSION = 4;
var SHEET_NAME = 'Transaksi';
var HEADERS = ['id', 'jenis', 'tanggal', 'kategori', 'jumlah', 'catatan', 'sumber', 'createdAt', 'updatedAt', 'rekening', 'sumberUang', 'rekeningTujuan'];
var HEADERS_V2 = HEADERS.slice(0, 9); // susunan kolom sampai versi 2
// Susunan judul kolom menurut versi aplikasi yang membuat lembar: versi 2 (9 kolom) dan versi 3 (11 kolom).
var SUSUNAN_LAMA = [HEADERS_V2, HEADERS.slice(0, 11)];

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
function tulisBaris_(sh, awal, data, indeks) {
  var i = 0;
  while (i < indeks.length) {
    var j = i;
    while (j + 1 < indeks.length && indeks[j + 1] === indeks[j] + 1) j++;
    var dari = indeks[i], sampai = indeks[j];
    sh.getRange(awal + dari, 1, sampai - dari + 1, HEADERS.length).setValues(data.slice(dari, sampai + 1));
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
  if (berubah.length) tulisBaris_(sh, 2, data, berubah);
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

// Pemicu sederhana: berjalan ketika sel diubah langsung di spreadsheet (perubahan oleh skrip ini tidak memicunya).
// Baris yang diubah manual diberi waktu "updatedAt" terbaru supaya aplikasi mengetahuinya, dan baris baru yang diketik
// manual langsung diberi id. Perubahan yang lolos dari pemicu ini (misalnya baris hasil tempel massal) tetap
// ditangani: baris tanpa id dilengkapi saat dibaca, dan aplikasi memakai versi spreadsheet untuk baris yang tidak diubahnya.
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet();
    if (!sh || sh.getName() !== SHEET_NAME) return;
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
    if (berubah.length) tulisBaris_(sh, awal, data, berubah);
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
        return { rows: readRows_(sh) };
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
      else return null;
      return readRows_(sh).length;
    });
    if (total === null) return json_({ status: 'error', message: 'Aksi tidak dikenal: ' + data.action });
    return json_({ status: 'ok', script: SCRIPT_VERSION, total: total });
  } catch (err) {
    return json_({ status: 'error', message: String(err) });
  }
}
