/*************************************************
 * Buku Pengurusan Digital SK Selama (K) 2027
 * Backend Google Sheet + Google Drive — Code.gs (Versi 4)
 *
 * APA YANG BAHARU DALAM VERSI 4:
 * 1. Folder Google Drive tetap untuk gambar: pemalar
 *    DRIVE_FOLDER_ID di bawah sudah diisi dengan ID folder
 *    Drive sekolah. Semua gambar BAHARU yang dimuat naik dalam
 *    app (foto staf Direktori Bergambar, logo dan gambar dalam
 *    halaman) disimpan sebagai FAIL dalam folder itu — app
 *    hanya menyimpan URL fail dalam kandungan buku, BUKAN
 *    base64 besar dalam JSON Sheet lagi. JSON kekal kecil,
 *    simpan/muat ke Sheet kekal laju.
 * 2. doPost menyokong action "uploadImage": terima
 *    { name, mimeType, base64 }, simpan fail ke folder Drive,
 *    tetapkan perkongsian "Anyone with the link" (View), dan
 *    pulangkan { ok:true, id, url, fileUrl }. Jika simpan ke
 *    Drive gagal, app jatuh balik ke base64 tempatan — muat
 *    naik gambar pengguna tidak akan rosak.
 * 3. Ping (Uji Sambungan) turut menyemak folder Drive boleh
 *    dibuka dan melaporkan nama foldernya.
 *
 * Versi 3 (dikekalkan): Sheet dibuka terus dengan
 * SpreadsheetApp.openById(SPREADSHEET_ID) — BUKAN
 * getActiveSpreadsheet() yang boleh memulangkan null dalam
 * Web App; format teks '@' ditetapkan pada julat data JSON
 * sebelum menulis; simpanan dikunci dengan LockService.
 *
 * Cara guna:
 * 1. Buka Google Sheet anda dan salin ID Sheet dari URL pelayar:
 *    docs.google.com/spreadsheets/d/<ID_SHEET>/edit
 *    Tampal ID itu pada pemboleh ubah SPREADSHEET_ID di bawah.
 *    (DRIVE_FOLDER_ID untuk folder gambar sudah diisi.)
 * 2. Klik Extensions > Apps Script dari dalam Sheet itu.
 *    Padam semua kod lama, tampal keseluruhan kod ini, Simpan (Ctrl+S).
 * 3. PENTING untuk Versi 4: jalankan fungsi ujiDrive SEKALI dari
 *    editor Apps Script (pilih fungsi ujiDrive > Run) dan benarkan
 *    kebenaran Google Drive bila diminta — tanpa langkah ini,
 *    muat naik gambar ke Drive akan gagal (buku tetap berfungsi,
 *    gambar cuma disimpan sebagai base64 tempatan).
 * 4. Deploy > New deployment > ikon gear (Select type) > Web app.
 *    Execute as: Me | Who has access: Anyone
 *    Pilih "Anyone" tepat — BUKAN "Anyone with Google account"
 *    (yang itu masih memerlukan log masuk dan sambungan akan GAGAL).
 * 5. Klik Deploy > Authorize access > pilih akaun anda > Allow.
 *    Jika nampak amaran "Google hasn't verified this app",
 *    klik Advanced > Go to project > Allow.
 * 6. Sambungan Web App sudah ditetapkan dalam app — buka app,
 *    masuk Tetapan Master Admin dan tekan "Uji Sambungan"
 *    (mesti BERJAYA dan menamakan Sheet serta folder Drive).
 *
 * Kemas kini kod pada masa depan: Deploy > Manage deployments >
 * Edit (ikon pensel) > Version: New version > Deploy.
 * JANGAN buat New deployment baharu — URL akan berubah.
 *
 * Data: satu tab bernama DATA_BUKU (dicipta automatik).
 * Baris 1-3 = metadata (tarikh kemaskini, oleh siapa, bilangan bahagian).
 * Baris 5 ke bawah = kandungan buku (JSON) dibahagi 40,000 aksara sebahagian.
 * Gambar TIDAK disimpan dalam Sheet — gambar disimpan dalam folder Drive.
 *************************************************/

// ===== TAMPAL ID GOOGLE SHEET ANDA DI SINI (dari URL Sheet: /d/<ID>/edit) =====
var SPREADSHEET_ID = 'TAMPAL_ID_SHEET_DI_SINI';

// ===== FOLDER GOOGLE DRIVE UNTUK SEMUA GAMBAR BUKU (sudah diisi) =====
var DRIVE_FOLDER_ID = '1to3Db2u032UuOwTrAp5AWl71giXMRN4K';

var SHEET_NAME = 'DATA_BUKU';
var CHUNK_SIZE = 40000;

function getSpreadsheet_() {
  if (SPREADSHEET_ID && SPREADSHEET_ID !== 'TAMPAL_ID_SHEET_DI_SINI') {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  // Sandaran: projek yang terikat pada Sheet (dibuka dari Extensions > Apps Script)
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (err) {}
  if (ss) return ss;
  throw new Error('SPREADSHEET_ID belum diisi dalam Code.gs. Salin ID dari URL Google Sheet anda (docs.google.com/spreadsheets/d/<ID>/edit) dan tampal pada pemboleh ubah SPREADSHEET_ID di baris pertama Code.gs, kemudian deploy New version.');
}

function getSheet_() {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  return sh;
}

function getDriveFolder_() {
  if (!DRIVE_FOLDER_ID || DRIVE_FOLDER_ID === 'TAMPAL_ID_FOLDER_DI_SINI') {
    throw new Error('DRIVE_FOLDER_ID belum diisi dalam Code.gs. Tampal ID folder Google Drive pada pemboleh ubah DRIVE_FOLDER_ID, kemudian deploy New version.');
  }
  return DriveApp.getFolderById(DRIVE_FOLDER_ID);
}

// Jalankan fungsi ini SEKALI dari editor Apps Script untuk benarkan
// kebenaran Google Drive dan sahkan folder gambar boleh dibuka.
function ujiDrive() {
  var f = getDriveFolder_();
  Logger.log('Folder Drive OK: ' + f.getName() + ' (ID: ' + f.getId() + ')');
}

function readAll_() {
  var sh = getSheet_();
  var updatedAt = sh.getRange('B1').getValue();
  if (updatedAt instanceof Date) updatedAt = updatedAt.toISOString();
  var updatedBy = String(sh.getRange('B2').getValue() || '');
  var n = Number(sh.getRange('B3').getValue() || 0);
  var json = '';
  if (n > 0) {
    var vals = sh.getRange(5, 1, n, 1).getValues();
    for (var i = 0; i < vals.length; i++) json += String(vals[i][0] == null ? '' : vals[i][0]);
  }
  return { updatedAt: String(updatedAt || ''), updatedBy: updatedBy, json: json };
}

function writeAll_(json, updatedBy) {
  var sh = getSheet_();
  var chunks = [];
  for (var i = 0; i < json.length; i += CHUNK_SIZE) {
    chunks.push([json.substring(i, i + CHUNK_SIZE)]);
  }
  var last = sh.getMaxRows();
  if (last >= 5) sh.getRange(5, 1, last - 4, 1).clearContent();
  if (chunks.length) {
    var rng = sh.getRange(5, 1, chunks.length, 1);
    rng.setNumberFormat('@'); // PENTING: paksa teks biasa supaya Sheet tidak mentafsir JSON sebagai formula/nombor/tarikh
    rng.setValues(chunks);
  }
  var now = new Date().toISOString();
  sh.getRange('A1').setValue('Dikemaskini pada');
  sh.getRange('B1').setNumberFormat('@');
  sh.getRange('B1').setValue(now);
  sh.getRange('A2').setValue('Dikemaskini oleh');
  sh.getRange('B2').setValue(updatedBy || '');
  sh.getRange('A3').setValue('Bilangan bahagian');
  sh.getRange('B3').setValue(chunks.length);
  return now;
}

function safeFileName_(name) {
  var n = String(name || 'gambar').replace(/[\\\/:*?"<>|#]/g, ' ').replace(/\s+/g, ' ').trim().substring(0, 80);
  return n || 'gambar';
}

function uploadImage_(body) {
  var b64 = String(body.base64 || '');
  if (!b64) throw new Error('Data gambar (base64) tidak diterima.');
  var comma = b64.indexOf(',');
  if (b64.indexOf('data:') === 0 && comma > -1) b64 = b64.substring(comma + 1);
  var mime = String(body.mimeType || 'image/jpeg');
  var ext = mime.indexOf('png') > -1 ? '.png' : (mime.indexOf('gif') > -1 ? '.gif' : (mime.indexOf('webp') > -1 ? '.webp' : '.jpg'));
  var stamp = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyyMMdd-HHmmss');
  var fname = safeFileName_(body.name) + ' - ' + stamp + ext;
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, fname);
  var folder = getDriveFolder_();
  var file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  var id = file.getId();
  return {
    ok: true,
    id: id,
    url: 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1600',
    fileUrl: 'https://drive.google.com/file/d/' + id + '/view',
    name: file.getName()
  };
}

function out_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'load';
    if (action === 'ping') {
      // Ping Versi 4 membuka pangkalan data DAN menyemak folder Drive —
      // "Uji Sambungan" dalam app mengesahkan kedua-duanya sekali.
      var ss = getSpreadsheet_();
      var sh = getSheet_();
      var driveName = '';
      var driveError = '';
      try { driveName = getDriveFolder_().getName(); }
      catch (derr) { driveError = String(derr && derr.message ? derr.message : derr); }
      return out_({ ok: true, pong: true, version: 4, time: new Date().toISOString(), sheet: ss.getName(), tab: sh.getName(), driveFolder: driveName, driveError: driveError });
    }
    var d = readAll_();
    return out_({ ok: true, updatedAt: d.updatedAt, updatedBy: d.updatedBy, json: d.json });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) || '';
    var body = {};
    try { body = JSON.parse(raw); }
    catch (err) { return out_({ ok: false, error: 'JSON tidak sah' }); }

    if (body.action === 'ping') return out_({ ok: true, pong: true, version: 4 });

    if (body.action === 'uploadImage') {
      return out_(uploadImage_(body));
    }

    if (body.action === 'save') {
      var lock = LockService.getScriptLock();
      lock.waitLock(30000);
      try {
        var cur = readAll_();
        var base = String(body.baseUpdatedAt || '');
        if (!body.force && cur.updatedAt && base !== cur.updatedAt) {
          return out_({ ok: false, conflict: true, updatedAt: cur.updatedAt, updatedBy: cur.updatedBy });
        }
        var now = writeAll_(String(body.json || ''), String(body.updatedBy || ''));
        return out_({ ok: true, updatedAt: now, updatedBy: String(body.updatedBy || '') });
      } finally {
        lock.releaseLock();
      }
    }

    return out_({ ok: false, error: 'Tindakan tidak dikenali' });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}
