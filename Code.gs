/*************************************************
 * Buku Pengurusan Digital SK Selama (K) 2027
 * Backend Google Sheet — Code.gs (Versi 3)
 *
 * APA YANG DIBAIKI DALAM VERSI 3 (punca sambungan gagal):
 * 1. Versi 2 guna SpreadsheetApp.getActiveSpreadsheet(). Web App
 *    TIADA spreadsheet "aktif" yang terjamin — fungsi itu boleh
 *    memulangkan null semasa Web App berjalan, dan SETIAP baca/tulis
 *    ke Sheet akan gagal walaupun deployment betul. Versi 3 membuka
 *    Sheet terus dengan ID (openById) — corak yang sama seperti
 *    backend e-PBD, Dashboard Data Sekolah dan Digital Timetable
 *    yang telah terbukti berfungsi.
 * 2. Versi 2 menulis bahagian JSON ke sel TANPA format teks.
 *    Google Sheet boleh mentafsir teks sel sebagai formula/nombor/
 *    tarikh (bahagian JSON mengandungi data base64 gambar yang
 *    bermula dengan pelbagai aksara) dan merosakkan JSON semasa
 *    dibaca semula. Versi 3 menetapkan format teks biasa '@' pada
 *    julat data SEBELUM menulis, seperti backend yang berfungsi.
 * 3. Versi 3 mengunci simpanan dengan LockService supaya dua
 *    peranti yang menyimpan serentak tidak merosakkan data.
 * 4. Uji ping Versi 3 turut MEMBUKA pangkalan data — butang
 *    "Uji Sambungan" dalam app kini mengesahkan Sheet benar-benar
 *    dapat dibuka, bukan sekadar Web App menjawab.
 *
 * Cara guna:
 * 1. Buka Google Sheet anda dan salin ID Sheet dari URL pelayar:
 *    docs.google.com/spreadsheets/d/<ID_SHEET>/edit
 *    Tampal ID itu pada pemboleh ubah SPREADSHEET_ID di bawah
 *    (baris pertama kod ini).
 * 2. Klik Extensions > Apps Script dari dalam Sheet itu.
 *    Padam semua kod lama, tampal keseluruhan kod ini, Simpan (Ctrl+S).
 * 3. Deploy > New deployment > ikon gear (Select type) > Web app.
 *    Execute as: Me | Who has access: Anyone
 *    Pilih "Anyone" tepat — BUKAN "Anyone with Google account"
 *    (yang itu masih memerlukan log masuk dan sambungan akan GAGAL).
 * 4. Klik Deploy > Authorize access > pilih akaun anda > Allow.
 *    Jika nampak amaran "Google hasn't verified this app",
 *    klik Advanced > Go to project > Allow.
 * 5. Salin URL Web App yang berakhir dengan /exec dan tampal
 *    dalam app: Master Admin > URL Web App Google Sheet.
 *
 * Kemas kini kod pada masa depan: Deploy > Manage deployments >
 * Edit (ikon pensel) > Version: New version > Deploy.
 * JANGAN buat New deployment baharu — URL akan berubah.
 *
 * Data: satu tab bernama DATA_BUKU (dicipta automatik).
 * Baris 1-3 = metadata (tarikh kemaskini, oleh siapa, bilangan bahagian).
 * Baris 5 ke bawah = kandungan buku (JSON) dibahagi 40,000 aksara sebahagian.
 *************************************************/

// ===== TAMPAL ID GOOGLE SHEET ANDA DI SINI (dari URL Sheet: /d/<ID>/edit) =====
var SPREADSHEET_ID = 'TAMPAL_ID_SHEET_DI_SINI';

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

function out_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'load';
    if (action === 'ping') {
      // Ping Versi 3 turut membuka pangkalan data — Uji Sambungan dalam app
      // mengesahkan Sheet benar-benar dapat dibuka, bukan sekadar Web App hidup.
      var ss = getSpreadsheet_();
      var sh = getSheet_();
      return out_({ ok: true, pong: true, time: new Date().toISOString(), sheet: ss.getName(), tab: sh.getName() });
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

    if (body.action === 'ping') return out_({ ok: true, pong: true });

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
