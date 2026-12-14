/*************************************************************
 * BACKEND DUS & PLASTIK  —  Google Apps Script
 * Dipakai oleh: https://wh-7788.github.io/updatePO/
 *
 * CARA PASANG (sekali saja):
 * 1. Buka spreadsheet REKAPAN PO  ->  menu Extensions / Ekstensi
 *    -> Apps Script
 * 2. Hapus isi file Code.gs, tempel SELURUH isi file ini, lalu Save.
 * 3. Klik Deploy / Terapkan -> New deployment / Deployment baru
 *    - Select type / Pilih jenis : Web app
 *    - Description               : API Dus Plastik
 *    - Execute as / Jalankan sbg : Me / Saya
 *    - Who has access / Akses    : Anyone / Siapa saja
 *    - Deploy, lalu Authorize/Izinkan (pilih akun, Advanced ->
 *      Go to project, Allow)
 * 4. Copy "Web app URL" (bentuknya .../exec)
 * 5. Kirim URL itu ke Claude, atau edit sendiri di index.html
 *    baris:  const DP_API = '';   ->  isi di antara tanda kutip.
 *
 * Kalau nanti kode ini diubah: Deploy -> Manage deployments ->
 * ikon pensil -> Version: New version -> Deploy (URL tetap sama).
 *************************************************************/

var SPREADSHEET_ID = '1urRMJ_1wNz20-ifUtwPQUGJC35iOnkRQV1LuIIdebxI';
var ALLOWED_SHEETS = ['DUS', 'PLASTIK'];
var HEADERS = ['ID','TANGGAL','TIPE','JENIS','NO PO','QTY','HARGA','TOTAL',
               'KETERANGAN','INVOICE','DIBAYAR','TIMESTAMP'];

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet(name) {
  if (ALLOWED_SHEETS.indexOf(name) < 0) throw new Error('Sheet tidak diizinkan: ' + name);
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function asBool(v) {
  var s = String(v).toLowerCase().trim();
  return s === 'true' || s === 'ya' || s === 'yes' || s === '1' || s === 'v';
}

function toIsoDate(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v || '');
}

function readAll(name) {
  var sh = getSheet(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var v = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    var r = v[i];
    if (!r[0] && !r[1] && !r[5]) continue; // baris kosong
    out.push({
      id:         String(r[0] || ''),
      tanggal:    toIsoDate(r[1]),
      tipe:       String(r[2] || '').toUpperCase() === 'IN' ? 'IN' : 'OUT',
      jenis:      String(r[3] || ''),
      no_po:      String(r[4] || ''),
      qty:        Number(r[5]) || 0,
      harga:      Number(r[6]) || 0,
      total:      Number(r[7]) || 0,
      keterangan: String(r[8] || ''),
      invoice:    asBool(r[9]),
      dibayar:    asBool(r[10])
    });
  }
  return out;
}

function findRowById(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function handle(params) {
  var action = String(params.action || 'list');

  if (action === 'list') {
    return { ok: true, data: { DUS: readAll('DUS'), PLASTIK: readAll('PLASTIK') } };
  }

  if (action === 'add') {
    var sh = getSheet(params.sheet);
    var row = params.row || {};
    var qty = Number(row.qty) || 0;
    var harga = Number(row.harga) || 0;
    sh.appendRow([
      String(row.id || ('R' + Date.now())),
      String(row.tanggal || ''),
      String(row.tipe || 'IN').toUpperCase() === 'IN' ? 'IN' : 'OUT',
      String(row.jenis || ''),
      String(row.no_po || ''),
      qty,
      harga,
      qty * harga,
      String(row.keterangan || ''),
      row.invoice ? true : false,
      row.dibayar ? true : false,
      new Date()
    ]);
    return { ok: true };
  }

  if (action === 'update') {
    var sh2 = getSheet(params.sheet);
    var r2 = findRowById(sh2, params.id);
    if (r2 < 0) return { ok: false, error: 'Baris tidak ditemukan: ' + params.id };
    var colMap = { invoice: 10, dibayar: 11, qty: 6, harga: 7, jenis: 4,
                   no_po: 5, keterangan: 9, tanggal: 2, tipe: 3 };
    var col = colMap[params.field];
    if (!col) return { ok: false, error: 'Kolom tidak dikenal: ' + params.field };
    var val = params.value;
    if (params.field === 'invoice' || params.field === 'dibayar') val = val ? true : false;
    if (params.field === 'qty' || params.field === 'harga') val = Number(val) || 0;
    sh2.getRange(r2, col).setValue(val);
    if (params.field === 'qty' || params.field === 'harga') {
      var q = Number(sh2.getRange(r2, 6).getValue()) || 0;
      var h = Number(sh2.getRange(r2, 7).getValue()) || 0;
      sh2.getRange(r2, 8).setValue(q * h);
    }
    return { ok: true };
  }

  if (action === 'delete') {
    var sh3 = getSheet(params.sheet);
    var r3 = findRowById(sh3, params.id);
    if (r3 < 0) return { ok: false, error: 'Baris tidak ditemukan: ' + params.id };
    sh3.deleteRow(r3);
    return { ok: true };
  }

  return { ok: false, error: 'Action tidak dikenal: ' + action };
}

function doGet(e) {
  try {
    return jsonOut(handle((e && e.parameter) || {}));
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  try {
    var params = {};
    if (e && e.postData && e.postData.contents) {
      params = JSON.parse(e.postData.contents);
    } else if (e && e.parameter) {
      params = e.parameter;
    }
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      return jsonOut(handle(params));
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}
