/**
 * BUKU KAS - Bridge ke Google Sheets (v4)
 *
 * PERUBAHAN v4:
 * - Fitur EDIT transaksi (action: 'update'): ubah tanggal, kategori/sumber,
 *   jumlah dan detail berdasarkan ID.
 * - HAPUS kini menghapus SEMUA baris dengan ID yang sama (v3 hanya menghapus
 *   baris pertama, sehingga kalau ada baris dobel, transaksi tetap muncul).
 * - Transaksi baru dengan ID yang sudah ada TIDAK ditambahkan lagi, supaya
 *   kiriman ulang dari dashboard (saat sinyal jelek) tidak membuat baris dobel.
 * - LockService: dua kiriman bersamaan tidak saling menimpa.
 * - doGet mengirim "version" supaya dashboard tahu fitur edit sudah tersedia.
 *
 * Sinkron otomatis ke sheet bulanan/INCOME tetap DIMATIKAN (ENABLE_GRID_SYNC = false).
 * Script ini HANYA menulis ke tab "Catatan App".
 *
 * CARA UPDATE (penting - langkah 4 wajib, kalau tidak kode baru TIDAK dipakai):
 * 1. Buka spreadsheet > Ekstensi > Apps Script.
 * 2. Timpa SELURUH isi editor dengan SELURUH isi file ini.
 * 3. Simpan (Ctrl+S / Cmd+S).
 * 4. Deploy > Kelola deployment (Manage deployments) > ikon pensil di
 *    deployment yang ada > Versi: "Versi baru" (New version) > Deploy.
 *    URL "/exec" tetap sama, dashboard tidak perlu diubah.
 */

var SCRIPT_VERSION = 4;
var ENABLE_GRID_SYNC = false; // aman: false = HANYA tulis ke "Catatan App", tidak sentuh sheet bulanan/INCOME

var SHEET_NAME = 'Catatan App';
var HEADERS = ['Timestamp', 'ID', 'Tanggal', 'Tipe', 'Kategori / Sumber', 'Jumlah', 'Detail'];
var COL_ID = 2; // kolom B (1-based)
var EXPENSE_CATEGORIES = ["Makan","Ngopi","Air Galon","Laundry","PLN","Kuota","Susu/L-Men/EJ","Belanja","Kasih Mama","Kos Bulanan","Spotify/Netflix","Saham","Investasi","Cukur","Gym","Perlap Mandi","LAIN-LAIN"];
var MONTH_NAMES_ID = ["Januari","Februari","Maret","April","Mei","Juni","Juli","Agustus","September","Oktober","November","Desember"];

// ---------- Entry points ----------

function doGet(e) {
  try {
    var sheet = getOrCreateLogSheet_();
    var values = sheet.getDataRange().getValues();
    var out = [];
    for (var i = 1; i < values.length; i++) {
      var r = values[i];
      if (!r[1]) continue; // baris kosong
      out.push({
        id: r[1],
        date: formatDate_(r[2]),
        type: r[3] === 'Pengeluaran' ? 'out' : 'in',
        label: r[4],
        amount: r[5],
        detail: r[6]
      });
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    return jsonOut_({
      ok: true,
      version: SCRIPT_VERSION,
      transactions: out,
      // info diagnosis: spreadsheet mana yang sebenarnya dipakai script ini
      spreadsheetName: ss.getName(),
      spreadsheetUrl: ss.getUrl()
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var data = JSON.parse(e.postData.contents);

    if (data.action === 'delete') {
      if (!data.id) return jsonOut_({ ok: false, error: 'id kosong' });
      return handleDelete_(data.id);
    }

    if (data.action === 'update') {
      if (!data.id) return jsonOut_({ ok: false, error: 'id kosong' });
      return handleUpdate_(data);
    }

    if (data.action) {
      return jsonOut_({ ok: false, error: 'action tidak dikenal: ' + data.action });
    }

    // Impor massal (dipakai sekali saat menghubungkan riwayat lama)
    if (data.bulk && Array.isArray(data.items)) {
      var sheet = getOrCreateLogSheet_();
      var existing = existingIds_(sheet);
      var rows = [];
      data.items.forEach(function (it) {
        if (it.id && existing[String(it.id)]) return; // sudah ada, lewati
        rows.push(rowFor_(it));
      });
      if (rows.length) {
        sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
      }
      return jsonOut_({ ok: true, imported: rows.length });
    }

    var added = appendToLog_(data);

    if (added && ENABLE_GRID_SYNC && !data.skipGridSync) {
      if (data.type === 'out') {
        updateExpenseGrid_(data.date, data.label, Number(data.amount) || 0);
      } else {
        updateIncomeGrid_(data.date, data.label, Number(data.amount) || 0);
      }
    }

    return jsonOut_({ ok: true, duplicate: !added });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

// ---------- Log sheet ("Catatan App") ----------

// nomor baris (1-based) semua baris dengan ID tsb
function rowsWithId_(sheet, id) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var ids = sheet.getRange(2, COL_ID, lastRow - 1, 1).getValues();
  var rows = [];
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) rows.push(i + 2);
  }
  return rows;
}

function existingIds_(sheet) {
  var map = {};
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return map;
  sheet.getRange(2, COL_ID, lastRow - 1, 1).getValues().forEach(function (r) {
    if (r[0] !== '' && r[0] !== null) map[String(r[0])] = true;
  });
  return map;
}

function handleDelete_(id) {
  var sheet = getOrCreateLogSheet_();
  var rows = rowsWithId_(sheet, id);
  // hapus dari bawah supaya nomor baris di atasnya tidak bergeser
  for (var i = rows.length - 1; i >= 0; i--) {
    sheet.deleteRow(rows[i]);
  }
  return jsonOut_({ ok: true, deleted: rows.length });
}

function handleUpdate_(data) {
  var sheet = getOrCreateLogSheet_();
  var rows = rowsWithId_(sheet, data.id);
  if (!rows.length) return jsonOut_({ ok: false, error: 'transaksi tidak ditemukan: ' + data.id });
  // kolom C..G: Tanggal, Tipe, Kategori/Sumber, Jumlah, Detail
  var vals = [[
    data.date || '',
    data.type === 'out' ? 'Pengeluaran' : 'Pemasukan',
    data.label || '',
    Number(data.amount) || 0,
    data.detail || ''
  ]];
  sheet.getRange(rows[0], 3, 1, 5).setValues(vals);
  // baris dobel (kalau ada) dibuang supaya tidak terhitung dua kali
  for (var i = rows.length - 1; i >= 1; i--) {
    sheet.deleteRow(rows[i]);
  }
  return jsonOut_({ ok: true, updated: 1, removedDuplicates: rows.length - 1 });
}

function getOrCreateLogSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function rowFor_(it) {
  return [new Date(), it.id || '', it.date || '', it.type === 'out' ? 'Pengeluaran' : 'Pemasukan', it.label || '', Number(it.amount) || 0, it.detail || ''];
}

// return true kalau baris ditambahkan, false kalau ID sudah ada
function appendToLog_(data) {
  var sheet = getOrCreateLogSheet_();
  if (data.id && rowsWithId_(sheet, data.id).length) return false;
  sheet.appendRow(rowFor_(data));
  return true;
}

// ---------- Sinkron ke grid bulanan (Pengeluaran) ----------

function updateExpenseGrid_(dateStr, category, amount) {
  var parts = dateStr.split('-');
  var y = parseInt(parts[0], 10), m = parseInt(parts[1], 10), d = parseInt(parts[2], 10);
  var monthName = MONTH_NAMES_ID[m - 1];

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(monthName);
  var headerRow;

  if (!sheet) {
    sheet = ss.insertSheet(monthName);
    sheet.appendRow(['Tanggal'].concat(EXPENSE_CATEGORIES));
    sheet.getRange(1, 1, 1, EXPENSE_CATEGORIES.length + 1).setFontWeight('bold');
    headerRow = 1;
  } else {
    headerRow = findHeaderRow_(sheet);
  }

  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(headerRow, 1, 1, lastCol).getValues()[0];
  var catCol = -1;
  for (var c = 1; c < headers.length; c++) {
    if (String(headers[c]).trim() === category) { catCol = c + 1; break; }
  }
  if (catCol === -1) {
    catCol = headers.length + 1;
    sheet.getRange(headerRow, catCol).setValue(category);
  }

  var targetDate = new Date(y, m - 1, d);
  var lastRow = sheet.getLastRow();
  var dateRow = -1;
  if (lastRow > headerRow) {
    var dateVals = sheet.getRange(headerRow + 1, 1, lastRow - headerRow, 1).getValues();
    for (var i = 0; i < dateVals.length; i++) {
      var v = dateVals[i][0];
      if (v instanceof Date && sameDate_(v, targetDate)) { dateRow = headerRow + 1 + i; break; }
      if (typeof v === 'string' && v === dateStr) { dateRow = headerRow + 1 + i; break; }
    }
  }
  if (dateRow === -1) {
    dateRow = Math.max(lastRow, headerRow) + 1;
    sheet.getRange(dateRow, 1).setValue(targetDate);
  }

  var cell = sheet.getRange(dateRow, catCol);
  var existing = cell.getValue();
  cell.setValue((typeof existing === 'number' ? existing : 0) + amount);
}

function findHeaderRow_(sheet) {
  var maxCheck = Math.min(sheet.getLastRow(), 10);
  for (var r = 1; r <= maxCheck; r++) {
    var rowVals = sheet.getRange(r, 1, 1, Math.min(sheet.getLastColumn(), 20)).getValues()[0];
    for (var c = 0; c < rowVals.length; c++) {
      if (String(rowVals[c]).trim() === 'Makan') return r;
    }
  }
  return 1;
}

function sameDate_(a, b) {
  return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
}

// ---------- Sinkron ke sheet INCOME (Pemasukan) ----------

function updateIncomeGrid_(dateStr, source, amount) {
  var parts = dateStr.split('-');
  var m = parseInt(parts[1], 10);
  var monthName = MONTH_NAMES_ID[m - 1];

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('INCOME');
  if (!sheet) return; // tidak ada sheet INCOME, cukup tercatat di log

  var lastRow = sheet.getLastRow();
  var rowIdx = -1;
  for (var r = 1; r <= lastRow; r++) {
    var v = sheet.getRange(r, 1).getValue();
    if (String(v).trim() === monthName) { rowIdx = r; break; }
  }
  if (rowIdx === -1) return;

  var col;
  if (source === 'Gaji 1') col = 2;
  else if (source === 'Gaji 2') col = 3;
  else return; // sumber "Lainnya" tidak punya kolom baku, cukup tercatat di log

  var cell = sheet.getRange(rowIdx, col);
  var existing = cell.getValue();
  cell.setValue((typeof existing === 'number' ? existing : 0) + amount);
}

// ---------- Util ----------

function formatDate_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(value);
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
