// ========== Konfigurasi ==========
const spreadSheetID = "1KmQThUXmLMQ_b8GhKyLxTYtkOsbXGJtG9FsQAOkJPbg";
const nmSheet       = "Sheet1";   // nama sheet utama
const nmFieldUnik   = "NONIK";    // kolom ID unik (tidak boleh sama)
const rwHeader      = 1;          // baris header (1-based)

// konfigurasi dropdown
const spreadSheetIDDropdown = "1T5QBu8JKEuyAspvwjbkwqesAZ6v8GyFKiLc_lAWURrk";
const nmSheetDropdown       = "Sheet1";
const rwHeaderDropdown      = 1;

// ========== Handler ==========
function doPost(e) {
  try {
    const data   = JSON.parse(e.postData.contents);
    const action = data.action;
    let result   = { success: false, message: "Aksi tidak dikenal" };

    if (action === "create")   result = createData(data);
    if (action === "read")     result = readData(data);
    if (action === "update")   result = updateData(data);
    if (action === "delete")   result = deleteData(data);
    if (action === "dropdown") result = readDropdown(data);

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ========== Helper ==========
function getSheet() {
  return SpreadsheetApp.openById(spreadSheetID).getSheetByName(nmSheet);
}
function getHeaders() {
  return getSheet().getRange(rwHeader, 1, 1, getSheet().getLastColumn()).getValues()[0];
}
function getColIndex(field) {
  return getHeaders().indexOf(field);
}
function trimObj(obj) {
  const out = {};
  for (let k in obj) {
    out[k] = (obj[k] !== null && obj[k] !== undefined) ? String(obj[k]).trim() : "";
  }
  return out;
}

// ========== CREATE ==========
function createData(data) {
  const sheet   = getSheet();
  const headers = getHeaders();

  // cek field unik
  const idxUnik = getColIndex(nmFieldUnik);
  if (idxUnik === -1) return { success: false, message: "Kolom unik tidak ditemukan" };

  const allUnik = sheet.getRange(rwHeader + 1, idxUnik + 1, sheet.getLastRow() - rwHeader).getValues().flat().map(v => String(v).trim());
  if (allUnik.includes(String(data[nmFieldUnik]).trim())) {
    return { success: false, message: nmFieldUnik + " sudah ada" };
  }

  // buat row baru
  const newRow = headers.map(h => (h in data ? String(data[h]).trim() : ""));
  sheet.appendRow(newRow);

  const newId = sheet.getLastRow(); // nomor baris sebagai ID
  return { success: true, message: "Data ditambahkan", id: newId };
}

// ========== READ ==========
function readData(data) {
  const sheet   = getSheet();
  const rows    = sheet.getDataRange().getValues();
  const headers = rows[rwHeader - 1];
  const result  = [];

  for (let i = rwHeader; i < rows.length; i++) {
    let rowObj = { IDDATA: i + 1 }; // ID = nomor baris
    headers.forEach((h, j) => rowObj[h] = rows[i][j]);
    rowObj = trimObj(rowObj);

    if (!data.id || (i + 1) === Number(data.id)) {
      result.push(rowObj);
    }
  }
  return { success: true, data: result };
}

// ========== UPDATE ==========
function updateData(data) {
  if (!data.id) return { success: false, message: "IDDATA (row number) wajib disertakan" };

  const sheet   = getSheet();
  const headers = getHeaders();
  const rowNum  = Number(data.id);

  if (rowNum <= rwHeader || rowNum > sheet.getLastRow()) {
    return { success: false, message: "IDDATA tidak valid" };
  }

  // cek duplikat field unik (kecuali dirinya sendiri)
  const idxUnik = getColIndex(nmFieldUnik);
  if (idxUnik > -1 && data[nmFieldUnik]) {
    const allUnik = sheet.getRange(rwHeader + 1, idxUnik + 1, sheet.getLastRow() - rwHeader).getValues().flat().map(v => String(v).trim());
    const currentVal = String(sheet.getRange(rowNum, idxUnik + 1).getValue()).trim();
    if (String(data[nmFieldUnik]).trim() !== currentVal && allUnik.includes(String(data[nmFieldUnik]).trim())) {
      return { success: false, message: nmFieldUnik + " sudah ada" };
    }
  }

  // update data sesuai header
  headers.forEach((h, j) => {
    if (h in data) {
      sheet.getRange(rowNum, j + 1).setValue(String(data[h]).trim());
    }
  });

  return { success: true, message: "Data diperbarui", id: rowNum };
}

// ========== DELETE ==========
function deleteData(data) {
  if (!data.id) return { success: false, message: "IDDATA (row number) wajib disertakan" };

  const sheet   = getSheet();
  const rowNum  = Number(data.id);

  if (rowNum <= rwHeader || rowNum > sheet.getLastRow()) {
    return { success: false, message: "IDDATA tidak valid" };
  }

  sheet.deleteRow(rowNum);
  return { success: true, message: "Data dihapus", id: rowNum };
}

// ========== DROPDOWN ==========
function readDropdown(data) {
  const sheet   = SpreadsheetApp.openById(spreadSheetIDDropdown).getSheetByName(nmSheetDropdown);
  const rows    = sheet.getDataRange().getValues();
  const headers = rows[rwHeaderDropdown - 1];
  const result  = [];

  for (let i = rwHeaderDropdown; i < rows.length; i++) {
    let rowObj = {};
    headers.forEach((h, j) => rowObj[h] = rows[i][j]);
    rowObj = trimObj(rowObj);
    result.push(rowObj);
  }

  return { success: true, data: result };
}
