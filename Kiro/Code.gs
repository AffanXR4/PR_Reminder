// ============================================================
//  PR Reminder — Google Apps Script Backend
//  Tempel kode ini di: script.google.com → New Project
//  Lalu Deploy → New Deployment → Web App
//    - Execute as: Me
//    - Who has access: Anyone
//  Salin Web App URL ke kolom pengaturan di index.html
// ============================================================

const SHEET_NAME = 'PR Data';
const HEADERS    = ['ID', 'Judul', 'Mata Pelajaran', 'Deadline', 'Catatan', 'Selesai', 'Dibuat'];

// ── Utility: ambil atau buat sheet ──────────────────────────
function getSheet() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);

    // Format header
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setBackground('#6366f1')
               .setFontColor('white')
               .setFontWeight('bold');
    sheet.setColumnWidth(1, 160);  // ID
    sheet.setColumnWidth(2, 260);  // Judul
    sheet.setColumnWidth(3, 160);  // Mapel
    sheet.setColumnWidth(4, 180);  // Deadline
    sheet.setColumnWidth(5, 260);  // Catatan
    sheet.setColumnWidth(6, 80);   // Selesai
    sheet.setColumnWidth(7, 180);  // Dibuat
  }
  return sheet;
}

// ── CORS helper ─────────────────────────────────────────────
function makeResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Router ──────────────────────────────────────────────────
function doGet(e) {
  const action = e.parameter.action || 'getAll';
  try {
    if (action === 'getAll') return makeResponse(getAllPRs());
    return makeResponse({ error: 'Unknown action' });
  } catch (err) {
    return makeResponse({ error: err.message });
  }
}

function doPost(e) {
  try {
    const body   = JSON.parse(e.postData.contents);
    const action = body.action;

    if (action === 'add')    return makeResponse(addPR(body.data));
    if (action === 'update') return makeResponse(updatePR(body.data));
    if (action === 'delete') return makeResponse(deletePR(body.id));
    if (action === 'sync')   return makeResponse(syncAll(body.data));

    return makeResponse({ error: 'Unknown action' });
  } catch (err) {
    return makeResponse({ error: err.message });
  }
}

// ── CRUD ────────────────────────────────────────────────────

/** Ambil semua PR dari sheet → array of objects */
function getAllPRs() {
  const sheet  = getSheet();
  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return { ok: true, data: [] };

  const rows = values.slice(1).map(r => ({
    id:        String(r[0]),
    title:     r[1],
    subject:   r[2],
    deadline:  r[3],
    desc:      r[4],
    done:      r[5] === true || r[5] === 'TRUE' || r[5] === 'true',
    createdAt: r[6]
  }));
  return { ok: true, data: rows };
}

/** Tambah satu PR baru */
function addPR(pr) {
  const sheet = getSheet();
  sheet.appendRow([
    pr.id,
    pr.title,
    pr.subject  || '',
    pr.deadline,
    pr.desc     || '',
    pr.done     ? 'TRUE' : 'FALSE',
    pr.createdAt || new Date().toISOString()
  ]);
  return { ok: true };
}

/** Update PR berdasarkan ID */
function updatePR(pr) {
  const sheet  = getSheet();
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(pr.id)) {
      sheet.getRange(i + 1, 1, 1, 7).setValues([[
        pr.id,
        pr.title,
        pr.subject  || '',
        pr.deadline,
        pr.desc     || '',
        pr.done     ? 'TRUE' : 'FALSE',
        pr.createdAt || values[i][6]
      ]]);
      return { ok: true };
    }
  }
  return { ok: false, error: 'PR tidak ditemukan' };
}

/** Hapus PR berdasarkan ID */
function deletePR(id) {
  const sheet  = getSheet();
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return { ok: true };
    }
  }
  return { ok: false, error: 'PR tidak ditemukan' };
}

/**
 * Sync penuh: timpa seluruh isi sheet dengan data dari client.
 * Dipakai saat pertama kali connect (push localStorage → sheet).
 */
function syncAll(prList) {
  const sheet = getSheet();
  // Hapus semua baris data (bukan header)
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) sheet.deleteRows(2, lastRow - 1);

  // Tulis ulang
  if (prList && prList.length > 0) {
    const rows = prList.map(pr => [
      pr.id,
      pr.title,
      pr.subject  || '',
      pr.deadline,
      pr.desc     || '',
      pr.done     ? 'TRUE' : 'FALSE',
      pr.createdAt || new Date().toISOString()
    ]);
    sheet.getRange(2, 1, rows.length, 7).setValues(rows);
  }
  return { ok: true, synced: prList ? prList.length : 0 };
}
