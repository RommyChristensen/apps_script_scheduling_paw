/**
 * Add / edit / remove volunteers in DATABASE AOG JKT (Admin and Core Team only).
 *
 * - Only cells that actually changed are written; formula cells (e.g. the
 *   "No" column, =SEQUENCE) and the No column itself are never touched.
 * - Before writing, the server checks the row still holds the same person, so
 *   a row that moved in the meantime is never overwritten by mistake.
 * - Remove = the row is first copied to the "Arsip Volunteer" tab (when, who,
 *   reason), then the rows below move up (from the Nama column onward, so the
 *   No formula stays where it is).
 * - Every change is written to the "Log Perubahan" tab.
 */

const LOG_SHEET_NAME = 'Log Perubahan';
const ARCHIVE_SHEET_NAME = 'Arsip Volunteer';

function canEditVolunteers_(session) {
  return session.role === 'ADMIN' || session.role === 'CORE';
}

function requireEditor_(session) {
  if (!canEditVolunteers_(session)) throw new Error('Hanya Admin dan Core Team yang bisa mengubah data volunteer.');
}

/** Header labels of DATABASE AOG JKT, cleaned the same way as readVolunteers_. */
function dbHeader_(sheet) {
  const lastCol = sheet.getLastColumn();
  return sheet.getRange(HEADER_ROW, 1, 1, lastCol).getDisplayValues()[0]
    .map(h => String(h).replace(/\s+/g, ' ').trim());
}

/** Last row (1-based) that has a name; 0 when there is none. */
function lastNameRow_(sheet, nameIdx) {
  const last = sheet.getLastRow();
  if (last <= HEADER_ROW) return HEADER_ROW;
  const names = sheet.getRange(HEADER_ROW + 1, nameIdx + 1, last - HEADER_ROW, 1).getDisplayValues();
  for (let i = names.length - 1; i >= 0; i--) if (String(names[i][0]).trim()) return HEADER_ROW + 1 + i;
  return HEADER_ROW;
}

function isDateLabel_(label) { return /tgl|tanggal|lahir|date/i.test(label); }
function isTextLabel_(label) { return /^(nij|wa|whatsapp|no\.? ?wa|no\.? ?hp|telp|phone)$/i.test(label); }
function isNoLabel_(label) { return /^no\.?$/i.test(label); }

function cellString_(value, display) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value)) {
    return Utilities.formatDate(value, TIME_ZONE, 'yyyy-MM-dd');
  }
  return String(display == null ? '' : display).trim();
}

/** Checks that the row still holds the person the browser showed. */
function checkRow_(sheet, row, nameIdx, expectedName) {
  row = Number(row);
  if (!(row > HEADER_ROW) || row > sheet.getLastRow()) throw new Error('Baris tidak ditemukan. Refresh dulu.');
  const current = String(sheet.getRange(row, nameIdx + 1).getDisplayValue()).trim();
  if (norm_(current) !== norm_(expectedName)) {
    throw new Error('Data di sheet sudah berubah (baris bergeser). Refresh dulu lalu coba lagi.');
  }
  return row;
}

/**
 * Creates (req.isNew) or updates a volunteer.
 * req = { isNew, row?, name? (current name, for the safety check),
 *         fields: [{ key: 'c<index>', label, value }] }
 * Dates come as yyyy-mm-dd. Returns { data, row, changes }.
 */
function saveVolunteer(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireEditor_(session);
  if (!req || !Array.isArray(req.fields)) throw new Error('Data tidak valid.');

  return withScriptLock_(() => {
    const sheet = ss.getSheetByName(SHEET_NAME);
    const header = dbHeader_(sheet);
    const lastCol = header.length;
    const nameIdx = header.findIndex(h => /^nama/i.test(h));
    if (nameIdx < 0) throw new Error('Kolom Nama tidak ditemukan di ' + SHEET_NAME + '.');

    const fields = req.fields.map(f => ({
      idx: Number(String(f.key || '').replace(/^c/, '')),
      label: String(f.label || ''),
      value: String(f.value == null ? '' : f.value).replace(/\r/g, '').trim(),
    }));
    fields.forEach(f => {
      if (!(f.idx >= 0 && f.idx < lastCol) || header[f.idx] !== f.label) {
        throw new Error('Kolom di sheet sudah berubah. Refresh dulu lalu coba lagi.');
      }
    });
    const nameField = fields.filter(f => f.idx === nameIdx)[0];
    const newName = nameField ? nameField.value : '';

    let row;
    if (req.isNew) {
      if (!newName) throw new Error('Isi nama volunteer.');
      row = lastNameRow_(sheet, nameIdx) + 1;
    } else {
      row = checkRow_(sheet, req.row, nameIdx, req.name);
      if (nameField && !newName) throw new Error('Nama tidak boleh kosong.');
    }
    if (newName) {
      const names = sheet.getRange(HEADER_ROW + 1, nameIdx + 1, Math.max(1, lastNameRow_(sheet, nameIdx) - HEADER_ROW), 1).getDisplayValues();
      const dup = names.findIndex((n, i) => norm_(n[0]) === norm_(newName) && HEADER_ROW + 1 + i !== row);
      if (dup >= 0) throw new Error('Nama "' + newName + '" sudah ada di baris ' + (HEADER_ROW + 1 + dup) + '.');
    }

    const range = sheet.getRange(row, 1, 1, lastCol);
    const values = range.getValues()[0], display = range.getDisplayValues()[0], formulas = range.getFormulas()[0];
    const changes = [];
    fields.forEach(f => {
      if (isNoLabel_(f.label) || formulas[f.idx]) return;
      const before = cellString_(values[f.idx], display[f.idx]);
      if (before === f.value) return;
      const cell = sheet.getRange(row, f.idx + 1);
      const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(f.value);
      if (isDateLabel_(f.label) && m) {
        cell.setValue(new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
        cell.setNumberFormat('dd mmm yyyy');
      } else if (isTextLabel_(f.label)) {
        cell.setNumberFormat('@');
        cell.setValue(f.value);
      } else if (/^\d{1,5}$/.test(f.value)) {
        cell.setValue(Number(f.value)); // e.g. Assigned GL 4, Tahun Join Servo 2025
      } else {
        cell.setValue(/^[=+\-]/.test(f.value) ? "'" + f.value : f.value); // never turn input into a formula
      }
      changes.push(f.label + ': ' + (before || '—') + ' → ' + (f.value || '—'));
    });
    SpreadsheetApp.flush();

    if (req.isNew || changes.length) {
      logChange_(ss, session, req.isNew ? 'Tambah' : 'Edit', newName || req.name, req.isNew ? 'Volunteer baru (' + changes.length + ' kolom diisi)' : changes.join('\n'));
    }
    const data = readVolunteers_(ss);
    data.user = publicUser_(session);
    return { data, row, changes: changes.length };
  });
}

/** Removes a volunteer: archive the row, then move the rows below up. req = { row, name, reason } */
function deleteVolunteer(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireEditor_(session);
  return withScriptLock_(() => {
    const sheet = ss.getSheetByName(SHEET_NAME);
    const header = dbHeader_(sheet);
    const lastCol = header.length;
    const nameIdx = header.findIndex(h => /^nama/i.test(h));
    const row = checkRow_(sheet, req && req.row, nameIdx, req && req.name);
    const reason = String(req.reason || '').replace(/\s+/g, ' ').trim().slice(0, 300);
    const rowDisplay = sheet.getRange(row, 1, 1, lastCol).getDisplayValues()[0];

    // 1. Archive
    const archive = ensureSheet_(ss, ARCHIVE_SHEET_NAME, ['Dihapus pada', 'Dihapus oleh', 'Alasan'].concat(header));
    archive.appendRow([now_(), who_(session), reason].concat(rowDisplay.map(v => (/^[=+\-]/.test(v) ? "'" + v : v))));

    // 2. Move the rows below up (Nama column → last column only; formulas left of it stay put).
    const lastRow = lastNameRow_(sheet, nameIdx);
    const startCol = nameIdx + 1, width = lastCol - nameIdx;
    if (row < lastRow) sheet.getRange(row + 1, startCol, lastRow - row, width).moveTo(sheet.getRange(row, startCol));
    sheet.getRange(lastRow, startCol, 1, width).clearContent();
    SpreadsheetApp.flush();

    logChange_(ss, session, 'Hapus', req.name, 'Dipindah ke ' + ARCHIVE_SHEET_NAME + (reason ? '. Alasan: ' + reason : ''));
    const data = readVolunteers_(ss);
    data.user = publicUser_(session);
    return { data };
  });
}

function who_(session) {
  return session.username + ' (' + (AUTH.ROLE_LABELS[session.role] || session.role) + ')';
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function logChange_(ss, session, action, name, details) {
  try {
    ensureSheet_(ss, LOG_SHEET_NAME, ['Waktu', 'Oleh', 'Aksi', 'Nama', 'Perubahan'])
      .appendRow([now_(), who_(session), action, name, details]);
  } catch (e) { /* the change itself is saved; the log is not essential */ }
}
