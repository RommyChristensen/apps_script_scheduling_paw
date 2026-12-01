/**
 * PAW AOG JKT – Volunteer Directory (web app)
 * Shows the "DATABASE AOG JKT" sheet behind a login (see Auth.gs / Users.gs).
 *
 * Deploy: Deploy → New deployment → Web app
 *   Execute as: Me · Who has access: Anyone (the app asks for a login itself).
 */

// The "SCHEDULING PAW AOG JKT - APPS" spreadsheet (the long ID in its URL).
const SPREADSHEET_ID = '14mPqqlsUydi8dl2FA1rrFSM776iEQ88NtsHOqhwfJRU';
const SHEET_NAME = 'DATABASE AOG JKT';
const AUTH_SHEET_NAME = 'Authentication';
const TIME_ZONE = 'Asia/Jakarta';
const HEADER_ROW = 2; // headers are in row 2, data starts in row 3

// field: [header text in the sheet, column letter to use if the header isn't found]
const COLUMNS = {
  name:        ['Nama', 'C'],
  role:        ['Role', 'D'],
  gender:      ['M/F', 'E'],
  status:      ['Status Pelayanan', 'F'],
  church:      ['Gereja Lokal', 'G'],
  pengg:       ['Pengembalaan', 'H'],
  assignedGL:  ['Assigned GL', 'I'],
  recommended: ['Recommended GL', 'J'],
  notes:       ['Notes', 'K'],
  deptLain:    ['Pelayanan Dept Lain', 'L'],
  deptName:    ['Dept lain', 'M'],
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('PAW Database · AOG JKT')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    // ALLOWALL lets the installable launcher (docs/) show the app full screen inside its own page.
    // The app still needs a login and every data call needs the session token.
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

let SS_ = null;
function getSpreadsheet_() {
  if (!SS_) SS_ = SpreadsheetApp.openById(SPREADSHEET_ID);
  return SS_;
}

function norm_(v) {
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();
}

function now_() {
  return Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd HH:mm');
}

/** Runs fn while holding the script lock, so two people can't write the Authentication tab at once. */
function withScriptLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Sedang ada yang menyimpan. Coba lagi sebentar.');
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Called by the page after login. Returns plain objects only (no Date objects). */
function getVolunteers(token) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  const data = readVolunteers_(ss);
  data.user = publicUser_(session);
  return data;
}

function readVolunteers_(ss) {
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('Sheet "' + SHEET_NAME + '" not found.');
  const range = sheet.getDataRange();
  const values = range.getValues();
  const display = range.getDisplayValues(); // exactly what the sheet shows (dates, NIJ, ...)
  const header = (values[HEADER_ROW - 1] || []).map(norm_);

  // Every column with a header, for the "Filter ☰" column picker.
  const columns = [];
  (display[HEADER_ROW - 1] || []).forEach((h, i) => {
    const label = String(h).replace(/\s+/g, ' ').trim();
    if (label) columns.push({ key: 'c' + i, label });
  });

  const col = {};
  Object.keys(COLUMNS).forEach(k => {
    const [title, letter] = COLUMNS[k];
    const i = header.indexOf(norm_(title));
    col[k] = i >= 0 ? i : letter.charCodeAt(0) - 65;
  });

  const clean = v => {
    const s = String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
    return /^(none|null|false|-|n\/a)$/i.test(s) ? '' : s;
  };
  const titleCase = s => s.length <= 3 ? s.toUpperCase() : s.charAt(0).toUpperCase() + s.slice(1);

  const stats = serveStats_(ss);
  const people = [];
  for (let r = HEADER_ROW; r < values.length; r++) {
    const row = values[r];
    const name = clean(row[col.name]).replace(/\?+$/, '').trim();
    if (!name) continue;
    const role = clean(row[col.role]);
    const status = clean(row[col.status]) || 'Unknown';
    people.push({
      id: r + 1,
      name,
      role,
      roles: role.split(/[,/&]+/).map(s => s.trim()).filter(Boolean).map(titleCase),
      gender: clean(row[col.gender]).toUpperCase(),
      status,
      active: /^(aktif|active)/i.test(status),
      church: clean(row[col.church]) || 'Unknown',
      pengg: clean(row[col.pengg]) || 'Not set',
      assignedGL: clean(row[col.assignedGL]).replace(/\.0$/, ''),
      recommended: clean(row[col.recommended]).split(/\s*,\s*/).filter(Boolean),
      notes: clean(row[col.notes]),
      deptLain: /^(yes|ya|true)$/i.test(clean(row[col.deptLain])),
      deptName: clean(row[col.deptName]),
      serve: stats[name.toLowerCase().replace(/\s+/g, ' ').trim()] || { last: '', next: '', nextChurch: '', streak: 0, count8: 0 },
      cells: columns.reduce((o, c) => {
        o[c.key] = String(display[r][Number(c.key.slice(1))] || '').trim();
        return o;
      }, {}),
    });
  }
  return { columns, people, updatedAt: new Date().toISOString() };
}
