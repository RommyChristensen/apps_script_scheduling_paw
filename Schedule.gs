/**
 * Jadwal: weekly service schedule per church, stored one row per slot in the
 * JADWAL tab:
 *
 *   Tanggal | Minggu | Gereja | Group | Urutan | Posisi | Nama | Konfirmasi | Catatan | Diperbarui oleh | Diperbarui pada
 *   2026-12-05 | WEEK I | CP | GROUP 1A | 1 | WL | Catherine Halim | TRUE | ...
 *
 * - Everyone who is logged in can read the schedule.
 * - Admin and Core Team create/edit a service (one church on one date) and tick
 *   Konfirmasi (the volunteer confirmed they can serve).
 * - A church/date with no rows has no schedule yet.
 */

const SCHEDULE_SHEET_NAME = 'JADWAL';
// Per-service info used for the WhatsApp text (one row per church per date).
const INFO_SHEET_NAME = 'JADWAL INFO';
const INFO_FIELDS = [
  ['practiceDate', 'Tanggal Latihan'], ['practiceTime', 'Jam Latihan'], ['practicePlace', 'Tempat Latihan'],
  ['costume', 'Kostum'], ['costumePic', 'PIC Kostum'], ['qc', 'QC Team'], ['foh', 'FOH'], ['assistant', 'Assistant'],
];
const INFO_HEADERS = ['Tanggal', 'Gereja'].concat(INFO_FIELDS.map(f => f[1])).concat(['Diperbarui oleh', 'Diperbarui pada']);
const HISTORY_WEEKS = 12; // weeks of history sent with a month, for streaks
const SCHEDULE_HEADERS = ['Tanggal', 'Minggu', 'Gereja', 'Group', 'Urutan', 'Posisi', 'Nama', 'Konfirmasi', 'Catatan',
  'Diperbarui oleh', 'Diperbarui pada'];
// key = value in the Gereja column; code = value used in the database's Recommended GL column.
const SCHEDULE_CHURCHES = [
  { key: 'CP', label: 'CP', name: 'Central Park', code: 'CP' },
  { key: 'GANCIT', label: 'GANCIT', name: 'Gandaria City', code: 'GC' },
  { key: 'PURI', label: 'PURI', name: 'Puri', code: 'Puri' },
  { key: 'PLUIT', label: 'PLUIT', name: 'Pluit', code: 'Pluit' },
];
const DEFAULT_POSITIONS = ['WL', 'CO-WL', 'SINGER 1 (GL)', 'SINGER 2', 'SINGER 3', 'SINGER 4', 'SINGER 5',
  'LEAD KEYS', 'SYNTHE', 'GUITAR 1', 'BASS', 'DRUM', 'VIOLIN'];
const EXTRA_POSITIONS = ['SINGER 6', 'GUITAR 2', 'SAXOPHONE', 'B1', 'B2'];
const GROUP_OPTIONS = ['GROUP 1A', 'GROUP 1B', 'GROUP 2A', 'GROUP 2B', 'GROUP 3A', 'GROUP 3B', 'GROUP 4A', 'GROUP 4B'];
const SERVICE_WEEKDAY = 6; // Saturday
const ROMAN = ['I', 'II', 'III', 'IV', 'V'];

/** The JADWAL tab; created (with text dates and a checkbox column) the first time it is needed. */
function scheduleSheet_(ss) {
  let sh = ss.getSheetByName(SCHEDULE_SHEET_NAME);
  if (!sh) {
    sh = ensureSheet_(ss, SCHEDULE_SHEET_NAME, SCHEDULE_HEADERS);
    sh.getRange('A2:A').setNumberFormat('@');
    sh.getRange('H2:H').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  }
  return sh;
}

function isoDate_(v, display) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) return Utilities.formatDate(v, TIME_ZONE, 'yyyy-MM-dd');
  const s = String(display || '').trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : s;
}

/** All rows of JADWAL: [{ row, date, week, church, group, order, position, name, confirmed, note, by, at }] */
function readSchedule_(ss) {
  const sh = ss.getSheetByName(SCHEDULE_SHEET_NAME);
  if (!sh) return [];
  const last = sh.getLastRow();
  if (last < 2) return [];
  const range = sh.getRange(2, 1, last - 1, SCHEDULE_HEADERS.length);
  const vals = range.getValues(), disp = range.getDisplayValues();
  const out = [];
  disp.forEach((r, i) => {
    const date = isoDate_(vals[i][0], r[0]);
    const church = norm_(r[2]);
    if (!date || !church) return;
    out.push({
      row: i + 2, date, week: r[1], church, group: String(r[3]).trim(), order: Number(r[4]) || 0,
      position: String(r[5]).trim(), name: String(r[6]).trim(),
      confirmed: vals[i][7] === true || /^(TRUE|YA|Y|1|✔|✓)$/i.test(String(r[7]).trim()),
      note: String(r[8]).trim(), by: String(r[9]).trim(), at: String(r[10]).trim(),
    });
  });
  return out;
}

/** Rewrites every data row of JADWAL in one go, sorted by date, church, order. */
function writeSchedule_(ss, rows) {
  const sh = scheduleSheet_(ss);
  const churchIdx = c => { const i = SCHEDULE_CHURCHES.findIndex(x => x.key === c); return i < 0 ? 99 : i; };
  rows.sort((a, b) => a.date.localeCompare(b.date) || churchIdx(a.church) - churchIdx(b.church) || a.order - b.order);
  const last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, SCHEDULE_HEADERS.length).clearContent();
  if (!rows.length) return;
  sh.getRange(2, 1, rows.length, 1).setNumberFormat('@');
  sh.getRange(2, 1, rows.length, SCHEDULE_HEADERS.length).setValues(rows.map(r => [
    r.date, r.week, r.church, r.group, r.order, r.position, r.name, !!r.confirmed, r.note, r.by, r.at]));
}

// ───────── JADWAL INFO ─────────

function infoSheet_(ss) {
  let sh = ss.getSheetByName(INFO_SHEET_NAME);
  if (!sh) {
    sh = ensureSheet_(ss, INFO_SHEET_NAME, INFO_HEADERS);
    sh.getRange('A2:J').setNumberFormat('@');
  }
  return sh;
}

/** { 'yyyy-MM-dd|CHURCH': { practiceDate, practiceTime, ... } } */
function readInfo_(ss) {
  const sh = ss.getSheetByName(INFO_SHEET_NAME);
  const out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  const range = sh.getRange(2, 1, sh.getLastRow() - 1, INFO_HEADERS.length);
  const vals = range.getValues(), disp = range.getDisplayValues();
  disp.forEach((r, i) => {
    const date = isoDate_(vals[i][0], r[0]), church = norm_(r[1]);
    if (!date || !church) return;
    const info = {};
    INFO_FIELDS.forEach((f, j) => { info[f[0]] = j === 0 ? isoDate_(vals[i][2], r[2]) : String(r[2 + j]).trim(); });
    out[date + '|' + church] = info;
  });
  return out;
}

function writeInfo_(ss, map, by, at) {
  const sh = infoSheet_(ss);
  const keys = Object.keys(map).sort();
  const last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, INFO_HEADERS.length).clearContent();
  if (!keys.length) return;
  const rows = keys.map(k => {
    const [date, church] = k.split('|'), info = map[k];
    return [date, church].concat(INFO_FIELDS.map(f => info[f[0]] || '')).concat([info.by || by, info.at || at]);
  });
  sh.getRange(2, 1, rows.length, INFO_HEADERS.length).setNumberFormat('@');
  sh.getRange(2, 1, rows.length, INFO_HEADERS.length).setValues(rows);
}

function parseIso_(iso) {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(y, m - 1, d);
}
function addDays_(iso, n) {
  const dt = parseIso_(iso);
  dt.setDate(dt.getDate() + n);
  return Utilities.formatDate(dt, TIME_ZONE, 'yyyy-MM-dd');
}

/**
 * Serving stats per (lowercased) name, as of today:
 * { last, next, nextChurch, streak (Saturdays in a row up to the last one), count8 (last 8 weeks) }
 */
function serveStats_(ss) {
  const today = Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd');
  let lastSat = today;
  while (parseIso_(lastSat).getDay() !== SERVICE_WEEKDAY) lastSat = addDays_(lastSat, -1);
  const from8 = addDays_(lastSat, -7 * 7);
  const byName = {};
  readSchedule_(ss).forEach(r => {
    if (!r.name) return;
    const k = r.name.toLowerCase().replace(/\s+/g, ' ').trim();
    (byName[k] = byName[k] || {})[r.date] = r.church;
  });
  const out = {};
  Object.keys(byName).forEach(k => {
    const dates = byName[k];
    const all = Object.keys(dates).sort();
    const past = all.filter(d => d <= today), future = all.filter(d => d > today);
    let streak = 0, d = lastSat;
    while (dates[d]) { streak++; d = addDays_(d, -7); }
    out[k] = {
      last: past.length ? past[past.length - 1] : '',
      next: future.length ? future[0] : '',
      nextChurch: future.length ? dates[future[0]] : '',
      streak,
      count8: past.filter(x => x >= from8).length,
    };
  });
  return out;
}

/** Saturdays (yyyy-MM-dd) of a month 'yyyy-MM'. */
function serviceDates_(month) {
  const [y, m] = month.split('-').map(Number);
  const out = [];
  for (let d = 1; d <= 31; d++) {
    const dt = new Date(y, m - 1, d);
    if (dt.getMonth() !== m - 1) break;
    if (dt.getDay() === SERVICE_WEEKDAY) out.push(Utilities.formatDate(dt, TIME_ZONE, 'yyyy-MM-dd'));
  }
  return out;
}

function weekLabel_(date) {
  const day = Number(date.slice(8, 10));
  return 'WEEK ' + ROMAN[Math.min(4, Math.floor((day - 1) / 7))];
}

function monthOf_(value) {
  const s = String(value || '');
  if (/^\d{4}-\d{2}/.test(s)) return s.slice(0, 7);
  return Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM');
}

function schedulePayload_(ss, session, month) {
  const dates = serviceDates_(month);
  const all = readSchedule_(ss);
  const start = month + '-01', histFrom = addDays_(start, -7 * HISTORY_WEEKS);
  const infoAll = readInfo_(ss);
  const infos = {}, lastInfo = {};
  Object.keys(infoAll).sort().forEach(k => {
    const [date, church] = k.split('|');
    if (date.slice(0, 7) === month) infos[k] = infoAll[k];
    // Most recent rehearsal time/place per church, as defaults for a new service.
    if (date < addDays_(month + '-01', 40) && (infoAll[k].practiceTime || infoAll[k].practicePlace)) {
      lastInfo[church] = { practiceTime: infoAll[k].practiceTime, practicePlace: infoAll[k].practicePlace };
    }
  });
  return {
    infos,
    lastInfo,
    history: all.filter(r => r.name && r.date >= histFrom && r.date < start).map(r => ({ date: r.date, name: r.name })),
    month,
    weeks: dates.map(d => ({ date: d, label: weekLabel_(d) })),
    churches: SCHEDULE_CHURCHES,
    defaultPositions: DEFAULT_POSITIONS,
    positionTypes: DEFAULT_POSITIONS.concat(EXTRA_POSITIONS),
    groupOptions: GROUP_OPTIONS,
    slots: all.filter(r => r.date.slice(0, 7) === month).map(r => {
      const o = Object.assign({}, r); delete o.row; return o;
    }),
    canEdit: canEditVolunteers_(session),
  };
}

/** Called by the page: the schedule of one month ('yyyy-MM'; default this month). */
function getSchedule(token, month) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  return schedulePayload_(ss, session, monthOf_(month));
}

/**
 * Saves one service (one church on one date), replacing its previous slots.
 * req = { date: 'yyyy-MM-dd', church: 'CP', group, slots: [{ position, name, confirmed, note }] }
 * An empty slots list removes the service.
 */
function saveService(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireEditor_(session);
  const date = String(req && req.date || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Tanggal tidak valid.');
  const church = norm_(req.church);
  if (!SCHEDULE_CHURCHES.some(c => c.key === church)) throw new Error('Gereja tidak valid.');
  const group = String(req.group || '').replace(/\s+/g, ' ').trim().slice(0, 40);
  const slots = Array.isArray(req.slots) ? req.slots : [];
  if (slots.length > 40) throw new Error('Terlalu banyak posisi.');
  const clean = (v, n) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^[=+\-@]+/, '').slice(0, n);

  return withScriptLock_(() => {
    const at = now_(), by = who_(session);
    const fresh = slots.map((s, i) => ({
      date, week: weekLabel_(date), church, group, order: i + 1,
      position: clean(s.position, 40) || 'POSISI ' + (i + 1), name: clean(s.name, 80),
      confirmed: !!s.confirmed && !!clean(s.name, 80), note: clean(s.note, 200), by, at,
    }));
    const keep = readSchedule_(ss).filter(r => !(r.date === date && r.church === church));
    writeSchedule_(ss, keep.concat(fresh));
    const infoMap = readInfo_(ss);
    const key = date + '|' + church;
    if (fresh.length && req.info) {
      const info = {};
      INFO_FIELDS.forEach(f => { info[f[0]] = String(req.info[f[0]] == null ? '' : req.info[f[0]]).replace(/\s+/g, ' ').trim().replace(/^[=+\-]+/, '').slice(0, 120); });
      if (!/^\d{4}-\d{2}-\d{2}$/.test(info.practiceDate)) info.practiceDate = '';
      infoMap[key] = Object.assign(info, { by, at });
      writeInfo_(ss, infoMap, by, at);
    } else if (!fresh.length && infoMap[key]) {
      delete infoMap[key];
      writeInfo_(ss, infoMap, by, at);
    }
    SpreadsheetApp.flush();
    const filled = fresh.filter(r => r.name).length;
    logChange_(ss, session, 'Jadwal', church + ' · ' + date,
      fresh.length ? (group ? group + ' · ' : '') + filled + '/' + fresh.length + ' posisi terisi' : 'Jadwal dihapus');
    return schedulePayload_(ss, session, date.slice(0, 7));
  });
}

/** Ticks / unticks Konfirmasi for one slot. req = { date, church, order, name, confirmed } */
function setSlotConfirm(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireEditor_(session);
  return withScriptLock_(() => {
    const rows = readSchedule_(ss);
    const r = rows.filter(x => x.date === req.date && x.church === norm_(req.church) && x.order === Number(req.order))[0];
    if (!r || norm_(r.name) !== norm_(req.name)) throw new Error('Jadwal sudah berubah. Refresh dulu lalu coba lagi.');
    if (!r.name) throw new Error('Posisi ini belum diisi.');
    const sh = scheduleSheet_(ss);
    sh.getRange(r.row, 8).setValue(!!req.confirmed);
    sh.getRange(r.row, 10, 1, 2).setValues([[who_(session), now_()]]);
    SpreadsheetApp.flush();
    return schedulePayload_(ss, session, req.date.slice(0, 7));
  });
}
