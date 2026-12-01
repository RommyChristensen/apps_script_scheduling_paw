/**
 * Login for the PAW Database (same system as the AOG Youth Puri dashboard).
 *
 * Accounts live in the "Authentication" tab (AUTH_SHEET_NAME), row 1 = headers:
 *
 *   USERNAME | PASSWORD | NAMA | ROLE | STATUS | WAJIB GANTI | TERAKHIR LOGIN | DIPERBARUI OLEH | CATATAN
 *   rommy    | ••••••   | Rommy Christensen | ADMIN | AKTIF | ...
 *
 * ROLE:
 *   ADMIN – everything, manages every account, the only one who can make Core Team / Admin.
 *   CORE  – (Core Team) sees everything, can manage USER accounts.
 *   USER  – view only.
 *
 * - Type a password in plain text. After its first successful login it is
 *   replaced by a salted SHA-256 hash (sha256$<salt>$<hex>), so the tab never
 *   keeps readable passwords. To reset a password, type a new one over it.
 * - Empty PASSWORD or STATUS = NONAKTIF disables an account.
 * - Changing a password, role or status signs that user out everywhere.
 * - WAJIB GANTI = YA (or logging in with the default password) forces a new password.
 *
 * Sessions are random tokens kept in the script cache for SESSION_HOURS
 * (sliding: every request extends it). After MAX_FAILED wrong passwords a
 * username is locked for LOCK_MINUTES.
 */

const AUTH = {
  SESSION_HOURS: 6, // CacheService maximum
  MAX_FAILED: 5,
  LOCK_MINUTES: 15,
  HEADERS: ['USERNAME', 'PASSWORD', 'NAMA', 'ROLE', 'STATUS', 'WAJIB GANTI', 'TERAKHIR LOGIN', 'DIPERBARUI OLEH', 'CATATAN'],
  ROLES: ['USER', 'CORE', 'ADMIN'],
  ROLE_LABELS: { USER: 'User', CORE: 'Core Team', ADMIN: 'Admin' },
  MIN_PASSWORD: 8,
};

/** Thrown for anything that should send the browser back to the login screen. */
function authError_(msg) {
  return new Error('AUTH: ' + msg);
}

function normRole_(v) {
  const r = norm_(v).replace(/\s+/g, '');
  if (r === 'ADMIN') return 'ADMIN';
  if (r === 'CORE' || r === 'CORETEAM') return 'CORE';
  return 'USER';
}

/** The Authentication tab; created with its headers the first time it is needed. */
function getAuthSheet_(ss) {
  let sheet = ss.getSheetByName(AUTH_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(AUTH_SHEET_NAME);
    sheet.getRange(1, 1, 1, AUTH.HEADERS.length).setValues([AUTH.HEADERS]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** Makes sure every AUTH.HEADERS column exists (new ones go at the end). Returns { HEADER: index }. */
function ensureAuthColumns_(sheet) {
  const width = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, width).getDisplayValues()[0].map(norm_);
  const col = {};
  let next = header.length;
  while (next > 0 && !header[next - 1]) next--;
  AUTH.HEADERS.forEach(h => {
    let j = header.indexOf(h);
    if (j < 0) {
      j = next++;
      sheet.getRange(1, j + 1).setValue(h).setFontWeight('bold');
    }
    col[h] = j;
  });
  return col;
}

/** Reads all accounts: [{ row, username, stored, name, role, status, ... }]. */
function readAccounts_(ss) {
  const sheet = getAuthSheet_(ss);
  const values = sheet.getDataRange().getDisplayValues();
  const header = (values[0] || []).map(norm_);
  const c = {};
  AUTH.HEADERS.forEach(h => { c[h] = header.indexOf(h); });
  if (c.USERNAME < 0 || c.PASSWORD < 0) {
    throw new Error('Tab "' + AUTH_SHEET_NAME + '" harus punya kolom USERNAME dan PASSWORD di baris 1.');
  }
  const cell = (row, h) => c[h] >= 0 ? String(row[c[h]] || '').trim() : '';
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const username = cell(values[i], 'USERNAME').toLowerCase();
    if (!username) continue;
    out.push({
      row: i + 1,
      username,
      stored: String(values[i][c.PASSWORD] || ''),
      name: cell(values[i], 'NAMA'),
      role: normRole_(cell(values[i], 'ROLE')),
      status: norm_(cell(values[i], 'STATUS')) === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF',
      mustChange: /^(YA|Y|YES|TRUE|1)$/i.test(cell(values[i], 'WAJIB GANTI')),
      lastLogin: cell(values[i], 'TERAKHIR LOGIN'),
      updatedBy: cell(values[i], 'DIPERBARUI OLEH'),
      note: cell(values[i], 'CATATAN'),
    });
  }
  return out;
}

/** Writes { HEADER: value } on one row of the Authentication tab (as plain text). */
function setAuthCells_(ss, row, values) {
  const sheet = getAuthSheet_(ss);
  const col = ensureAuthColumns_(sheet);
  Object.keys(values).forEach(h => {
    const cell = sheet.getRange(row, col[h] + 1);
    cell.setNumberFormat('@');
    cell.setValue(values[h]);
  });
}

function sha256Hex_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2))
    .join('');
}

function newSalt_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 16);
}

function hashPassword_(password, salt) {
  return 'sha256$' + salt + '$' + sha256Hex_(salt + ':' + password);
}

/** Compares a typed password with the stored value (hash or plain text). */
function passwordMatches_(typed, stored) {
  if (!stored) return false;
  const m = /^sha256\$([^$]+)\$[0-9a-f]{64}$/.exec(stored);
  const candidate = m ? hashPassword_(typed, m[1]) : typed;
  return safeEqual_(candidate, stored);
}

/** String comparison that doesn't stop at the first different character. */
function safeEqual_(a, b) {
  let diff = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}

/** Fingerprint of an account's current credentials; a change ends its sessions. */
function accountStamp_(acc) {
  return sha256Hex_([acc.stored, acc.role, acc.status].join('|')).slice(0, 16);
}

function isUsable_(acc) {
  return !!(acc && acc.stored && acc.status !== 'NONAKTIF');
}

/** True when the typed password is the current default password (see Users.gs). */
function isDefaultPassword_(typed) {
  const stored = PropertiesService.getScriptProperties().getProperty('AUTH_DEFAULT_PW');
  return !!stored && passwordMatches_(typed, stored);
}

/** Called from the login form. Returns { token, user, mustChange } or throws. */
function login(username, password) {
  username = String(username || '').trim().toLowerCase();
  password = String(password || '');
  if (!username || !password) throw new Error('Isi username dan password.');

  const cache = CacheService.getScriptCache();
  const failKey = 'fail:' + username;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= AUTH.MAX_FAILED) {
    throw new Error('Terlalu banyak percobaan. Coba lagi dalam ' + AUTH.LOCK_MINUTES + ' menit.');
  }

  const ss = getSpreadsheet_();
  let acc = readAccounts_(ss).filter(a => a.username === username)[0];
  if (!isUsable_(acc) || !passwordMatches_(password, acc.stored)) {
    cache.put(failKey, String(fails + 1), AUTH.LOCK_MINUTES * 60);
    throw new Error('Username atau password salah.');
  }
  cache.remove(failKey);

  // First login with a plain-text password: replace it with a salted hash.
  if (!/^sha256\$/.test(acc.stored)) {
    const hashed = hashPassword_(password, newSalt_());
    setAuthCells_(ss, acc.row, { PASSWORD: hashed });
    acc = Object.assign({}, acc, { stored: hashed });
  }

  const mustChange = acc.mustChange || isDefaultPassword_(password);
  try { setAuthCells_(ss, acc.row, { 'TERAKHIR LOGIN': now_() }); } catch (e) { /* not essential */ }

  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const session = { username: acc.username, name: acc.name, role: acc.role, stamp: accountStamp_(acc), mustChange };
  cache.put('session:' + token, JSON.stringify(session), AUTH.SESSION_HOURS * 3600);
  return { token, user: publicUser_(session), mustChange };
}

/**
 * Sets a new password for the signed-in user. When the session must change
 * its password (default password / reset) the current one isn't asked again.
 * req = { current?, next }
 */
function changePassword(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss, { allowPwChange: true });
  const next = String(req && req.next || '');
  return withScriptLock_(() => {
    const acc = readAccounts_(ss).filter(a => a.username === session.username)[0];
    if (!session.mustChange && !passwordMatches_(String(req && req.current || ''), acc.stored)) {
      throw new Error('Password lama salah.');
    }
    if (next.length < AUTH.MIN_PASSWORD) throw new Error('Password baru minimal ' + AUTH.MIN_PASSWORD + ' karakter.');
    if (next.toLowerCase() === session.username) throw new Error('Password tidak boleh sama dengan username.');
    if (isDefaultPassword_(next)) throw new Error('Password baru tidak boleh sama dengan password default.');
    if (passwordMatches_(next, acc.stored)) throw new Error('Password baru harus berbeda dari yang lama.');

    const hashed = hashPassword_(next, newSalt_());
    setAuthCells_(ss, acc.row, { PASSWORD: hashed, 'WAJIB GANTI': '', 'DIPERBARUI OLEH': session.username + ' · ' + now_() });
    SpreadsheetApp.flush();
    // Keep this session (its stamp follows the new password); other devices are signed out.
    const fresh = Object.assign({}, acc, { stored: hashed });
    const stored = { username: session.username, name: session.name, role: session.role, stamp: accountStamp_(fresh), mustChange: false };
    CacheService.getScriptCache().put('session:' + token, JSON.stringify(stored), AUTH.SESSION_HOURS * 3600);
    return { user: publicUser_(stored) };
  });
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('session:' + String(token));
  return true;
}

function publicUser_(s) {
  return {
    username: s.username,
    name: s.name || s.username,
    role: s.role,
    roleLabel: AUTH.ROLE_LABELS[s.role] || s.role,
    canManageUsers: s.role === 'ADMIN' || s.role === 'CORE',
    canEdit: s.role === 'ADMIN' || s.role === 'CORE', // add / edit / remove volunteers
    isAdmin: s.role === 'ADMIN',
  };
}

/**
 * Resolves a token to its session, re-checking the account in the sheet so a
 * changed password, role or status takes effect immediately. Throws AUTH: errors.
 */
function requireSession_(token, ss, opts) {
  if (!token || typeof token !== 'string') throw authError_('Silakan masuk dulu.');
  const cache = CacheService.getScriptCache();
  const raw = cache.get('session:' + token);
  if (!raw) throw authError_('Sesi berakhir. Silakan masuk lagi.');
  const s = JSON.parse(raw);
  const acc = readAccounts_(ss).filter(a => a.username === s.username)[0];
  if (!isUsable_(acc) || accountStamp_(acc) !== s.stamp) {
    cache.remove('session:' + token);
    throw authError_('Akun berubah atau dinonaktifkan. Silakan masuk lagi.');
  }
  if (s.mustChange && !(opts && opts.allowPwChange)) {
    throw new Error('PWCHANGE: Buat password baru dulu sebelum melanjutkan.');
  }
  cache.put('session:' + token, raw, AUTH.SESSION_HOURS * 3600); // sliding expiry
  s.name = acc.name || s.name; // a renamed account shows its new name
  return s;
}
