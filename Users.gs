/**
 * "Kelola pengguna": accounts in the Authentication tab, managed from the app.
 *
 * - ADMIN manages every account, sets the default password and deletes accounts.
 *   Only an admin can make someone Core Team or Admin.
 * - CORE (Core Team) manages USER accounts only: add, edit, reset password,
 *   deactivate / re-activate.
 * - New accounts and "Reset password" get the default password, and the user
 *   must set a new one on their first login (WAJIB GANTI = YA).
 * - Deactivate = STATUS NONAKTIF (signed out at once, can be re-activated).
 *
 * The default password is kept only as a salted hash in Script Properties
 * (AUTH_DEFAULT_PW), never in the sheet. New accounts receive that same hash.
 */

const USERNAME_RE = /^[a-z0-9][a-z0-9._-]{2,29}$/;

function requireManager_(session) {
  if (session.role !== 'ADMIN' && session.role !== 'CORE') {
    throw new Error('Hanya Admin dan Core Team yang bisa mengelola pengguna.');
  }
}

/** The account if this session may manage it (admin: all; core team: USER accounts). */
function manageable_(session, accounts, username) {
  const acc = accounts.filter(a => a.username === String(username || '').trim().toLowerCase())[0];
  if (!acc) throw new Error('Akun "' + username + '" tidak ditemukan. Refresh dulu.');
  if (session.role === 'ADMIN' || acc.role === 'USER') return acc;
  throw new Error('Core Team hanya bisa mengelola akun User.');
}

function activeAdmins_(accounts) {
  return accounts.filter(a => a.role === 'ADMIN' && a.status !== 'NONAKTIF' && a.stored);
}

function defaultPasswordHash_() {
  return PropertiesService.getScriptProperties().getProperty('AUTH_DEFAULT_PW') || '';
}

/** Called from the browser: the accounts list for the Kelola pengguna page. */
function getUsers(token) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireManager_(session);
  return usersPayload_(ss, session);
}

/** Creates (u.isNew) or updates an account. u = { isNew, username, name, role, note } */
function saveUser(token, u) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireManager_(session);
  if (!u) throw new Error('Data pengguna tidak valid.');
  const username = String(u.username || '').trim().toLowerCase();
  const admin = session.role === 'ADMIN';
  const role = String(u.role || 'USER').toUpperCase();
  if (AUTH.ROLES.indexOf(role) < 0) throw new Error('Pilih role: User, Core Team atau Admin.');
  if (!admin && role !== 'USER') throw new Error('Hanya Admin yang bisa menjadikan seseorang Core Team atau Admin.');
  const name = String(u.name || '').replace(/\s+/g, ' ').trim().slice(0, 80);
  if (!name) throw new Error('Isi nama.');
  const note = String(u.note || '').replace(/\s+/g, ' ').trim().slice(0, 200);

  return withScriptLock_(() => {
    const accounts = readAccounts_(ss);
    const stamp = session.username + ' · ' + now_();
    const sheet = getAuthSheet_(ss);
    const col = ensureAuthColumns_(sheet);

    if (u.isNew) {
      if (!USERNAME_RE.test(username)) throw new Error('Username 3–30 karakter: huruf kecil, angka, titik, minus atau garis bawah.');
      if (accounts.some(a => a.username === username)) throw new Error('Username "' + username + '" sudah dipakai.');
      const def = defaultPasswordHash_();
      if (!def) throw new Error('Admin belum mengatur default password. Atur dulu di halaman ini.');
      const row = Math.max(sheet.getLastRow(), 1) + 1;
      const values = { USERNAME: username, PASSWORD: def, NAMA: name, ROLE: role, STATUS: 'AKTIF',
        'WAJIB GANTI': 'YA', 'TERAKHIR LOGIN': '', 'DIPERBARUI OLEH': stamp, CATATAN: note };
      Object.keys(values).forEach(h => {
        const cell = sheet.getRange(row, col[h] + 1);
        cell.setNumberFormat('@');
        cell.setValue(values[h]);
      });
    } else {
      const acc = manageable_(session, accounts, username);
      if (acc.username === session.username && role !== acc.role) throw new Error('Kamu tidak bisa mengubah role akunmu sendiri.');
      if (acc.role === 'ADMIN' && role !== 'ADMIN' && acc.status !== 'NONAKTIF' && activeAdmins_(accounts).length <= 1) {
        throw new Error('Ini admin aktif terakhir. Buat admin lain dulu.');
      }
      setAuthCells_(ss, acc.row, { NAMA: name, ROLE: role, CATATAN: note, 'DIPERBARUI OLEH': stamp });
    }
    SpreadsheetApp.flush();
    return usersPayload_(ss, session);
  });
}

/** Deactivate (active = false) or re-activate an account. */
function setUserActive(token, username, active) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireManager_(session);
  return withScriptLock_(() => {
    const accounts = readAccounts_(ss);
    const acc = manageable_(session, accounts, username);
    if (!active) {
      if (acc.username === session.username) throw new Error('Kamu tidak bisa menonaktifkan akunmu sendiri.');
      if (acc.role === 'ADMIN' && activeAdmins_(accounts).length <= 1) throw new Error('Ini admin aktif terakhir. Buat admin lain dulu.');
    }
    setAuthCells_(ss, acc.row, { STATUS: active ? 'AKTIF' : 'NONAKTIF', 'DIPERBARUI OLEH': session.username + ' · ' + now_() });
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('fail:' + acc.username);
    return usersPayload_(ss, session);
  });
}

/** Sets the account back to the default password; the user must change it on next login. */
function resetUserPassword(token, username) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireManager_(session);
  return withScriptLock_(() => {
    const acc = manageable_(session, readAccounts_(ss), username);
    if (acc.username === session.username) throw new Error('Untuk akunmu sendiri, pakai "Ganti password".');
    const def = defaultPasswordHash_();
    if (!def) throw new Error('Admin belum mengatur default password.');
    setAuthCells_(ss, acc.row, { PASSWORD: def, 'WAJIB GANTI': 'YA', 'DIPERBARUI OLEH': session.username + ' · ' + now_() });
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('fail:' + acc.username); // lift a lock-out too
    return usersPayload_(ss, session);
  });
}

/** Admin only: removes the account row for good. */
function deleteUser(token, username) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  if (session.role !== 'ADMIN') throw new Error('Hanya Admin yang bisa menghapus akun.');
  return withScriptLock_(() => {
    const accounts = readAccounts_(ss);
    const acc = manageable_(session, accounts, username);
    if (acc.username === session.username) throw new Error('Kamu tidak bisa menghapus akunmu sendiri.');
    if (acc.role === 'ADMIN' && acc.status !== 'NONAKTIF' && activeAdmins_(accounts).length <= 1) {
      throw new Error('Ini admin aktif terakhir.');
    }
    getAuthSheet_(ss).deleteRow(acc.row);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('fail:' + acc.username);
    return usersPayload_(ss, session);
  });
}

/** Admin only: sets the default password used for new accounts and resets. */
function setDefaultPassword(token, password) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  if (session.role !== 'ADMIN') throw new Error('Hanya Admin yang bisa mengatur default password.');
  password = String(password || '');
  if (password.length < AUTH.MIN_PASSWORD) throw new Error('Default password minimal ' + AUTH.MIN_PASSWORD + ' karakter.');
  const props = PropertiesService.getScriptProperties();
  props.setProperty('AUTH_DEFAULT_PW', hashPassword_(password, newSalt_()));
  props.setProperty('AUTH_DEFAULT_META', JSON.stringify({ by: session.username, at: now_() }));
  return usersPayload_(ss, session);
}

function usersPayload_(ss, session) {
  const admin = session.role === 'ADMIN';
  let meta = null;
  try { meta = JSON.parse(PropertiesService.getScriptProperties().getProperty('AUTH_DEFAULT_META') || 'null'); } catch (e) { meta = null; }
  return {
    users: readAccounts_(ss).map(a => ({
      username: a.username, name: a.name, role: a.role, roleLabel: AUTH.ROLE_LABELS[a.role],
      active: a.status !== 'NONAKTIF', hasPassword: !!a.stored, mustChange: a.mustChange,
      note: a.note, lastLogin: a.lastLogin, updatedBy: a.updatedBy,
      self: a.username === session.username,
      canManage: admin || a.role === 'USER',
    })).sort((x, y) => AUTH.ROLES.indexOf(y.role) - AUTH.ROLES.indexOf(x.role) || x.name.localeCompare(y.name)),
    roles: (admin ? AUTH.ROLES : ['USER']).map(r => ({ key: r, label: AUTH.ROLE_LABELS[r] })),
    isAdmin: admin,
    defaultSet: !!defaultPasswordHash_(),
    defaultMeta: admin ? meta : null,
  };
}
