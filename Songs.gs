/**
 * Song Bank: songs grouped by album, with album covers and lyrics files.
 *
 *   SONG BANK  : ID | Judul | Artis | Album | YouTube | Lirik File ID | Lirik Nama | BPM | Base Key | Struktur |
 *                Dibuat oleh | Dibuat pada | Diperbarui oleh | Diperbarui pada
 *   SONG ALBUM : Artis | Album | Cover File ID | Diperbarui oleh | Diperbarui pada
 *   DETAIL ARANSEMEN : Song ID | Judul | Urutan | Bagian | Chord | Diperbarui oleh | Diperbarui pada  (one row per section)
 *   BANK LIRIK : Song ID | Judul | Lirik | Diperbarui oleh | Diperbarui pada
 *
 * - Everyone who is logged in can read; Admin and Core Team add / edit / delete.
 * - Files (covers, lyrics) are stored in the "PAW Song Bank" folder of the script owner's Drive and
 *   shared "anyone with the link can view", so the app can show them.
 */

const SONG_SHEET_NAME = 'SONG BANK';
const SONG_HEADERS = ['ID', 'Judul', 'Artis', 'Album', 'YouTube', 'Lirik File ID', 'Lirik Nama', 'BPM', 'Base Key', 'Struktur',
  'Dibuat oleh', 'Dibuat pada', 'Diperbarui oleh', 'Diperbarui pada'];
const ALBUM_SHEET_NAME = 'SONG ALBUM';
const ALBUM_HEADERS = ['Artis', 'Album', 'Cover File ID', 'Diperbarui oleh', 'Diperbarui pada'];
const DA_SHEET_NAME = 'DETAIL ARANSEMEN';
const DA_HEADERS = ['Song ID', 'Judul', 'Urutan', 'Bagian', 'Chord', 'Diperbarui oleh', 'Diperbarui pada'];
const LYRICS_SHEET_NAME = 'BANK LIRIK';
const LYRICS_HEADERS = ['Song ID', 'Judul', 'Lirik', 'Diperbarui oleh', 'Diperbarui pada'];
const SONG_FOLDER_NAME = 'PAW Song Bank';
const MAX_COVER_BYTES = 3 * 1024 * 1024;
const MAX_LYRICS_BYTES = 5 * 1024 * 1024;
const LYRICS_TYPES = /^(application\/pdf|text\/plain|application\/msword|application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.document|image\/(png|jpeg|webp))$/;

const albumKey_ = (artist, album) => norm_(artist) + '|' + norm_(album);
const cleanText_ = (v, n) => String(v == null ? '' : v).replace(/\r/g, '').trim().replace(/^[=+\-@]+/, '').slice(0, n);

function readTable_(ss, name, headers) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getDisplayValues()
    .map(r => headers.reduce((o, h, i) => { o[h] = String(r[i] == null ? '' : r[i]).trim(); return o; }, {}));
}

/** Rewrites all data rows of a tab in one go (as plain text). */
function writeTable_(ss, name, headers, rows) {
  const sh = ensureSheet_(ss, name, headers);
  const last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, headers.length).clearContent();
  if (!rows.length) return;
  const range = sh.getRange(2, 1, rows.length, headers.length);
  range.setNumberFormat('@');
  range.setValues(rows.map(o => headers.map(h => {
    const v = o[h] == null ? '' : String(o[h]);
    return /^[=+\-@]/.test(v) ? "'" + v : v; // keep e.g. "- 1 2" or "=..." as plain text
  })));
}

function readSongs_(ss) { return readTable_(ss, SONG_SHEET_NAME, SONG_HEADERS).filter(r => r.ID && r.Judul); }
function readAlbums_(ss) { return readTable_(ss, ALBUM_SHEET_NAME, ALBUM_HEADERS).filter(r => r.Artis || r.Album); }

function songsPayload_(ss, session) {
  const songs = readSongs_(ss).map(r => ({
    id: r.ID, title: r.Judul, artist: r.Artis, album: r.Album, youtube: r.YouTube,
    lyricsId: r['Lirik File ID'], lyricsName: r['Lirik Nama'], bpm: r.BPM, key: r['Base Key'], structure: r.Struktur,
    createdBy: r['Dibuat oleh'], createdAt: r['Dibuat pada'], updatedBy: r['Diperbarui oleh'], updatedAt: r['Diperbarui pada'],
  }));
  const albums = readAlbums_(ss).map(r => ({ artist: r.Artis, album: r.Album, coverId: r['Cover File ID'] }));
  const arrangements = {};
  readTable_(ss, DA_SHEET_NAME, DA_HEADERS).filter(r => r['Song ID']).forEach(r => {
    const a = arrangements[r['Song ID']] = arrangements[r['Song ID']] || { sections: [], by: '', at: '' };
    a.sections.push({ order: Number(r.Urutan) || 0, section: r.Bagian, chords: r.Chord });
    a.by = r['Diperbarui oleh']; a.at = r['Diperbarui pada'];
  });
  Object.keys(arrangements).forEach(k => arrangements[k].sections.sort((x, y) => x.order - y.order));
  const lyrics = {};
  readTable_(ss, LYRICS_SHEET_NAME, LYRICS_HEADERS).filter(r => r['Song ID'] && r.Lirik).forEach(r => {
    lyrics[r['Song ID']] = { text: r.Lirik, by: r['Diperbarui oleh'], at: r['Diperbarui pada'] };
  });
  return { songs, albums, arrangements, lyrics, canEdit: canEditVolunteers_(session) };
}

/** Called by the page. */
function getSongs(token) {
  const ss = getSpreadsheet_();
  return songsPayload_(ss, requireSession_(token, ss));
}

// ───────── Drive ─────────

function songFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SONG_FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { /* deleted: make a new one */ } }
  const folder = DriveApp.createFolder(SONG_FOLDER_NAME);
  props.setProperty('SONG_FOLDER_ID', folder.getId());
  return folder;
}

/** f = { name, mimeType, data (base64) } → Drive file id (shared "anyone with the link can view"). */
function uploadFile_(f, maxBytes, typeRe, fallbackName) {
  const mime = String(f.mimeType || '').toLowerCase();
  if (!typeRe.test(mime)) throw new Error('Jenis file tidak didukung.');
  const bytes = Utilities.base64Decode(String(f.data || ''));
  if (!bytes.length) throw new Error('File kosong.');
  if (bytes.length > maxBytes) throw new Error('File terlalu besar (maks. ' + Math.round(maxBytes / 1048576) + ' MB).');
  const name = cleanText_(f.name, 120) || fallbackName;
  const file = songFolder_().createFile(Utilities.newBlob(bytes, mime, name));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* domain policy: owner can still see it */ }
  return file.getId();
}

function trashFile_(id) {
  if (!id) return;
  try { DriveApp.getFileById(id).setTrashed(true); } catch (e) { /* already gone */ }
}

/** Sets / replaces the cover of an album (keeps one row per album in SONG ALBUM). */
function upsertAlbum_(ss, session, artist, album, cover) {
  const albums = readAlbums_(ss);
  const key = albumKey_(artist, album);
  let row = albums.find(a => albumKey_(a.Artis, a.Album) === key);
  if (!row) { row = { Artis: artist, Album: album, 'Cover File ID': '' }; albums.push(row); }
  if (cover) {
    const old = row['Cover File ID'];
    row['Cover File ID'] = uploadFile_(cover, MAX_COVER_BYTES, /^image\/(png|jpeg|webp)$/, artist + ' - ' + album + '.jpg');
    if (old && old !== row['Cover File ID']) trashFile_(old);
  }
  row['Diperbarui oleh'] = who_(session);
  row['Diperbarui pada'] = now_();
  writeTable_(ss, ALBUM_SHEET_NAME, ALBUM_HEADERS, albums);
}

// ───────── Add / edit / delete ─────────

/**
 * req = { id? (edit), title, artist, album, youtube, bpm, key, structure,
 *         cover?: { name, mimeType, data }, lyrics?: { name, mimeType, data }, removeLyrics? }
 */
function saveSong(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireEditor_(session);
  req = req || {};
  const title = cleanText_(req.title, 120), artist = cleanText_(req.artist, 120), album = cleanText_(req.album, 120);
  if (!title) throw new Error('Isi judul lagu.');
  if (!artist) throw new Error('Isi nama artis.');
  if (!album) throw new Error('Isi nama album.');
  const youtube = cleanText_(req.youtube, 300);
  if (youtube && !/^https?:\/\/(www\.|m\.|music\.)?(youtube\.com|youtu\.be)\//i.test(youtube)) {
    throw new Error('Link referensi harus link YouTube (youtube.com atau youtu.be).');
  }
  const bpmText = cleanText_(req.bpm, 10);
  if (bpmText && !(/^\d{2,3}$/.test(bpmText) && Number(bpmText) >= 20 && Number(bpmText) <= 300)) {
    throw new Error('BPM harus angka 20–300.');
  }
  const key = cleanText_(req.key, 12);
  const structure = cleanText_(req.structure, 5000);

  return withScriptLock_(() => {
    const songs = readSongs_(ss);
    let song;
    if (req.id) {
      song = songs.find(s => s.ID === String(req.id));
      if (!song) throw new Error('Lagu tidak ditemukan. Refresh dulu.');
    } else {
      song = { ID: Utilities.getUuid().replace(/-/g, '').slice(0, 12), 'Dibuat oleh': who_(session), 'Dibuat pada': now_() };
      songs.push(song);
    }
    const dup = songs.find(s => s !== song && norm_(s.Judul) === norm_(title) && albumKey_(s.Artis, s.Album) === albumKey_(artist, album));
    if (dup) throw new Error('"' + title + '" sudah ada di album ' + album + '.');

    // Album: reuse its cover, or upload a new one.
    const hasAlbum = readAlbums_(ss).some(a => albumKey_(a.Artis, a.Album) === albumKey_(artist, album));
    if (req.cover || !hasAlbum) upsertAlbum_(ss, session, artist, album, req.cover || null);

    // Lyrics file
    if (req.lyrics) {
      const old = song['Lirik File ID'];
      song['Lirik File ID'] = uploadFile_(req.lyrics, MAX_LYRICS_BYTES, LYRICS_TYPES, title + ' - lirik');
      song['Lirik Nama'] = cleanText_(req.lyrics.name, 120) || 'Lirik';
      if (old) trashFile_(old);
    } else if (req.removeLyrics && song['Lirik File ID']) {
      trashFile_(song['Lirik File ID']);
      song['Lirik File ID'] = ''; song['Lirik Nama'] = '';
    }

    Object.assign(song, {
      Judul: title, Artis: artist, Album: album, YouTube: youtube, BPM: bpmText, 'Base Key': key, Struktur: structure,
      'Diperbarui oleh': who_(session), 'Diperbarui pada': now_(),
    });
    writeTable_(ss, SONG_SHEET_NAME, SONG_HEADERS, songs);
    logChange_(ss, session, req.id ? 'Edit lagu' : 'Tambah lagu', title, artist + ' · ' + album);
    const out = songsPayload_(ss, session);
    out.id = song.ID;
    return out;
  });
}

/** Changes the cover of an album from the album page. req = { artist, album, cover } */
function setAlbumCover(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireEditor_(session);
  if (!req || !req.cover) throw new Error('Pilih gambar cover.');
  return withScriptLock_(() => {
    upsertAlbum_(ss, session, cleanText_(req.artist, 120), cleanText_(req.album, 120), req.cover);
    logChange_(ss, session, 'Cover album', req.album, req.artist);
    return songsPayload_(ss, session);
  });
}

function deleteSong(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireEditor_(session);
  return withScriptLock_(() => {
    const songs = readSongs_(ss);
    const song = songs.find(s => s.ID === String(req && req.id));
    if (!song) throw new Error('Lagu tidak ditemukan. Refresh dulu.');
    trashFile_(song['Lirik File ID']);
    writeTable_(ss, SONG_SHEET_NAME, SONG_HEADERS, songs.filter(s => s !== song));
    const da = readTable_(ss, DA_SHEET_NAME, DA_HEADERS);
    if (da.some(r => r['Song ID'] === song.ID)) writeTable_(ss, DA_SHEET_NAME, DA_HEADERS, da.filter(r => r['Song ID'] !== song.ID));
    const ly = readTable_(ss, LYRICS_SHEET_NAME, LYRICS_HEADERS);
    if (ly.some(r => r['Song ID'] === song.ID)) writeTable_(ss, LYRICS_SHEET_NAME, LYRICS_HEADERS, ly.filter(r => r['Song ID'] !== song.ID));
    logChange_(ss, session, 'Hapus lagu', song.Judul, song.Artis + ' · ' + song.Album);
    return songsPayload_(ss, session);
  });
}

// ───────── Detail Aransemen & Bank Lirik ─────────

const multiline_ = (v, n) => String(v == null ? '' : v).replace(/\r/g, '').replace(/[ \t]+$/gm, '').replace(/^\n+|\n+$/g, '').slice(0, n);

function songById_(ss, id) {
  const song = readSongs_(ss).find(s => s.ID === String(id || ''));
  if (!song) throw new Error('Lagu tidak ditemukan. Refresh dulu.');
  return song;
}

/**
 * Saves the Detail Aransemen of a song (replaces all its sections).
 * req = { songId, sections: [{ section, chords }] }; an empty list removes it.
 */
function saveArrangement(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireEditor_(session);
  const list = Array.isArray(req && req.sections) ? req.sections : [];
  if (list.length > 40) throw new Error('Maksimal 40 bagian.');
  const sections = list.map(x => ({ section: cleanText_(x.section, 40).toUpperCase(), chords: multiline_(x.chords, 3000) }))
    .filter(x => x.section || x.chords);
  if (sections.some(x => !x.section)) throw new Error('Setiap bagian perlu nama (mis. VERSE, CHORUS).');
  return withScriptLock_(() => {
    const song = songById_(ss, req.songId);
    const by = who_(session), at = now_();
    const rows = readTable_(ss, DA_SHEET_NAME, DA_HEADERS).filter(r => r['Song ID'] !== song.ID)
      .concat(sections.map((x, i) => ({ 'Song ID': song.ID, Judul: song.Judul, Urutan: i + 1, Bagian: x.section, Chord: x.chords,
        'Diperbarui oleh': by, 'Diperbarui pada': at })));
    writeTable_(ss, DA_SHEET_NAME, DA_HEADERS, rows);
    logChange_(ss, session, 'Detail aransemen', song.Judul, sections.length ? sections.length + ' bagian' : 'Dihapus');
    return songsPayload_(ss, session);
  });
}

/** Saves the lyrics of a song as plain text. req = { songId, text }; empty text removes them. */
function saveLyrics(token, req) {
  const ss = getSpreadsheet_();
  const session = requireSession_(token, ss);
  requireEditor_(session);
  const text = multiline_(req && req.text, 40000);
  return withScriptLock_(() => {
    const song = songById_(ss, req.songId);
    const rows = readTable_(ss, LYRICS_SHEET_NAME, LYRICS_HEADERS).filter(r => r['Song ID'] !== song.ID);
    if (text) rows.push({ 'Song ID': song.ID, Judul: song.Judul, Lirik: text, 'Diperbarui oleh': who_(session), 'Diperbarui pada': now_() });
    writeTable_(ss, LYRICS_SHEET_NAME, LYRICS_HEADERS, rows);
    logChange_(ss, session, 'Lirik', song.Judul, text ? text.split('\n').length + ' baris' : 'Dihapus');
    return songsPayload_(ss, session);
  });
}
