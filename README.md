# PAW Database · AOG JKT

A Google Apps Script web app for the **DATABASE AOG JKT** tab of "SCHEDULING PAW AOG JKT - APPS",
behind a login (same system as the AOG Youth Puri dashboard).

## Pages (sidebar)
- **Dashboard**: JML VOLUNTEER / AKTIF / NON AKTIF pills, Filter GL, 12 role boxes.
- **Data Volunteer**: search, *Filter ☰* column picker (every column of the sheet), 4 filter dropdowns,
  table or cards, WhatsApp buttons, a detail panel with every field.
- **Add / edit / remove volunteers** (Admin & Core Team): *+ Tambah volunteer* above the table, *Edit* / *Hapus*
  in a volunteer's detail panel. Only changed cells are written; the No column (=SEQUENCE) is never touched.
  Removed rows go to the **Arsip Volunteer** tab first; every change is written to **Log Perubahan**.
- **Jadwal**: month view (WEEK I–V × CP · GANCIT · PURI · PLUIT). Admin & Core Team create/edit a service
  (positions, volunteers) and tick ✓ when a volunteer confirmed; everyone else can view. Stored one row
  per slot in the **JADWAL** tab. The name picker suggests active people with the right role and church who
  aren't scheduled elsewhere that day, and shows how often they serve this month.
- **Streak**: 🔥 badges on the schedule (2+ Saturdays in a row, red from 3), streak in the name picker (rested
  people first), and Streak / Terakhir / 8 minggu / Berikutnya in each volunteer's panel (optional table columns too).
- **WhatsApp text** (WA button on each service): the team's broadcast format, with rehearsal, Kostum, PIC Kostum,
  QC Team and Sound from the service's *Info pelayanan* (JADWAL INFO tab). "Nama depan saja" for short names.
- **Export PDF** (Jadwal page): the month as an A4 landscape PDF, one week per page, 4 churches side by side,
  gold dot = confirmed, plus rehearsal / costume / QC / sound info. Built in the browser with jsPDF
  (loaded from jsDelivr, cdnjs as fallback) — no extra Google permissions.
- **Tools → Bank Lagu**: album cards (cover, album, artist, n lagu), sort by artist / album / newest, search; album page
  with its songs; song panel with key, BPM, YouTube reference, lyrics file and structure. Admin & Core Team add /
  edit / delete songs and change album covers; Users view. Stored in the **SONG BANK** and **SONG ALBUM** tabs;
  covers (resized to 800 px) and lyrics files go to a **PAW Song Bank** folder in the owner's Drive, shared by link.
- **Tools → Detail Aransemen (DA)**: numbered chords per song section (e.g. `VERSE` → `1... 2... 3... 4...`).
  Sections are pre-filled from the song's Struktur; one free-text box per section, reorder / add / remove sections.
  Stored one row per section in the **DETAIL ARANSEMEN** tab.
- **Tools → Bank Lirik**: plain-text lyrics per song, with a copy button. Stored in the **BANK LIRIK** tab.
  Both open from their own pages or from the *Detail Aransemen* / *Lirik* buttons in a song's panel.
  Everyone views; Admin & Core Team create / edit. Deleting a song also removes its DA and lyrics.
- **Kelola Pengguna** (Admin & Core Team): add / edit / reset password / deactivate accounts, default password.
- **Ganti password** and **Keluar**.

## Roles
| Role | Data | Kelola Pengguna |
|---|---|---|
| **ADMIN** | everything, incl. add / edit / remove volunteers | every account; the only one who can make Core Team / Admin; default password; delete accounts |
| **CORE** (Core Team) | everything, incl. add / edit / remove volunteers | User accounts only (add, edit, reset, deactivate) |
| **USER** | view only | — |

## Login (Authentication tab)
`USERNAME | PASSWORD | NAMA | ROLE | STATUS | WAJIB GANTI | TERAKHIR LOGIN | DIPERBARUI OLEH | CATATAN`

- Type a password in plain text; after the first successful login it is replaced by a salted SHA-256 hash.
- New accounts and resets use the **default password** (stored only as a hash in Script Properties);
  the user must create their own password on first login.
- Sessions last 6 hours from the last activity. 5 wrong passwords lock the username for 15 minutes.
- Changing a password, role or status signs that user out everywhere straight away.
- Keep the spreadsheet itself shared only with people who may see everything: the app reads it for them.

## Phone app (launcher)
`docs/` is an installable launcher (PWA) for Android and iPhone that opens the web app full screen with its own icon.
Setup: see [docs/README.md](docs/README.md) (paste the /exec URL in `docs/config.js`, publish `docs/` with GitHub Pages,
then *Install app* / *Add to Home Screen*).

## Files
| File | Purpose |
|---|---|
| `Code.gs` | `doGet`, reading DATABASE AOG JKT |
| `Auth.gs` | login, password hashing, sessions, lock-out |
| `Users.gs` | Kelola pengguna |
| `Songs.gs` | Bank Lagu, Detail Aransemen, Bank Lirik (SONG BANK, SONG ALBUM, DETAIL ARANSEMEN, BANK LIRIK tabs; Drive uploads) |
| `Schedule.gs` | Jadwal (JADWAL tab) |
| `Volunteers.gs` | add / edit / remove volunteers, archive, change log |
| `Index.html` | the whole page (login, sidebar, pages) |
| `appsscript.json` | optional manifest |
| `docs/` | phone launcher (PWA): `index.html`, `config.js`, `manifest.webmanifest`, `sw.js`, `icons/` |
| `dev/build-icons.js` | renders the launcher icons |

## Deploy
1. Apps Script project with `Code.gs`, `Auth.gs`, `Users.gs`, `Volunteers.gs`, `Schedule.gs`, `Songs.gs` (scripts) and `Index` (HTML).
2. **Deploy → New deployment → Web app**: *Execute as* **Me**, *Who has access* **Anyone**
   (the app asks for a login itself). After changes: **Manage deployments → ✏️ → New version → Deploy**.
3. In the **Authentication** tab, type a password for your ADMIN row, open the web app and log in.
4. In **Kelola Pengguna**, set the default password, then add accounts.
