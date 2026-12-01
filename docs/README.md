# PAW Database: launcher (Android & iPhone)

A small installable app (PWA) that opens the PAW Database web app full screen on a phone, with its own icon.

## 1. Update Apps Script (once)

The app must be allowed to show inside the launcher.

1. In Apps Script replace `Code.gs` and `Index.html` with the versions in this repo.
2. **Deploy → Manage deployments → ✏️ → Version: New version → Deploy.** The `/exec` link stays the same.
3. Copy the **Web app URL** (ends in `/exec`).

> `ALLOWALL` lets other sites embed the app too. It still needs a login, and every data call needs the
> session token, so the only exposure is clickjacking (a fake page framing the app).

## 2. Paste the URL

Open `docs/config.js` (on GitHub: open the file → ✏️ edit) and put the URL between the quotes:

```js
window.PAW_LAUNCHER = {
  APP_URL: 'https://script.google.com/macros/s/AKfycb.../exec',
  NAME: 'PAW Database',
};
```

## 3. Publish on GitHub Pages

Repository **Settings → Pages → Build and deployment**: Source *Deploy from a branch*,
Branch = the branch with this folder, Folder `/docs`, **Save**.
After a minute the launcher is at `https://rommychristensen.github.io/apps_script_scheduling_paw/`.

## 4. Install on the phone

- **Android (Chrome):** open the link, menu ⋮ → **Install app** (or *Add to Home screen*).
- **iPhone (Safari):** open the link, Share ⬆ → **Add to Home Screen** → Add.

Open it from the home screen icon.

## Good to know

- Google may show a thin banner at the top of Apps Script web apps; the launcher can't remove it.
- On iPhone, Safari can clear the login of framed pages, so you may have to sign in more often.
  If sign-in doesn't stick, use **Buka di browser** on the launcher's problem screen.
- After changing `config.js`, close and reopen the app (the launcher fetches the newest `config.js` whenever it is online).
- To ship a launcher update, change `CACHE` in `sw.js` (e.g. `paw-launcher-v2`).
- Icons are rendered by `node dev/build-icons.js` (needs `npm i playwright @fontsource/plus-jakarta-sans`).
  On some phones the icon only changes after removing the app from the home screen and adding it again.
