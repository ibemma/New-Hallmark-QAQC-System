# Hallmark QAQC PWA

## Publish on GitHub Pages
1. Unzip this folder. Upload EVERYTHING inside it (index.html, onedrive-sync.js, sw.js, manifest.webmanifest, icons/, splash/, vendor/, .nojekyll) to the repository root. GitHub's web uploader does not unpack zips, and sw.js must not be empty (it must be about 3 KB).
2. Repository Settings > Pages > Source: "Deploy from a branch", Branch: `main`, folder `/ (root)` > Save.
3. The app is then live at `https://<your-username>.github.io/<repo>/`.

## Make it work offline (do this once per phone, while online)
1. Open the live address in Safari (iPhone) or Chrome (Android) and wait for "Ready to work offline".
2. If an old Home Screen icon exists, delete it, then Share > Add to Home Screen again.
3. From then on the app opens with no signal at all.

## Updating later
Replace `index.html` in the repository and change `CACHE_VERSION` in `sw.js` (e.g. `hallmark-qaqc-v11`). Phones update quietly the next time they are online.

## Notes
- Reports are stored on each device (offline first) and, once OneDrive is set up, synced to OneDrive as you work.

## OneDrive sync (one-time set-up)
1. Register the app in Microsoft Entra (Azure) as a **Single-page application** (no client secret). Add the redirect URI shown in
   Settings > OneDrive Sync > Set up (it is this app's address, e.g. `https://<user>.github.io/<repo>/`).
2. API permissions (Microsoft Graph, delegated): `Files.ReadWrite`, `offline_access`, `openid`, `profile`.
3. On each phone: Settings > OneDrive Sync > Set up OneDrive (admin password) > paste Client ID + Tenant ID > Connect to OneDrive > Run connection test.
4. Microsoft limits browser sign-ins to about 24 hours. The app renews it automatically from the home screen (never while an
   inspection is open), using the existing Microsoft session: no typing, no tapping (Settings > Automatic sign-in renewal).
   If Microsoft needs the person, the header shows "Reconnect OneDrive": one tap, and queued photos resume. Nothing is lost.
- Folders: `HGP QAQC / <Client> / <Platform> / <Line ID> /` with `inspection.json`, the PDF/Word report and `Photos/Pre-Repair | During-Repair | Post-Repair`.
- A double quote in a name becomes two single quotes (4" -> 4'').
- Nothing is ever deleted from OneDrive by the app.
