# Site Tally (Android)

Equipment tally app: a master item list, one tab per site, +/- counters, per-unit asset tag / serial / computer name / room logging, site-only extra items, targets, address lookup (OpenStreetMap), Google sign-in with Firestore sync, and Excel export through the Android share sheet.

## One-time setup
1. Firebase project with **Authentication > Google** turned on and a **Firestore** database.
2. Android app in Firebase: package `com.electricdog.sitetally`, SHA-1 `5E:97:2E:2E:EB:FF:05:1E:FB:26:FE:D9:4B:80:22:DE:02:7D:24:8D`.
3. Put `google-services.json` at `android/app/google-services.json`.
4. Paste `firestore.rules` into Firestore > Rules and publish.

Every push to `main` builds a signed APK. Download it from the **Releases** page.

The signing key is not in this repo. The build reads it from two GitHub Actions secrets: `SIGNING_KEY_B64` (the keystore, base64) and `SIGNING_KEY_PASSWORD`.

The app checks this repo's latest release for updates and installs them itself.
