# Site Tally (Android)

Equipment tally app: a master item list, one tab per site, +/- counters, per-unit asset tag / serial / computer name / room logging, site-only extra items, targets, address lookup (OpenStreetMap), Google sign-in with Firestore sync, and Excel export through the Android share sheet.

## One-time setup
1. Firebase project with **Authentication > Google** turned on and a **Firestore** database.
2. Android app in Firebase: package `com.electricdog.sitetally`, SHA-1 `C4:93:16:A0:B8:3C:95:91:5C:09:CA:BF:BB:FA:59:89:04:23:7E:74`.
3. Put `google-services.json` at `android/app/google-services.json`.
4. Paste `firestore.rules` into Firestore > Rules and publish.

Every push to `main` builds a signed APK. Download it from the **Releases** page.

Keep this repo private: `keys/release.jks` is the signing key.
