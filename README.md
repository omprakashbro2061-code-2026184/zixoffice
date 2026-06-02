# PrivaVault — Private Office Suite + Canvas Notes

**100% offline · Zero telemetry · No account · AES-grade privacy**

Everything stays on your device. No cloud. No ads. No tracking.

---

## What's inside

| Feature | Details |
|---|---|
| 📊 Spreadsheet viewer | Opens real .xlsx/.xls — full grid, formula bar, multi-sheet tabs |
| 📄 Word viewer | Opens .docx/.doc — renders text content cleanly |
| 📋 PDF | Shows PDF info, opens with device viewer |
| 📑 Slides viewer | Opens .pptx/.ppt — slide-by-slide navigator |
| 🖼 Image viewer | JPG, PNG, GIF, WebP, SVG |
| 💻 Code viewer | JS, TS, PY, JSON, HTML, CSS, KT, Java, XML, MD with syntax highlighting |
| 🎨 Canvas | Full drawing canvas — pen, marker, highlighter, eraser, shapes, sticky notes, text, stickers |
| 🎨 Themes | AMOLED black, dark, midnight |

---

## Build the APK — 3 steps

### Prerequisites (install once)
1. **Node.js 18+** → https://nodejs.org
2. **Android Studio** → https://developer.android.com/studio
3. **Java JDK 17** → bundled with Android Studio

### Step 1 — Install and build the web app
```bash
# Extract this zip, open a terminal in the PrivaVault folder
npm install
npm run build
```

### Step 2 — Add Android platform and sync
```bash
npx cap add android
npx cap sync android
```

### Step 3 — Build the APK in Android Studio
```bash
npx cap open android
```
Then in Android Studio:
- Wait for Gradle sync (first time ~3 minutes)
- **Build → Build Bundle(s) / APK(s) → Build APK(s)**
- APK location: `android/app/build/outputs/apk/debug/app-debug.apk`
- Copy to your phone and install (enable "Install from unknown sources" in Settings)

### Or build from command line (if Android SDK set up)
```bash
cd android
./gradlew assembleDebug
# APK: android/app/build/outputs/apk/debug/app-debug.apk
```

---

## Project structure
```
PrivaVault/
├── src/
│   ├── main.jsx        ← React entry point
│   └── App.jsx         ← Entire app (2000 lines, self-contained)
├── index.html          ← HTML shell
├── package.json        ← Dependencies
├── vite.config.js      ← Vite build config
├── capacitor.config.json ← App ID, name, settings
└── README.md           ← This file
```

## App ID
`com.privavault.app` — change in `capacitor.config.json` if you want to publish.

---

## Privacy guarantee
- All files processed in-browser memory only
- No network requests ever made (network blocked in `capacitor.config.json`)
- Canvas data stored in device localStorage only
- File contents are never written to disk by the app
