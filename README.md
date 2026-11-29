# Office Studio (Web & Android)

Offline-first document suite to **open**, **edit**, and **save with a custom filename** across:
- **Excel Spreadsheets** (`.xlsx`, `.xls`, `.csv`)
- **Word Documents** (`.docx`, `.html`)
- **PowerPoint Presentations** (`.pptx`)

---

## Architecture Overview

| Layer | Files | Purpose |
| :--- | :--- | :--- |
| **Core Engines** | `core/ooxml-utils.js`, `core/spreadsheet-engine.js`, `core/docx-engine.js`, `core/pptx-engine.js` | Pure JS OOXML ZIP parsers, live Excel formula evaluator, `.docx` & `.pptx` round-trip serializers, filename sanitizer |
| **Web Application** | `web/index.html`, `web/css/styles.css`, `web/js/*.js`, `web/vendor/*` | Adaptive Desktop + Mobile editor UI with offline `JSZip` + `SheetJS`, IndexedDB recent drafts, `showSaveFilePicker` / Blob download |
| **Android App** | `android/` (`com.officestudio.editor.MainActivity`) | Capacitor 6 Android wrapper with `AndroidBridge` (`MediaStore.Downloads` save, Android SAF `ACTION_CREATE_DOCUMENT` folder picker, `FileProvider` Share Sheet, and `ACTION_VIEW` incoming file support) |

---

## Quick Start

### 1. Run Unit Tests
```bash
cd office-studio
npm test
```

### 2. Launch Web App
```bash
cd office-studio
npm run serve
# Open http://localhost:8088
```
Or double-click `Launch-Web.bat`.

### 3. Sync Assets & Build Android APK
```bash
cd office-studio
npm run sync:android
cd android
.\gradlew.bat assembleDebug
```
Or run `Build-OfficeStudio.bat` to run tests, sync assets, and produce `OfficeStudio.apk`.
