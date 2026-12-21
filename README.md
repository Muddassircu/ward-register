<p align="center">
  <img src="icon.png" width="110" alt="Ward Register Logo" />
</p>

<h1 align="center">🏥 Ward Register</h1>

<p align="center">
  Offline-first <strong>Material 3 Pastel UI</strong> ward register for <strong>Android (ARM64)</strong> and <strong>Windows</strong> with spreadsheet-style inline editing, custom columns, bed dropdowns, clinical photo attachments, and native Excel (<code>.xlsx</code>) &amp; CSV backup.
</p>

---

## ✨ Key Features
- **Spreadsheet-Style Inline Grid:** Tap any cell (`SL`, `Bed`, `Patient Name`, `Status`, `Keyword`, `Procedure`, `Proc Date`, `Diagnosis`, `Unique Drug Rx`, `Mobile`) to edit with instant local SQLite saving.
- **Native Excel (`.xlsx`) & CSV Import/Export:** One-tap `Excel Out` / `Excel In` (with styled headers & auto-fitted columns) and `CSV Out` / `CSV In` so ward data moves effortlessly between mobile, desktop Excel, and team backups.
- **Dynamic Custom Columns (`+ Cell/Col`) & Rows (`+ Row`):** Add custom tracking columns (such as *POD*, *Drain*, or *Hb%*) and patient rows on the fly—preserved automatically during `.xlsx` and `.csv` import/export.
- **Quick Ward Dropdowns:** One-tap dropdown menus for ward beds (`B1–B4`, `OV`, `V`, `P1–P6`) and clinical status (`Pre-op`, `Post-op`, `Conservative`, `Workup`, `Discharge`).
- **Built-In Media Gallery & Photo Attachments:** Attach multiple wound, imaging, or prescription photos per patient row (auto-compressed `<= 200 KB`) and manage them in a centralized **Media Gallery** with full-screen preview, multi-select, and batch deletion.
- **Automated Discharge Auto-Delete:** Automatically purges discharged patient records and their linked photos after a configurable retention period (`7–180 days` post-discharge, or disabled) at startup and manual refresh.
---

## 🏗️ Architecture
```mermaid
flowchart TD
    Clinician([Clinician]) -->|edits fields & selects values| Grid[Patient Grid & Dropdowns]
    Clinician -->|adds columns & rows| Grid
    Clinician -->|attaches & batch-manages photos| Gallery[Built-In Media Gallery]
    Clinician -->|exports & imports .xlsx / .csv| DataIO[Excel & CSV Backup]
    Clinician -->|toggles theme & retention| Engine[Auto-Delete & Material 3 Pastel UI]
    Grid --> DB[(Local SQLite DB)]
    DataIO --> DB
    Gallery --> Storage[(Local Photo Storage)]
    Engine -->|purges expired discharges| DB
    Engine -->|cleans linked photos| Storage
```

---

## 📥 Download & Install
Grab the latest signed installers from **[Releases](../../releases)**:
- **Android (`ARM64`):** `ward-register.apk`
- **Windows (`x64`):** `WardRegister.exe`

---

## 👨‍⚕️ Author
**Dr. Muddassir Hossain**  
Surgery & Allied Ward • **Muddassir Ltd**  
Dhaka, Bangladesh  
📧 `muddassircu@gmail.com`

## Legal, Privacy & License
* **[Terms and Conditions](TERMS.md)** — Clinical disclaimer, user responsibilities, and offline storage terms.
* **[Privacy Policy](PRIVACY.md)** — Offline-first, zero-tracking local storage policy.
* **[GNU AGPLv3 License](LICENSE)** — Open-source software license (Copyright © 2026 Muddassir).
