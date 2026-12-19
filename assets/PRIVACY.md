# Privacy Policy for Ward Register

**Effective Date:** December 19, 2026  
**Developer Contact:** `muddassircu@gmail.com`

**Ward Register** ("we", "our", or "the App") is built on an **offline-first, local-only** architecture. We respect the strict confidentiality required for medical and clinical ward records.

## 1. Information Processed by the App
When you use Ward Register, all information you enter or import remains strictly on your device. This may include:
* **Patient & Ward Records:** Serial numbers, ward/bed assignments, patient names, ages, patient IDs, contact phone numbers, diagnoses, diagnostic keywords, presenting complaints, procedures, admission/procedure dates, study notes, and prescribed medications.
* **Clinical Media:** Photos attached to patient rows via your device camera or photo gallery, which are compressed and saved locally inside the App's private data directory (`ward_data/media`).
* **App Preferences:** Theme mode, active ward filter, custom column names, and auto-delete retention settings.

## 2. Zero External Data Collection or Tracking
* **No Cloud Servers:** Ward Register does **not** transmit, upload, sync, or store your patient records, photos, or spreadsheets on any external server controlled by the developer.
* **No Analytics or Ads:** The App contains **no** third-party advertising SDKs, behavioral trackers, or telemetry libraries.

## 3. Device Permissions Used
* **Camera & Photos / Media (`CAMERA`, `READ_MEDIA_IMAGES`):** Used solely when you tap the camera/photo icon to attach clinical images to a patient row or view them in the built-in Media Gallery.
* **Storage / File Access:** Used only when you explicitly import an `.xlsx`/`.csv` spreadsheet or export a template/register file to your device's `Downloads` folder.
* **Phone Dialer (`tel:`):** Used only when you tap the call icon next to a patient's mobile number to open your device's native phone app.

## 4. Data Retention and Deletion
* **Full User Control:** You can edit or delete individual rows, batch-delete images using the swipe-select **Media Gallery**, or configure **Auto-Delete** in Settings to automatically purge discharged patient records after 7, 14, 30, or 90 days.
* **Uninstalling the App:** Uninstalling Ward Register removes the local SQLite database and internal media folder from your device (files you manually exported to `Downloads` remain until you delete them).

## 5. Security Recommendations for Users
Because Ward Register operates offline without cloud accounts, you are the data controller of the records stored on your phone. We strongly recommend keeping device-level encryption and screen-lock authentication enabled and deleting exported Excel/CSV files from shared folders after transferring them.

## 6. Changes to This Policy & Contact
We may update this Privacy Policy in future releases of the App. For privacy questions or support, contact:  
**Email:** `muddassircu@gmail.com`