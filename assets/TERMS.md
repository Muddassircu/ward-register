# Terms and Conditions for Ward Register

**Effective Date:** December 20, 2026  
**Version:** 1.2.0  
**Developer:** Dr. Muddassir Hossain (`muddassircu@gmail.com`)  
**Location:** Dhaka, Bangladesh

By installing, accessing, or using the **Ward Register** mobile or desktop application ("the App"), you agree to be bound by these Terms and Conditions. If you do not agree with any part of these terms, do not install or use the App.

---

## 1. Purpose and Clinical Disclaimer
* **Organizational Utility Only:** Ward Register is an offline-first spreadsheet and recordkeeping tool intended exclusively for authorized healthcare professionals (physicians, surgeons, resident medical officers, and clinical staff) to organize ward lists, bed assignments, procedures, and bedside clinical notes.
* **Not a Medical Device or Diagnostic System:** The App does not provide medical advice, clinical decision support, automated triage, diagnosis, or treatment recommendations. You remain solely responsible for independently verifying all clinical entries, diagnoses, procedure dates, and unique drug prescriptions.

---

## 2. Compliance with Bangladesh Laws & Regulatory Standards
If you use the App within Bangladesh or process data of patients in Bangladesh, you agree to comply with all applicable national statutes and professional codes, including:
* **Bangladesh Medical & Dental Council (BM&DC) Act, 2010 & Code of Professional Conduct, Etiquette and Ethics:** You must uphold strict physician-patient confidentiality, maintain accurate clinical records, and obtain informed patient (or legal guardian) consent before capturing or storing clinical photographs or identifiable medical details (Sections 2.4 and 2.4.1).
* **Personal Data Protection Act, 2026 (Bangladesh):** As the healthcare practitioner or institution entering patient records locally on your device, you act as the **Data Controller / Fiduciary**. You are solely responsible for establishing a lawful basis (such as explicit consent or vital medical necessity), ensuring data minimization, honoring patient access/erasure requests, and safeguarding sensitive health data.
* **Cyber Security Ordinance, 2025 (Bangladesh):** You must protect the device against unauthorized access, tampering, or unlawful disclosure of sensitive personal and medical data, and ensure exported spreadsheets are transmitted only over secure, authorized channels.
* **Hospital & Institutional Policies:** Use of the App does not replace official hospital admission registers, medico-legal charts, or DGHS (Directorate General of Health Services) reporting obligations.

---

## 3. Compliance with International Healthcare & Data Protection Standards
For international users or cross-border clinical governance alignment, you agree to adhere to applicable regional laws and ethical frameworks:
* **General Data Protection Regulation (EU/UK GDPR – Regulation (EU) 2016/679):** Health data constitutes a Special Category of Personal Data under **Article 9**. You must process patient records strictly under lawful healthcare exemptions (Article 9(2)(h)), maintain appropriate technical and organizational safeguards (**Article 32**), and ensure device-level encryption and access controls.
* **Health Insurance Portability and Accountability Act (HIPAA – United States):** Where applicable, you are responsible for maintaining administrative, physical, and technical safeguards over Protected Health Information (PHI), including device encryption, strong authentication, automatic screen locking, and secure disposal of exported files.
* **World Medical Association (WMA) Ethical Standards:** Clinical recordkeeping and bedside photography must respect patient dignity, autonomy, and confidentiality in accordance with the **WMA Declaration of Geneva** and **WMA Declaration of Helsinki**.

---

## 4. User Responsibility for Device Security & Patient Confidentiality
* **Local-Only Architecture:** The App operates 100% offline and does not transmit data to the developer or any third-party cloud server. Because the App does not enforce a separate in-app login or database-level password, **OS-level device security is mandatory**.
* **Mandatory Safeguards:** You agree to enable full-disk device encryption, configure a strong screen lock (PIN, password, or biometric authentication), keep your operating system updated, and never leave the unlocked device unattended in clinical areas.
* **Informed Consent for Clinical Media:** Before using the per-row or per-cell photo attachment features (`ward_photos`), you must obtain documented or witnessed patient consent and avoid capturing unnecessary identifying features unless clinically required.

---

## 5. Data Storage, Backups, and Auto-Delete Retention
* **Local Storage Paths:** All database records (`ward_register.db`) and compressed clinical images (`ward_photos`, auto-compressed to <= 200 KB) are stored locally in your device's application storage directory.
* **Auto-Delete Engine:** The App includes a configurable **Auto-Delete** retention setting (default: 30 days after a patient's status is set to `Discharge`; set to `0` to disable). When triggered at startup or manual refresh, expired discharged records and their linked photos are **permanently deleted** and cannot be recovered.
* **User-Controlled Exports & Backups:** You are solely responsible for maintaining regular encrypted backups using **Export Excel (.xlsx)** or **Export CSV (.csv)**. Once exported to your Downloads folder or external storage, those files are governed by your device and institutional security controls. The developer is not liable for data loss caused by device failure, OS updates, uninstallation, or Auto-Delete execution.

---

## 6. Open-Source License (MIT)
The source code of Ward Register is licensed under the **GNU AGPLv3 License**. Subject to the GNU AGPLv3 License terms, you may use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the software, provided the original copyright and permission notices are included.

---

## 7. Limitation of Liability & Indemnification
To the maximum extent permitted by applicable law in Bangladesh and internationally, the App is provided **"AS IS"** and **"AS AVAILABLE"** without warranties of any kind, express or implied. In no event shall the developer (Dr. Muddassir Hossain) be liable for any direct, indirect, incidental, clinical, medico-legal, or consequential damages arising from the use or inability to use the App, clinical decisions made using recorded notes, or unauthorized access to locally stored or exported patient data.

---

## 8. Governing Law & Contact Information
* **Governing Law:** These Terms shall be governed by and construed in accordance with the laws of the **People's Republic of Bangladesh**, without prejudice to mandatory data protection laws applicable in your local jurisdiction.
* **Developer Contact:** For support, bug reports, security disclosures, or questions regarding these Terms, contact:  
  **Dr. Muddassir Hossain**  
  **Email:** `muddassircu@gmail.com`  
  **Address:** Dhaka, Bangladesh