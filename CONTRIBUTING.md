# Contributing to Ward Register

Thank you for your interest in contributing to **Ward Register** (`Muddassircu/ward-register`). Because this is an offline-first clinical ward register built with Python and Flet, reliability, patient confidentiality, and clean code are top priorities.

For general open-source etiquette and workflows, see GitHub's [Open Source Guides](https://opensource.guide).

---

## Before You Start

* **Search Existing Issues:** Check [open and closed issues](https://github.com) before opening a new bug report or feature request to avoid duplicates.
* **Discuss Major Changes First:** For new features, database schema updates, or UI overhauls, open an issue first and wait for maintainer confirmation before writing code.
* **Protect Patient Privacy:** Never upload real patient data, screenshots containing identifiable clinical records, or sample Excel/CSV files with real patient details in issues or pull requests. Use synthetic test data only.
* **Understand Your Code:** Do not submit unverified or poorly understood AI-generated code or spam PRs.

---

## Local Development Setup

1. **Fork and Clone the Repository:**

       git clone https://github.com<your-username>/ward-register.git
       cd ward-register

2. **Install Dependencies:**

       pip install -r requirements.txt

3. **Run the App Locally:**

       python main.py

4. **Keep Local Files Out of Git:**
   * Never commit `ward_register.db`, `ward_data/`, `ward_photos/`, backup files (`*.bak*`), or signing keystores (`*.jks`).

---

## Code Style & Commit Guidelines

* **Python & Flet Conventions:** Keep `main.py` readable, modular, and compatible with the pinned Flet version in `requirements.txt`.
* **Focused Commits:** Keep commits small and scoped to one logical change. Use clear, descriptive commit messages (72 characters or fewer on the first line), for example:
  * `ui/gallery: fix multi-select toolbar alignment on mobile`
  * `export/excel: preserve ward grouping order for ICU beds`
  * `docs/privacy: clarify auto-delete retention window`

---

## Pull Request Checklist & CLA

Before opening a pull request against `main`, verify that:

* [ ] Your branch is up to date with `main`.
* [ ] The app launches and runs without errors on Windows desktop and/or Android.
* [ ] Excel/CSV import, export, and local SQLite persistence still work as expected.
* [ ] Visual or UI changes include screenshots or screen recordings (with synthetic data only) in the PR description.
* [ ] Any changes to legal documents (`LICENSE`, `PRIVACY.md`, `TERMS.md`) are also synced to `assets/`.
* [ ] You have read [CLA.md](CLA.md) and are ready to comment `I have read the CLA Document and I hereby sign the CLA` when prompted by the automated CLA check on your PR.

---

## Licensing

By contributing to **Ward Register**, you agree that your contributions will be licensed under the **GNU Affero General Public License v3.0 or later (`AGPL-3.0-or-later`)**, as specified in `LICENSE` and `CLA.md`.
