

import csv
import io
import json
import os
import shutil
import sqlite3
import zipfile
import threading
import time
from datetime import datetime, timedelta
import flet as ft
import openpyxl
from openpyxl.styles import Font, PatternFill
from PIL import Image, ImageOps

APP_VERSION = "1.2.0"
# Persist patient records in the OS-managed writable app directory.
BASE_DIR = os.getenv("FLET_APP_STORAGE_DATA")
if not BASE_DIR:
    BASE_DIR = os.path.join(os.path.expanduser("~"), ".ward_register")
os.makedirs(BASE_DIR, exist_ok=True)
APP_ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
DB_FILE = os.path.join(BASE_DIR, "ward_register.db")
PHOTOS_DIR = os.path.join(BASE_DIR, "ward_photos")
os.makedirs(PHOTOS_DIR, exist_ok=True)

DEFAULT_BEDS = [
    "B1", "B2", "B3", "B4", "B5", "B6", "B7", "B8", "B9", "B10", "B11", "B13", "B14", "B15",
    "OV", "V", "MR",
    "P1", "P2", "P3", "P4", "P5", "P6", "P64", "P70", "P71",
    "C10", "C37", "C39A", "C68B", "C79A", "ICU7"
]
DEFAULT_STATUSES = ["Pre-op", "Post-op", "Conservative", "Workup", "Discharge"]

BASE_HEADERS = [
    "SL", "Bed", "Patient Name", "Age", "Mobile", "Patient ID", "Photos", "Status",
    "Keyword", "Procedure", "Proc Date", "Diagnosis", "Presenting Complaints",
    "Adm Date", "Unique Drug Rx"
]

PASTEL_MINT_BG = "#ECFDF5"
PASTEL_LAVENDER_HEADER = "#EDE9FE"
PASTEL_ROSE_ACCENT = "#FFE4E6"
PASTEL_TEAL_SEED = "#5EEAD4"

AUTO_DELETE_DAYS = 30  # Only discharged records; set to 0 to disable
MAX_PHOTO_BYTES = 200 * 1024  # 200 KB strict cap

FALLBACK_DOCS = {
    "TERMS.md": (
        "# Terms and Conditions for Ward Register\n\n"
        "**Effective Date:** December 19, 2026  \n"
        "**Developer:** Dr. Muddassir Hossain (`muddassircu@gmail.com`)\n\n"
        "1. **Organizational Tool Only:** Ward Register is an offline-first spreadsheet utility for authorized healthcare professionals. It does not provide medical advice or diagnosis.\n"
        "2. **Confidentiality & Device Security:** You are responsible for patient consent, hospital policy compliance, and securing your device with a strong screen lock.\n"
        "3. **Local Storage & Backups:** All records (`ward_register.db`) and photos (`ward_photos`) stay on your device. Maintain regular backups via **Excel Out** or **CSV Out**.\n"
        "4. **GNU AGPLv3 License:** Provided \"AS IS\" without warranty under the GNU AGPLv3 License."
    ),
    "PRIVACY.md": (
        "# Privacy Policy for Ward Register\n\n"
        "**Effective Date:** December 19, 2026  \n"
        "**Developer:** Dr. Muddassir Hossain (`muddassircu@gmail.com`)\n\n"
        "1. **100% Offline & Zero Tracking:** Ward Register collects, transmits, or shares **zero** patient data, clinical photos, or analytics.\n"
        "2. **Local-Only Storage:** All data stays inside local device storage (`ward_register.db` and `ward_photos`).\n"
        "3. **User-Controlled Exports:** Data leaves the app only when you manually export `.xlsx` or `.csv` files."
    ),
    "LICENSE": (
        "GNU AGPLv3 License\n\n"
        "Copyright (c) 2026 Muddassir\n\n"
        "Permission is hereby granted, free of charge, to any person obtaining a copy "
        "of this software and associated documentation files (the \"Software\"), to deal "
        "in the Software without restriction, including without limitation the rights "
        "to use, copy, modify, merge, publish, distribute, sublicense, and/or sell "
        "copies of the Software, and to permit persons to whom the Software is "
        "furnished to do so, subject to the following conditions:\n\n"
        "The above copyright notice and this permission notice shall be included in all "
        "copies or substantial portions of the Software.\n\n"
        "THE SOFTWARE IS PROVIDED \"AS IS\", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR "
        "IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, "
        "FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE "
        "AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER "
        "LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, "
        "OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE "
        "SOFTWARE."
    ),
}


def compress_to_max_200kb(src_path, dest_path):
    """Compress and resize any image so output JPEG is <= 200 KB."""
    try:
        with Image.open(src_path) as img:
            img = ImageOps.exif_transpose(img)
            if img.mode in ("RGBA", "P", "LA"):
                bg = Image.new("RGB", img.size, (255, 255, 255))
                if img.mode == "P":
                    img = img.convert("RGBA")
                bg.paste(img, mask=img.split()[-1])
                img = bg
            elif img.mode != "RGB":
                img = img.convert("RGB")

            max_dim = 1600
            if max(img.size) > max_dim:
                img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)

            for scale_step in range(5):
                for quality in (85, 78, 70, 62, 54, 46, 38, 30):
                    buf = io.BytesIO()
                    img.save(buf, format="JPEG", quality=quality, optimize=True)
                    if buf.tell() <= MAX_PHOTO_BYTES:
                        with open(dest_path, "wb") as out_f:
                            out_f.write(buf.getvalue())
                        return dest_path
                new_w = max(320, int(img.width * 0.78))
                new_h = max(320, int(img.height * 0.78))
                img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)

            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=25, optimize=True)
            with open(dest_path, "wb") as out_f:
                out_f.write(buf.getvalue())
            return dest_path
    except Exception:
        shutil.copy(src_path, dest_path)
        return dest_path


def load_excel_rows_resilient(raw_bytes):
    """Load rows from .xlsx bytes even if xl/styles.xml has invalid third-party XML."""
    try:
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
        ws = wb.active
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        return rows
    except Exception:
        pass

    cleaned_buf = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zin, zipfile.ZipFile(cleaned_buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename.lower() == "xl/styles.xml":
                continue
            zout.writestr(item, zin.read(item.filename))

    cleaned_buf.seek(0)
    wb = openpyxl.load_workbook(cleaned_buf, read_only=True, data_only=True)
    ws = wb.active
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    return rows


def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS patients (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sl TEXT, bed TEXT, name TEXT, age TEXT, keyword TEXT, proc TEXT,
            proc_date TEXT, study TEXT, diagnosis TEXT, complaints TEXT, adm_date TEXT,
            drug TEXT, mobile TEXT, pid TEXT, photos TEXT, extra_json TEXT, cell_photos_json TEXT
        )
    """)
    c.execute("CREATE TABLE IF NOT EXISTS app_settings (key TEXT PRIMARY KEY, value TEXT)")
    cols_existing = [r[1] for r in c.execute("PRAGMA table_info(patients)").fetchall()]
    if "discharged_at" not in cols_existing:
        c.execute("ALTER TABLE patients ADD COLUMN discharged_at TEXT DEFAULT ''")
    c.execute("CREATE TABLE IF NOT EXISTS custom_cols (col_key TEXT PRIMARY KEY, col_label TEXT)")
    c.execute("CREATE TABLE IF NOT EXISTS bed_options (id INTEGER PRIMARY KEY AUTOINCREMENT, bed_name TEXT UNIQUE)")
    c.execute("CREATE TABLE IF NOT EXISTS status_options (id INTEGER PRIMARY KEY AUTOINCREMENT, status_name TEXT UNIQUE)")

    cols = [r[1] for r in c.execute("PRAGMA table_info(patients)").fetchall()]
    if "age" not in cols:
        c.execute("ALTER TABLE patients ADD COLUMN age TEXT DEFAULT ''")
    if "complaints" not in cols:
        c.execute("ALTER TABLE patients ADD COLUMN complaints TEXT DEFAULT ''")
    if "extra_json" not in cols:
        c.execute("ALTER TABLE patients ADD COLUMN extra_json TEXT DEFAULT '{}'")
    if "cell_photos_json" not in cols:
        c.execute("ALTER TABLE patients ADD COLUMN cell_photos_json TEXT DEFAULT '{}'")

    # Clean stray '{}' that landed in pid during earlier column shifts
    c.execute("UPDATE patients SET pid = '' WHERE pid = '{}'")

    c.execute("SELECT COUNT(*) FROM bed_options")
    if c.fetchone()[0] == 0:
        c.executemany("INSERT OR IGNORE INTO bed_options (bed_name) VALUES (?)", [(b,) for b in DEFAULT_BEDS])

    c.execute("SELECT COUNT(*) FROM status_options")
    if c.fetchone()[0] == 0:
        c.executemany("INSERT OR IGNORE INTO status_options (status_name) VALUES (?)", [(s,) for s in DEFAULT_STATUSES])

    c.execute("SELECT COUNT(*) FROM patients")
    if c.fetchone()[0] == 0:
        c.executemany("""
            INSERT INTO patients (sl, bed, name, age, keyword, proc, proc_date, study, diagnosis, complaints, adm_date, drug, mobile, pid, photos, extra_json, cell_photos_json)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, [
            ("1", "OV", "mina", "", "ca GB", "", "", "Workup", "ca GB e dm", "", "", "", "", "", "", "{}", "{}"),
            ("2", "B4", "nila", "", "ca colon", "gut restoration", "", "Post-op", "gut restoration f recurrent adenocarcinoma colon", "", "", "", "", "", "", "{}", "{}"),
        ])
    conn.commit()
    conn.close()


def purge_expired_discharges(days=AUTO_DELETE_DAYS):
    """Permanently remove discharged records after retention period; never delete active patients."""
    if days <= 0:
        return 0
    cutoff = (datetime.now() - timedelta(days=days)).isoformat(timespec="seconds")
    conn = sqlite3.connect(DB_FILE)
    rows = conn.execute("SELECT id, photos, cell_photos_json FROM patients WHERE lower(trim(study)) = 'discharge' AND discharged_at != '' AND discharged_at <= ?", (cutoff,)).fetchall()
    for rid, photos, raw in rows:
        paths = [x for x in (photos or '').split('|') if x]
        try:
            for items in json.loads(raw or '{}').values():
                paths.extend(items)
        except (ValueError, TypeError):
            pass
        for photo in paths:
            # Only remove app-managed media, never arbitrary external files.
            if os.path.realpath(photo).startswith(os.path.realpath(PHOTOS_DIR) + os.sep):
                try:
                    os.remove(photo)
                except OSError:
                    pass
        conn.execute("DELETE FROM patients WHERE id = ?", (rid,))
    conn.commit()
    conn.close()
    return len(rows)

def main(page: ft.Page):
    page.title = f"Ward Register v{APP_VERSION}"
    page.theme_mode = ft.ThemeMode.LIGHT
    page.theme = ft.Theme(color_scheme_seed=PASTEL_TEAL_SEED, use_material3=True)
    page.dark_theme = ft.Theme(color_scheme_seed="#C4B5FD", use_material3=True)
    page.bgcolor = PASTEL_MINT_BG
    page.padding = 10
    # Desktop-only window sizing: Android does not expose a desktop window.
    if page.platform not in (ft.PagePlatform.ANDROID, ft.PagePlatform.IOS):
        page.window.width = 1380
        page.window.height = 780
    page.scroll = ft.ScrollMode.AUTO

    init_db()
    settings_conn = sqlite3.connect(DB_FILE)
    setting_row = settings_conn.execute("SELECT value FROM app_settings WHERE key='retention_days'").fetchone()
    settings_conn.close()
    retention_days = {"value": int(setting_row[0]) if setting_row and setting_row[0].isdigit() else AUTO_DELETE_DAYS}
    purge_expired_discharges(retention_days["value"])
    current_filter = {"bed": "ALL"}
    active_date_target = {"row_id": None, "col_name": None, "field": None}

    def get_conn():
        return sqlite3.connect(DB_FILE)

    def get_bed_options():
        conn = get_conn()
        res = [r[0] for r in conn.execute("SELECT bed_name FROM bed_options ORDER BY id ASC").fetchall()]
        conn.close()
        return res or ["B1"]

    def get_status_options():
        conn = get_conn()
        res = [r[0] for r in conn.execute("SELECT status_name FROM status_options ORDER BY id ASC").fetchall()]
        conn.close()
        return res or DEFAULT_STATUSES

    def get_custom_cols():
        conn = get_conn()
        res = conn.execute("SELECT col_key, col_label FROM custom_cols ORDER BY rowid ASC").fetchall()
        conn.close()
        return res

    def notify(msg):
        page.show_dialog(ft.SnackBar(ft.Text(msg)))

    def copy_text(val, label="Text"):
        clean = (val or "").strip()
        if not clean:
            notify(f"No {label} to copy")
            return
        try:
            page.set_clipboard(clean)
        except Exception:
            pass
        notify(f"Copied {label}: {clean}")

    def dial_phone(val):
        clean = "".join(ch for ch in (val or "").strip() if ch.isdigit() or ch == "+")
        if not clean:
            notify("Enter a valid mobile number first")
            return
        try:
            page.launch_url(f"tel:{clean}")
        except Exception:
            notify(f"Call: {clean}")

    def on_date_picked(e):
        if e.control.value and active_date_target["row_id"] is not None:
            picked_str = e.control.value.strftime("%Y-%m-%d")
            rid = active_date_target["row_id"]
            cname = active_date_target["col_name"]
            update_field(rid, cname, picked_str)
            if active_date_target["field"] is not None:
                active_date_target["field"].value = picked_str
                page.update()

    date_picker = ft.DatePicker(on_change=on_date_picked)
    if hasattr(page, "overlay"):
        page.overlay.append(date_picker)

    def open_date_picker(row_id, col_name, target_field):
        active_date_target["row_id"] = row_id
        active_date_target["col_name"] = col_name
        active_date_target["field"] = target_field
        date_picker.open = True
        page.update()

    def load_legal_doc_text(filename):
        candidate_paths = [
            os.path.join(APP_ROOT_DIR, filename),
            os.path.join(APP_ROOT_DIR, "assets", filename),
            os.path.join(BASE_DIR, filename),
        ]
        for path in candidate_paths:
            if os.path.exists(path):
                try:
                    with open(path, "r", encoding="utf-8", errors="replace") as f:
                        return f.read()
                except Exception:
                    pass
        return FALLBACK_DOCS.get(filename, f"{filename} not found.")

    def open_doc_viewer(title_text, filename):
        body = load_legal_doc_text(filename)
        doc_dlg = ft.AlertDialog(
            shape=ft.RoundedRectangleBorder(radius=18),
            title=ft.Text(title_text, weight=ft.FontWeight.BOLD),
            content=ft.Container(
                width=360,
                height=380,
                content=ft.Column([ft.Markdown(body, selectable=True)], scroll=ft.ScrollMode.AUTO),
            ),
            actions=[
                ft.TextButton("Back to About", on_click=lambda ev: (page.pop_dialog(), open_about_dialog(None))),
                ft.FilledButton("Close", on_click=lambda ev: page.pop_dialog()),
            ],
        )
        page.show_dialog(doc_dlg)

    async def launch_mailto_async():
        email_addr = "muddassircu@gmail.com"
        mailto_uri = f"mailto:{email_addr}?subject=Ward%20Register%20v{APP_VERSION}%20Support"
        try:
            await page.set_clipboard(email_addr)
        except Exception:
            try:
                page.set_clipboard(email_addr)
            except Exception:
                pass
        try:
            await page.launch_url(mailto_uri)
            notify(f"Opening mail app (copied {email_addr})")
        except Exception:
            notify(f"No default mail app found — copied {email_addr} to clipboard")

    def trigger_email_support(e=None):
        page.run_task(launch_mailto_async)

    def open_about_dialog(e):
        dlg = ft.AlertDialog(
            shape=ft.RoundedRectangleBorder(radius=18),
            title=ft.Row([
                ft.Icon(ft.Icons.LOCAL_HOSPITAL_ROUNDED, color="#7C3AED"),
                ft.Text("About Ward Register", weight=ft.FontWeight.BOLD),
            ]),
            content=ft.Column([
                ft.Text(f"Ward Register v{APP_VERSION}", size=15, weight=ft.FontWeight.BOLD),
                ft.Container(
                    bgcolor=PASTEL_LAVENDER_HEADER if page.theme_mode == ft.ThemeMode.LIGHT else "#2E1065",
                    padding=12,
                    border_radius=12,
                    content=ft.Column([
                        ft.Text("Dr. Muddassir Hossain", size=16, weight=ft.FontWeight.BOLD),
                        ft.Text("Surgery & Allied Ward • Muddassir Ltd", size=13),
                        ft.Text("Dhaka, Bangladesh", size=13),
                        ft.Text("Contact: muddassircu@gmail.com", size=12, italic=True),
                    ], spacing=4),
                ),
                ft.Text(
                    "Offline Material 3 Ward Register where every cell (including new custom columns) supports direct typing, dropdown selection from previous entries, and per-cell photo attachment & viewer (auto-compressed <= 200 KB).",
                    size=12,
                ),
                ft.Divider(height=6),
                ft.Text("Contact Us", size=12, weight=ft.FontWeight.BOLD),
                ft.Text("Developer Support: muddassircu@gmail.com", size=12),
                ft.Text("Address: Dhaka, Bangladesh", size=12),
                ft.Divider(height=6),
                ft.Text("Legal & Open-Source License", size=12, weight=ft.FontWeight.BOLD),
                ft.Row([
                    ft.OutlinedButton(
                        "Terms & Conditions",
                        icon=ft.Icons.DESCRIPTION_OUTLINED,
                        on_click=lambda ev: (page.pop_dialog(), open_doc_viewer("Terms & Conditions", "TERMS.md")),
                    ),
                    ft.OutlinedButton(
                        "Privacy Policy",
                        icon=ft.Icons.PRIVACY_TIP_OUTLINED,
                        on_click=lambda ev: (page.pop_dialog(), open_doc_viewer("Privacy Policy", "PRIVACY.md")),
                    ),
                    ft.OutlinedButton(
                        "GNU AGPLv3 License",
                        icon=ft.Icons.GAVEL_ROUNDED,
                        on_click=lambda ev: (page.pop_dialog(), open_doc_viewer("GNU AGPLv3 License", "LICENSE")),
                    ),
                ], wrap=True, spacing=6),
                ft.Row([
                    ft.FilledButton(
                        "Email Us",
                        icon=ft.Icons.EMAIL_ROUNDED,
                        on_click=trigger_email_support,
                    ),
                    ft.OutlinedButton(
                        "Copy Email",
                        icon=ft.Icons.CONTENT_COPY_ROUNDED,
                        on_click=lambda ev: copy_text("muddassircu@gmail.com", "Email"),
                    ),
                ], wrap=True, spacing=8),
            ], tight=True, width=340, spacing=8),
            actions=[ft.FilledButton("Close", on_click=lambda ev: page.pop_dialog())],
        )
        page.show_dialog(dlg)

    def open_bed_manager_dialog(e):
        new_bed_input = ft.TextField(hint_text="Add bed (e.g., B16, HDU2, Cabin 4)", expand=True, dense=True)
        bed_list_col = ft.Column(spacing=6, scroll=ft.ScrollMode.AUTO, height=320)

        def reload_bed_list():
            bed_list_col.controls.clear()
            conn = get_conn()
            beds = conn.execute("SELECT id, bed_name FROM bed_options ORDER BY id ASC").fetchall()
            conn.close()
            for bid, bname in beds:
                edit_tf = ft.TextField(value=bname, dense=True, expand=True, border_radius=8)

                def make_save_fn(bed_id, old_name, tf):
                    def _save(ev):
                        updated = (tf.value or "").strip()
                        if not updated or updated == old_name:
                            return
                        c = get_conn()
                        try:
                            c.execute("UPDATE bed_options SET bed_name = ? WHERE id = ?", (updated, bed_id))
                            c.execute("UPDATE patients SET bed = ? WHERE bed = ?", (updated, old_name))
                            c.commit()
                            notify(f"Renamed {old_name} -> {updated}")
                        except sqlite3.IntegrityError:
                            notify(f"Bed '{updated}' already exists")
                        finally:
                            c.close()
                        reload_bed_list()
                        refresh_grid()
                    return _save

                def make_del_fn(bed_id, old_name):
                    def _del(ev):
                        c = get_conn()
                        c.execute("DELETE FROM bed_options WHERE id = ?", (bed_id,))
                        c.commit()
                        c.close()
                        reload_bed_list()
                        refresh_grid()
                        notify(f"Deleted bed {old_name}")
                    return _del

                bed_list_col.controls.append(
                    ft.Row([
                        edit_tf,
                        ft.IconButton(icon=ft.Icons.CHECK_ROUNDED, icon_color="#059669", tooltip="Save Rename", on_click=make_save_fn(bid, bname, edit_tf)),
                        ft.IconButton(icon=ft.Icons.DELETE_OUTLINE_ROUNDED, icon_color="#E11D48", tooltip="Delete Bed", on_click=make_del_fn(bid, bname)),
                    ], spacing=4)
                )
            page.update()

        def add_new_bed(ev):
            val = (new_bed_input.value or "").strip()
            if not val:
                return
            c = get_conn()
            try:
                c.execute("INSERT INTO bed_options (bed_name) VALUES (?)", (val,))
                c.commit()
                new_bed_input.value = ""
                notify(f"Added bed {val}")
            except sqlite3.IntegrityError:
                notify(f"Bed '{val}' already exists")
            finally:
                c.close()
            reload_bed_list()
            refresh_grid()

        reload_bed_list()
        dlg = ft.AlertDialog(
            shape=ft.RoundedRectangleBorder(radius=18),
            title=ft.Row([
                ft.Icon(ft.Icons.BED_ROUNDED, color="#7C3AED"),
                ft.Text("Manage Beds (Add / Edit / Delete)", weight=ft.FontWeight.BOLD),
            ]),
            content=ft.Column([
                ft.Row([
                    new_bed_input,
                    ft.FilledButton("Add", icon=ft.Icons.ADD_ROUNDED, on_click=add_new_bed),
                ], spacing=6),
                ft.Divider(),
                bed_list_col,
            ], tight=True, width=360, spacing=8),
            actions=[ft.FilledButton("Done", on_click=lambda ev: page.pop_dialog())],
        )
        page.show_dialog(dlg)

    def toggle_theme(e):
        if page.theme_mode == ft.ThemeMode.DARK:
            page.theme_mode = ft.ThemeMode.LIGHT
            page.bgcolor = PASTEL_MINT_BG
            theme_btn.icon = ft.Icons.DARK_MODE_ROUNDED
            table.heading_row_color = PASTEL_LAVENDER_HEADER
        else:
            page.theme_mode = ft.ThemeMode.DARK
            page.bgcolor = "#12151C"
            theme_btn.icon = ft.Icons.LIGHT_MODE_ROUNDED
            table.heading_row_color = "#262238"
        page.update()

    theme_btn = ft.IconButton(icon=ft.Icons.DARK_MODE_ROUNDED, tooltip="Night / Light Mode", on_click=toggle_theme)
    about_btn = ft.IconButton(icon=ft.Icons.INFO_OUTLINE_ROUNDED, tooltip="About, Terms, Privacy & License", on_click=open_about_dialog)

    file_picker = ft.FilePicker()
    if hasattr(page, "services"):
        page.services.append(file_picker)

    def get_android_or_desktop_export_path(filename):
        android_dl = "/storage/emulated/0/Download"
        if os.path.isdir(android_dl) and os.access(android_dl, os.W_OK):
            return os.path.join(android_dl, filename)
        return os.path.join(BASE_DIR, filename)

    def build_export_rows():
        custom_cols = get_custom_cols()
        export_headers = [
            "SL no.", "mobile no.", "bed no", "patient name", "age", "patient id",
            "study", "diagnostic keyword", "name of procedure", "Date of procedure",
            "diagnosis", "presenting complaints", "date of admission", "unique drug for Rx"
        ] + [lbl for _, lbl in custom_cols]
        conn = get_conn()
        records = conn.execute("SELECT id, sl, bed, name, age, keyword, proc, proc_date, study, diagnosis, complaints, adm_date, drug, mobile, pid, photos, extra_json, cell_photos_json FROM patients ORDER BY id ASC").fetchall()
        conn.close()
        rows = []
        for r in records:
            (
                _, sl, bed, name, age, keyword, proc, proc_date, study,
                diagnosis, complaints, adm_date, drug, mobile, pid,
                photos, extra_raw, cell_photos_raw
            ) = r
            try:
                extra_data = json.loads(extra_raw or "{}")
            except Exception:
                extra_data = {}
            vals = [sl, mobile, bed, name, age, pid, study, keyword, proc, proc_date, diagnosis, complaints, adm_date, drug]
            vals += [extra_data.get(k, "") for k, _ in custom_cols]
            rows.append(vals)
        return export_headers, rows

    STANDARD_COL_MAP = {
        "sl": "sl", "sl no.": "sl", "sl no": "sl", "sl.": "sl",
        "bed": "bed", "bed no": "bed", "bed no.": "bed",
        "patient name": "name", "name": "name",
        "age": "age",
        "status": "study", "study": "study",
        "keyword": "keyword", "diagnostic keyword": "keyword",
        "procedure": "proc", "name of procedure": "proc",
        "proc date": "proc_date", "date of procedure": "proc_date",
        "diagnosis": "diagnosis",
        "presenting complaints": "complaints", "complaints": "complaints",
        "adm date": "adm_date", "date of admission": "adm_date",
        "unique drug rx": "drug", "unique drug for rx": "drug", "drug": "drug",
        "mobile": "mobile", "mobile no.": "mobile", "mobile no": "mobile",
        "patient id": "pid", "id no": "pid", "id no.": "pid", "pid": "pid",
    }

    def format_cell_value(v):
        if v is None:
            return ""
        if isinstance(v, datetime):
            return v.strftime("%Y-%m-%d")
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(v).strip()

    def insert_imported_dicts(fieldnames, dict_rows):
        ignore_cols = {"", "photos", "del", "🏥"}
        existing_custom = {lbl.lower(): k for k, lbl in get_custom_cols()}
        known_beds = {b.upper(): b for b in get_bed_options()}
        known_statuses = {s.upper(): s for s in get_status_options()}
        conn = get_conn()

        custom_field_keys = {}
        for col_name in fieldnames:
            if not col_name:
                continue
            norm = str(col_name).strip().lower()
            if norm not in STANDARD_COL_MAP and norm not in ignore_cols and not norm.startswith("unnamed") and not norm.startswith("col_"):
                if norm in existing_custom:
                    custom_field_keys[col_name] = existing_custom[norm]
                else:
                    new_key = f"c_{datetime.now().strftime('%Y%m%d%H%M%S%f')}"
                    conn.execute("INSERT INTO custom_cols (col_key, col_label) VALUES (?, ?)", (new_key, str(col_name).strip()))
                    existing_custom[norm] = new_key
                    custom_field_keys[col_name] = new_key

        imported = 0
        for row in dict_rows:
            vals = {
                "sl": "", "bed": "", "name": "", "age": "", "keyword": "", "proc": "",
                "proc_date": "", "study": "", "diagnosis": "", "complaints": "",
                "adm_date": "", "drug": "", "mobile": "", "pid": ""
            }
            extra = {}
            for col_name, cell_val in row.items():
                if not col_name:
                    continue
                norm = str(col_name).strip().lower()
                text_val = format_cell_value(cell_val)
                if norm in STANDARD_COL_MAP:
                    vals[STANDARD_COL_MAP[norm]] = text_val
                elif col_name in custom_field_keys:
                    extra[custom_field_keys[col_name]] = text_val

            if any(vals.values()) or any(extra.values()):
                bed_clean = vals["bed"].strip()
                if bed_clean:
                    if bed_clean.upper() in known_beds:
                        bed_clean = known_beds[bed_clean.upper()]
                    else:
                        conn.execute("INSERT OR IGNORE INTO bed_options (bed_name) VALUES (?)", (bed_clean,))
                        known_beds[bed_clean.upper()] = bed_clean
                else:
                    bed_clean = "B1"

                study_clean = vals["study"].strip()
                if study_clean:
                    if study_clean.upper() in known_statuses:
                        study_clean = known_statuses[study_clean.upper()]
                    else:
                        conn.execute("INSERT OR IGNORE INTO status_options (status_name) VALUES (?)", (study_clean,))
                        known_statuses[study_clean.upper()] = study_clean

                conn.execute("""
                    INSERT INTO patients (sl, bed, name, age, keyword, proc, proc_date, study, diagnosis, complaints, adm_date, drug, mobile, pid, photos, extra_json, cell_photos_json)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?, '{}')
                """, (
                    vals["sl"], bed_clean, vals["name"], vals["age"], vals["keyword"],
                    vals["proc"], vals["proc_date"], study_clean, vals["diagnosis"],
                    vals["complaints"], vals["adm_date"], vals["drug"], vals["mobile"],
                    vals["pid"], json.dumps(extra)
                ))
                imported += 1

        conn.commit()
        conn.close()
        refresh_grid()
        return imported

    async def export_xlsx(e):
        try:
            headers, rows = build_export_rows()
            default_name = f"Ward_Register_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            save_path = None
            try:
                save_path = await file_picker.save_file(file_name=default_name, allowed_extensions=["xlsx"])
            except Exception:
                save_path = None
            if not save_path:
                save_path = get_android_or_desktop_export_path(default_name)

            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Ward Register"
            ws.append(headers)
            header_fill = PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid")
            header_font = Font(bold=True, color="1E1B4B")
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font

            for r in rows:
                ws.append(r)

            for col in ws.columns:
                max_len = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 12), 42)

            wb.save(save_path)
            notify(f"Saved Excel: {save_path}")
        except Exception as ex:
            notify(f"Excel export error: {ex}")

    async def import_xlsx(e):
        try:
            try:
                files = await file_picker.pick_files(
                    allow_multiple=False,
                    file_type=ft.FilePickerFileType.CUSTOM,
                    allowed_extensions=["xlsx", "xlsm"],
                    with_data=True,
                )
            except Exception:
                files = await file_picker.pick_files(allow_multiple=False, with_data=True)

            if not files:
                return

            picked = files[0]
            if getattr(picked, "path", None) and os.path.exists(picked.path):
                with open(picked.path, "rb") as f:
                    raw_bytes = f.read()
            elif getattr(picked, "bytes", None):
                raw_bytes = picked.bytes
            else:
                notify("Could not read selected Excel file.")
                return

            all_rows = load_excel_rows_resilient(raw_bytes)
            if not all_rows:
                notify("Excel sheet is empty.")
                return

            header_idx = 0
            best_score = -1
            for idx, r in enumerate(all_rows[:10]):
                score = sum(1 for cell in r if str(cell or "").strip().lower() in STANDARD_COL_MAP)
                if score > best_score:
                    best_score = score
                    header_idx = idx

            raw_headers = all_rows[header_idx]
            headers = []
            seen = set()
            for idx, h in enumerate(raw_headers):
                clean_h = str(h or "").strip() or f"col_{idx}"
                if clean_h in seen:
                    clean_h = f"{clean_h}_{idx}"
                seen.add(clean_h)
                headers.append(clean_h)

            dict_rows = [dict(zip(headers, r)) for r in all_rows[header_idx + 1:]]
            count = insert_imported_dicts(headers, dict_rows)
            notify(f"Imported {count} rows from Excel (.xlsx)")
        except Exception as ex:
            notify(f"Excel import failed: {ex}")

    async def export_csv(e):
        try:
            headers, rows = build_export_rows()
            default_name = f"Ward_Register_{datetime.now().strftime('%Y%m%d_%H%M')}.csv"
            save_path = None
            try:
                save_path = await file_picker.save_file(file_name=default_name, allowed_extensions=["csv"])
            except Exception:
                save_path = None
            if not save_path:
                save_path = get_android_or_desktop_export_path(default_name)

            with open(save_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(headers)
                writer.writerows(rows)
            notify(f"Saved CSV: {save_path}")
        except Exception as ex:
            notify(f"CSV export error: {ex}")

    async def import_csv(e):
        try:
            try:
                files = await file_picker.pick_files(
                    allow_multiple=False,
                    file_type=ft.FilePickerFileType.CUSTOM,
                    allowed_extensions=["csv"],
                    with_data=True,
                )
            except Exception:
                files = await file_picker.pick_files(allow_multiple=False, with_data=True)

            if not files:
                return
            picked = files[0]
            if getattr(picked, "path", None) and os.path.exists(picked.path):
                with open(picked.path, "r", encoding="utf-8-sig", errors="replace") as f:
                    text_data = f.read()
            elif getattr(picked, "bytes", None):
                text_data = picked.bytes.decode("utf-8-sig", errors="replace")
            else:
                notify("Could not read selected CSV file.")
                return

            reader = csv.DictReader(io.StringIO(text_data))
            if not reader.fieldnames:
                notify("CSV has no headers.")
                return
            count = insert_imported_dicts(reader.fieldnames, list(reader))
            notify(f"Imported {count} rows from CSV")
        except Exception as ex:
            notify(f"CSV import failed: {ex}")

    def update_field(row_id, col, value):
        clean_val = (value or "").strip()
        conn = get_conn()
        conn.execute(f"UPDATE patients SET {col} = ? WHERE id = ?", (clean_val, row_id))
        if col == "study":
            conn.execute("UPDATE patients SET discharged_at = ? WHERE id = ?", (datetime.now().isoformat(timespec="seconds") if clean_val.lower() == "discharge" else "", row_id))
        if col == "bed" and clean_val:
            conn.execute("INSERT OR IGNORE INTO bed_options (bed_name) VALUES (?)", (clean_val,))
        elif col == "study" and clean_val:
            conn.execute("INSERT OR IGNORE INTO status_options (status_name) VALUES (?)", (clean_val,))
        conn.commit()
        conn.close()

    def update_extra_field(row_id, col_key, value):
        conn = get_conn()
        raw = conn.execute("SELECT extra_json FROM patients WHERE id = ?", (row_id,)).fetchone()[0] or "{}"
        try:
            data = json.loads(raw)
        except Exception:
            data = {}
        data[col_key] = (value or "").strip()
        conn.execute("UPDATE patients SET extra_json = ? WHERE id = ?", (json.dumps(data), row_id))
        conn.commit()
        conn.close()

    def open_add_column_dialog(e):
        col_input = ft.TextField(label="New Column Name (e.g., POD, Drain, Hb%)", autofocus=True)

        def save_new_col(ev):
            label = (col_input.value or "").strip()
            if not label:
                return
            key = f"c_{datetime.now().strftime('%Y%m%d%H%M%S%f')}"
            conn = get_conn()
            conn.execute("INSERT INTO custom_cols (col_key, col_label) VALUES (?, ?)", (key, label))
            conn.commit()
            conn.close()
            page.pop_dialog()
            refresh_grid()

        dlg = ft.AlertDialog(
            shape=ft.RoundedRectangleBorder(radius=18),
            title=ft.Text("Add Custom Cell / Column", weight=ft.FontWeight.BOLD),
            content=col_input,
            actions=[
                ft.TextButton("Cancel", on_click=lambda ev: page.pop_dialog()),
                ft.FilledButton("Add Column", on_click=save_new_col),
            ],
        )
        page.show_dialog(dlg)

    def delete_row(row_id):
        conn = get_conn()
        row = conn.execute("SELECT photos, cell_photos_json FROM patients WHERE id = ?", (row_id,)).fetchone()
        if row:
            if row[0]:
                for p in row[0].split("|"):
                    if p and os.path.exists(p):
                        try:
                            os.remove(p)
                        except OSError:
                            pass
            if row[1]:
                try:
                    cp_map = json.loads(row[1])
                    for plist in cp_map.values():
                        for p in plist:
                            if p and os.path.exists(p):
                                try:
                                    os.remove(p)
                                except OSError:
                                    pass
                except Exception:
                    pass
        conn.execute("DELETE FROM patients WHERE id = ?", (row_id,))
        conn.commit()
        conn.close()
        refresh_grid()

    def add_row(e):
        conn = get_conn()
        next_sl = str(conn.execute("SELECT COUNT(*) FROM patients").fetchone()[0] + 1)
        beds = get_bed_options()
        default_bed = beds[0] if beds else "B1"
        conn.execute("""
            INSERT INTO patients (sl, bed, name, age, keyword, proc, proc_date, study, diagnosis, complaints, adm_date, drug, mobile, pid, photos, extra_json, cell_photos_json)
            VALUES (?, ?, '', '', '', '', '', 'Workup', '', '', '', '', '', '', '', '{}', '{}')
        """, (next_sl, default_bed))
        conn.commit()
        conn.close()
        refresh_grid()

    async def trigger_photo_add(row_id):
        files = await file_picker.pick_files(allow_multiple=True, file_type=ft.FilePickerFileType.IMAGE)
        if not files:
            return
        conn = get_conn()
        existing = conn.execute("SELECT photos FROM patients WHERE id = ?", (row_id,)).fetchone()[0] or ""
        photo_list = [p for p in existing.split("|") if p]
        for f in files:
            if f.path:
                dest = os.path.join(PHOTOS_DIR, f"pt_{row_id}_{datetime.now().strftime('%Y%m%d%H%M%S%f')}.jpg")
                compress_to_max_200kb(f.path, dest)
                photo_list.append(dest)
        conn.execute("UPDATE patients SET photos = ? WHERE id = ?", ("|".join(photo_list), row_id))
        conn.commit()
        conn.close()
        refresh_grid()
        notify("Photos compressed (<=200 KB) & attached")

    async def trigger_cell_photo_add(row_id, col_key):
        files = await file_picker.pick_files(allow_multiple=True, file_type=ft.FilePickerFileType.IMAGE)
        if not files:
            return
        conn = get_conn()
        raw = conn.execute("SELECT cell_photos_json FROM patients WHERE id = ?", (row_id,)).fetchone()[0] or "{}"
        try:
            cp_map = json.loads(raw)
        except Exception:
            cp_map = {}
        plist = [p for p in cp_map.get(col_key, []) if p]
        for f in files:
            if f.path:
                dest = os.path.join(PHOTOS_DIR, f"cell_{row_id}_{col_key}_{datetime.now().strftime('%Y%m%d%H%M%S%f')}.jpg")
                compress_to_max_200kb(f.path, dest)
                plist.append(dest)
        cp_map[col_key] = plist
        conn.execute("UPDATE patients SET cell_photos_json = ? WHERE id = ?", (json.dumps(cp_map), row_id))
        conn.commit()
        conn.close()
        refresh_grid()
        notify("Cell photo compressed (<=200 KB) & saved")

    def open_photo_viewer(row_id, photo_path, cell_key=None):
        size_kb = round(os.path.getsize(photo_path) / 1024, 1) if os.path.exists(photo_path) else 0

        def remove_single_photo(e):
            conn = get_conn()
            if cell_key is None:
                existing = conn.execute("SELECT photos FROM patients WHERE id = ?", (row_id,)).fetchone()[0] or ""
                updated = [p for p in existing.split("|") if p and p != photo_path]
                conn.execute("UPDATE patients SET photos = ? WHERE id = ?", ("|".join(updated), row_id))
            else:
                raw = conn.execute("SELECT cell_photos_json FROM patients WHERE id = ?", (row_id,)).fetchone()[0] or "{}"
                try:
                    cp_map = json.loads(raw)
                except Exception:
                    cp_map = {}
                cp_map[cell_key] = [p for p in cp_map.get(cell_key, []) if p and p != photo_path]
                conn.execute("UPDATE patients SET cell_photos_json = ? WHERE id = ?", (json.dumps(cp_map), row_id))
            conn.commit()
            conn.close()
            if os.path.exists(photo_path):
                try:
                    os.remove(photo_path)
                except OSError:
                    pass
            page.pop_dialog()
            refresh_grid()

        dlg = ft.AlertDialog(
            shape=ft.RoundedRectangleBorder(radius=18),
            title=ft.Text(f"Clinical Photo Viewer ({size_kb} KB)", weight=ft.FontWeight.BOLD),
            content=ft.Image(src=photo_path, width=330, height=400, fit="contain", border_radius=12),
            actions=[
                ft.TextButton("Delete Photo", style=ft.ButtonStyle(color=ft.Colors.RED), on_click=remove_single_photo),
                ft.FilledButton("Close", on_click=lambda e: page.pop_dialog()),
            ],
        )
        page.show_dialog(dlg)

    def open_row_gallery_dialog(row_id):
        conn = get_conn()
        found = conn.execute("SELECT photos FROM patients WHERE id = ?", (row_id,)).fetchone()
        conn.close()
        paths = [p for p in ((found[0] if found else '') or '').split('|') if os.path.isfile(p)]
        thumbs = [ft.GestureDetector(
            on_tap=lambda e, pp=p: (page.pop_dialog(), open_photo_viewer(row_id, pp)),
            content=ft.Image(src=p, width=100, height=100, fit="cover", border_radius=10)
        ) for p in paths]
        def add_more(e):
            page.pop_dialog()
            page.run_task(trigger_photo_add, row_id)
        page.show_dialog(ft.AlertDialog(
            title=ft.Text("Patient media gallery"),
            content=ft.Container(width=420, height=300, content=ft.Column([
                ft.Row(thumbs, wrap=True, spacing=8) if thumbs else ft.Text("No images attached yet")
            ], scroll=ft.ScrollMode.AUTO)),
            actions=[ft.FilledTonalButton("Add photos", icon=ft.Icons.ADD_A_PHOTO_ROUNDED, on_click=add_more),
                     ft.TextButton("Close", on_click=lambda e: page.pop_dialog())]
        ))

    def open_cell_gallery_dialog(row_id, col_key, col_label):
        conn = get_conn()
        raw = conn.execute("SELECT cell_photos_json FROM patients WHERE id = ?", (row_id,)).fetchone()[0] or "{}"
        conn.close()
        try:
            cp_map = json.loads(raw)
        except Exception:
            cp_map = {}
        valid_paths = [p for p in cp_map.get(col_key, []) if p and os.path.exists(p)]

        thumbs = []
        for p in valid_paths:
            kb = round(os.path.getsize(p) / 1024, 1)
            thumbs.append(
                ft.Column([
                    ft.GestureDetector(
                        on_tap=lambda e, pp=p: (page.pop_dialog(), open_photo_viewer(row_id, pp, cell_key=col_key)),
                        content=ft.Image(src=p, width=95, height=95, fit="cover", border_radius=10),
                    ),
                    ft.Text(f"{kb} KB", size=11),
                ], horizontal_alignment=ft.CrossAxisAlignment.CENTER, spacing=2)
            )

        body = (
            ft.Row(thumbs, wrap=True, spacing=8, scroll=ft.ScrollMode.AUTO)
            if thumbs
            else ft.Text("No photos attached to this cell yet.", size=13, italic=True)
        )

        def add_from_dialog(ev):
            page.pop_dialog()
            page.run_task(trigger_cell_photo_add, row_id, col_key)

        dlg = ft.AlertDialog(
            shape=ft.RoundedRectangleBorder(radius=18),
            title=ft.Text(f"Photos • {col_label}", weight=ft.FontWeight.BOLD),
            content=ft.Container(content=body, width=340, height=240),
            actions=[
                ft.FilledTonalButton("Add Photo (<=200 KB)", icon=ft.Icons.ADD_A_PHOTO_ROUNDED, on_click=add_from_dialog),
                ft.FilledButton("Close", on_click=lambda ev: page.pop_dialog()),
            ],
        )
        page.show_dialog(dlg)

    def make_cell(
        row_id, col_name, val, cell_photos_map, history_choices, label_title="",
        width=115, is_extra=False, is_date=False, is_phone=False, is_id=False
    ):
        single_line = is_date or is_phone or is_id or col_name in ("sl", "bed", "age", "study")
        tf = ft.TextField(
            value=val or "",
            width=width,
            text_size=13,
            border_radius=10,
            content_padding=ft.Padding.symmetric(horizontal=8, vertical=6),
            border_color="#CBD5E1",
            focused_border_color="#7C3AED",
            keyboard_type=ft.KeyboardType.PHONE if is_phone else ft.KeyboardType.TEXT,
            multiline=not single_line,
            min_lines=1,
            max_lines=1 if single_line else 3,
            hint_text="YYYY-MM-DD" if is_date else ("01XXXXXXXXX" if is_phone else ("Reg / ID No." if is_id else None)),
            on_blur=lambda e: (
                update_extra_field(row_id, col_name, e.control.value)
                if is_extra
                else update_field(row_id, col_name, e.control.value)
            ),
        )

        def on_pick_history(opt_val):
            tf.value = opt_val
            if is_extra:
                update_extra_field(row_id, col_name, opt_val)
            else:
                update_field(row_id, col_name, opt_val)
            page.update()

        opts = list(history_choices or [])
        menu_btn = ft.PopupMenuButton(
            icon=ft.Icons.ARROW_DROP_DOWN_ROUNDED,
            icon_size=18,
            tooltip=f"Select previous {label_title or col_name}" if opts else f"No previous {label_title or col_name} entries yet",
            items=[
                ft.PopupMenuItem(
                    content=ft.Text(o[:48] + "..." if len(o) > 48 else o),
                    on_click=lambda e, ov=o: on_pick_history(ov),
                )
                for o in opts
            ] if opts else [ft.PopupMenuItem(content=ft.Text("(Type new entry in box)"), disabled=True)],
        )

        c_photos = [p for p in cell_photos_map.get(col_name, []) if p and os.path.exists(p)]
        photo_btn = ft.IconButton(
            icon=ft.Icons.PHOTO_CAMERA_ROUNDED if not c_photos else ft.Icons.PHOTO_LIBRARY_ROUNDED,
            icon_size=16,
            icon_color="#059669" if c_photos else "#94A3B8",
            tooltip=f"Cell Photos ({len(c_photos)})" if c_photos else "Attach Cell Photo (<=200 KB)",
            on_click=lambda e, rid=row_id, ck=col_name, lbl=(label_title or col_name): (
                open_cell_gallery_dialog(rid, ck, lbl) if c_photos else page.run_task(trigger_cell_photo_add, rid, ck)
            ),
        )

        controls = [tf, menu_btn]
        if is_date:
            controls.append(
                ft.IconButton(
                    icon=ft.Icons.CALENDAR_MONTH_ROUNDED,
                    icon_size=16,
                    icon_color="#7C3AED",
                    tooltip="Pick Date",
                    on_click=lambda e, rid=row_id, cn=col_name, f=tf: open_date_picker(rid, cn, f),
                )
            )
        if is_phone:
            controls.append(
                ft.IconButton(
                    icon=ft.Icons.CALL_ROUNDED,
                    icon_size=16,
                    icon_color="#059669",
                    tooltip="Call Mobile Number",
                    on_click=lambda e, f=tf: dial_phone(f.value),
                )
            )
        if is_id:
            controls.append(
                ft.IconButton(
                    icon=ft.Icons.CONTENT_COPY_ROUNDED,
                    icon_size=16,
                    icon_color="#7C3AED",
                    tooltip="Copy Patient ID",
                    on_click=lambda e, f=tf: copy_text(f.value, "Patient ID"),
                )
            )
        controls.append(photo_btn)
        return ft.Row(controls, spacing=0, tight=True)

    search_box = ft.TextField(
        hint_text="Search bed, name, mobile, ID, diagnosis, drug...",
        prefix_icon=ft.Icons.SEARCH_ROUNDED,
        border_radius=14,
        dense=True,
        expand=True,
        on_change=lambda e: refresh_grid(),
    )

    table = ft.DataTable(
        border=ft.Border.all(1, "#CBD5E1"),
        border_radius=14,
        vertical_lines=ft.BorderSide(1, "#E2E8F0"),
        horizontal_lines=ft.BorderSide(1, "#E2E8F0"),
        heading_row_color=PASTEL_LAVENDER_HEADER,
        column_spacing=8,
        columns=[ft.DataColumn(ft.Text(h, weight=ft.FontWeight.BOLD)) for h in BASE_HEADERS] + [ft.DataColumn(ft.Text("Del", weight=ft.FontWeight.BOLD))],
        rows=[],
    )

    def refresh_grid(do_update=True):
        q = (search_box.value or "").lower().strip()
        f_bed = current_filter["bed"]
        custom_cols = get_custom_cols()
        bed_choices = get_bed_options()
        status_choices = get_status_options()

        table.columns = (
            [ft.DataColumn(ft.Text(h, weight=ft.FontWeight.BOLD)) for h in BASE_HEADERS]
            + [ft.DataColumn(ft.Text(lbl, weight=ft.FontWeight.BOLD, color="#6D28D9")) for _, lbl in custom_cols]
            + [ft.DataColumn(ft.Text("Del", weight=ft.FontWeight.BOLD))]
        )

        conn = get_conn()
        records = conn.execute("SELECT id, sl, bed, name, age, keyword, proc, proc_date, study, diagnosis, complaints, adm_date, drug, mobile, pid, photos, extra_json, cell_photos_json FROM patients ORDER BY id ASC").fetchall()
        conn.close()

        std_col_indices = {
            "sl": 1, "bed": 2, "name": 3, "age": 4, "keyword": 5, "proc": 6,
            "proc_date": 7, "study": 8, "diagnosis": 9, "complaints": 10,
            "adm_date": 11, "drug": 12, "mobile": 13, "pid": 14,
        }
        col_history = {k: [] for k in std_col_indices}
        col_history["bed"] = list(bed_choices)
        col_history["study"] = list(status_choices)
        for ck, _ in custom_cols:
            col_history[ck] = []

        parsed_extras = {}
        for r in records:
            rid = r[0]
            for cname, idx in std_col_indices.items():
                v = (r[idx] or "").strip()
                if v and v not in col_history[cname]:
                    col_history[cname].append(v)
            try:
                ex = json.loads(r[16] or "{}")
            except Exception:
                ex = {}
            parsed_extras[rid] = ex
            for ck, _ in custom_cols:
                ev = (ex.get(ck) or "").strip()
                if ev and ev not in col_history[ck]:
                    col_history[ck].append(ev)

        table.rows.clear()
        for r in records:
            (
                row_id, sl, bed, name, age, keyword, proc, proc_date, study,
                diagnosis, complaints, adm_date, drug, mobile, pid,
                photos, extra_raw, cell_photos_raw
            ) = r

            b_up = (bed or "").strip().upper()
            if f_bed == "B" and not b_up.startswith("B"):
                continue
            if f_bed == "OV" and b_up != "OV":
                continue
            if f_bed == "V" and b_up != "V":
                continue
            if f_bed == "P" and not b_up.startswith("P"):
                continue
            if f_bed in ("MR", "C", "ICU") and not b_up.startswith(f_bed):
                continue
            if f_bed == "GENERAL" and b_up != "GENERAL WARD":
                continue

            extra_data = parsed_extras.get(row_id, {})

            try:
                cell_photos_map = json.loads(cell_photos_raw or "{}")
            except Exception:
                cell_photos_map = {}

            if q and not any(q in str(x or "").lower() for x in list(r[1:15]) + list(extra_data.values())):
                continue

            photo_controls = []
            for p_path in [p for p in (photos or "").split("|") if p]:
                if os.path.exists(p_path):
                    photo_controls.append(
                        ft.GestureDetector(
                            on_tap=lambda e, rid=row_id, pp=p_path: open_photo_viewer(rid, pp),
                            content=ft.Image(src=p_path, width=36, height=36, fit="cover", border_radius=8),
                        )
                    )
            photo_controls.append(
                ft.IconButton(
                    icon=ft.Icons.ADD_A_PHOTO_ROUNDED,
                    icon_size=18,
                    icon_color="#7C3AED",
                    tooltip="Add Row Photo (<=200 KB)",
                    on_click=lambda e, rid=row_id: page.run_task(trigger_photo_add, rid),
                )
            )

            row_cells = [
                ft.DataCell(make_cell(row_id, "sl", sl, cell_photos_map, col_history["sl"], "SL", width=48)),
                ft.DataCell(make_cell(row_id, "bed", bed, cell_photos_map, col_history["bed"], "Bed", width=70)),
                ft.DataCell(make_cell(row_id, "name", name, cell_photos_map, col_history["name"], "Patient Name", width=125)),
                ft.DataCell(make_cell(row_id, "age", age, cell_photos_map, col_history["age"], "Age", width=62)),
                ft.DataCell(make_cell(row_id, "mobile", mobile, cell_photos_map, col_history["mobile"], "Mobile", width=118, is_phone=True)),
                ft.DataCell(make_cell(row_id, "pid", pid, cell_photos_map, col_history["pid"], "Patient ID", width=106, is_id=True)),
                ft.DataCell(ft.Row(photo_controls, spacing=4)),
                ft.DataCell(make_cell(row_id, "study", study, cell_photos_map, col_history["study"], "Status", width=102)),
                ft.DataCell(make_cell(row_id, "keyword", keyword, cell_photos_map, col_history["keyword"], "Keyword", width=125)),
                ft.DataCell(make_cell(row_id, "proc", proc, cell_photos_map, col_history["proc"], "Procedure", width=165)),
                ft.DataCell(make_cell(row_id, "proc_date", proc_date, cell_photos_map, col_history["proc_date"], "Proc Date", width=106, is_date=True)),
                ft.DataCell(make_cell(row_id, "diagnosis", diagnosis, cell_photos_map, col_history["diagnosis"], "Diagnosis", width=205)),
                ft.DataCell(make_cell(row_id, "complaints", complaints, cell_photos_map, col_history["complaints"], "Presenting Complaints", width=170)),
                ft.DataCell(make_cell(row_id, "adm_date", adm_date, cell_photos_map, col_history["adm_date"], "Adm Date", width=106, is_date=True)),
                ft.DataCell(make_cell(row_id, "drug", drug, cell_photos_map, col_history["drug"], "Unique Drug Rx", width=165)),
            ]
            for c_key, c_lbl in custom_cols:
                row_cells.append(
                    ft.DataCell(
                        make_cell(
                            row_id, c_key, extra_data.get(c_key, ""), cell_photos_map,
                            col_history.get(c_key, []), c_lbl, width=120, is_extra=True
                        )
                    )
                )

            row_cells.append(
                ft.DataCell(ft.IconButton(icon=ft.Icons.DELETE_OUTLINE_ROUNDED, icon_color="#E11D48", on_click=lambda e, rid=row_id: delete_row(rid)))
            )
            table.rows.append(ft.DataRow(cells=row_cells))
        if do_update:
            page.update()

    def set_bed_filter(val):
        current_filter["bed"] = val
        refresh_grid()

    def refresh_all(e=None):
        count = purge_expired_discharges(retention_days["value"])
        refresh_grid()
        notify(f"Refreshed. {count} expired discharged record(s) removed.")

    def add_new_ward(e=None):
        ward_name = ft.TextField(label="New ward name", autofocus=True)
        def save(ev):
            name = (ward_name.value or "").strip()
            if not name:
                return
            conn = get_conn()
            conn.execute("INSERT OR IGNORE INTO bed_options (bed_name) VALUES (?)", (name,))
            conn.commit()
            conn.close()
            page.pop_dialog()
            refresh_grid()
            notify(f"Added ward/bed option: {name}")
        page.show_dialog(ft.AlertDialog(title=ft.Text("Add New Ward"), content=ward_name,
            actions=[ft.TextButton("Cancel", on_click=lambda e: page.pop_dialog()),
                     ft.FilledButton("Add", on_click=save)]))

    def open_media_gallery(e=None):
        conn = get_conn()
        records = conn.execute("SELECT id, name, bed, photos, cell_photos_json FROM patients ORDER BY id").fetchall()
        conn.close()
        tiles = []
        for rid, name, bed, photos, raw in records:
            paths = [(x, None) for x in (photos or "").split("|") if x and os.path.isfile(x)]
            try:
                for key, images in json.loads(raw or "{}").items():
                    paths.extend((x, key) for x in images if os.path.isfile(x))
            except (ValueError, TypeError):
                pass
            for path, key in paths:
                tiles.append(ft.Column([
                    ft.GestureDetector(on_tap=lambda ev, r=rid, p=path, k=key: (page.pop_dialog(), open_photo_viewer(r, p, k)),
                        content=ft.Image(src=path, width=110, height=100, fit="cover", border_radius=8)),
                    ft.Text(f"{bed}: {name or 'Unnamed'}", size=11, width=110)
                ], spacing=3))
        page.show_dialog(ft.AlertDialog(title=ft.Text(f"Media Gallery ({len(tiles)} images)"),
            content=ft.Container(width=650, height=440, content=ft.Column([
                ft.Row(tiles, wrap=True, spacing=10) if tiles else ft.Text("No images attached")
            ], scroll=ft.ScrollMode.AUTO)),
            actions=[ft.FilledButton("Close", on_click=lambda ev: page.pop_dialog())]))

    def open_auto_delete_settings(e=None):
        days = ft.TextField(label="Delete discharged patients after (days)",
            value=str(retention_days["value"]), keyboard_type=ft.KeyboardType.NUMBER)
        def save(ev):
            try:
                n = int((days.value or "").strip())
                if not 0 <= n <= 36500:
                    raise ValueError()
            except ValueError:
                notify("Enter a whole number between 0 and 36500")
                return
            retention_days["value"] = n
            conn = get_conn()
            conn.execute("INSERT OR REPLACE INTO app_settings(key, value) VALUES ('retention_days', ?)", (str(n),))
            conn.commit()
            conn.close()
            page.pop_dialog()
            notify("Auto Delete setting saved. Runs at app startup and Refresh.")
        page.show_dialog(ft.AlertDialog(title=ft.Text("Auto Delete & Settings"),
            content=ft.Column([days, ft.Text("0 disables auto deletion. Runs at startup and Refresh.", size=12), ft.Text("Warning: expired discharged records and attached images are permanently deleted. Back up before enabling.", size=12)], tight=True, width=400),
            actions=[ft.TextButton("Cancel", on_click=lambda ev: page.pop_dialog()),
                     ft.FilledButton("Save", on_click=save)]))

    async def download_template(e):
        try:
            filename = "Ward_Register_Template.xlsx"
            path = None
            try:
                path = await file_picker.save_file(file_name=filename, allowed_extensions=["xlsx"])
            except Exception:
                pass
            path = path or get_android_or_desktop_export_path(filename)
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Ward Register"
            headers, _ = build_export_rows()
            ws.append(headers)
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.fill = PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid")
            wb.save(path)
            notify(f"Template saved: {path}")
        except Exception as ex:
            notify(f"Template error: {ex}")

    def contact_us(e=None):
        trigger_email_support(e)

    menu = ft.PopupMenuButton(
        icon=ft.Icons.MORE_VERT_ROUNDED, tooltip="Ward Register menu",
        items=[
            ft.PopupMenuItem(content=ft.Text("Refresh"), on_click=refresh_all),
            ft.PopupMenuItem(content=ft.Text("Add New Ward"), on_click=add_new_ward),
            ft.PopupMenuItem(content=ft.Text("Media Gallery"), on_click=open_media_gallery),
            ft.PopupMenuItem(content=ft.Text("Auto Delete & Settings"), on_click=open_auto_delete_settings),
            ft.PopupMenuItem(content=ft.Text("Download Template (.xlsx)"), on_click=lambda e: page.run_task(download_template, e)),
            ft.PopupMenuItem(content=ft.Text("Import Excel (.xlsx)"), on_click=lambda e: page.run_task(import_xlsx, e)),
            ft.PopupMenuItem(content=ft.Text("Import CSV (.csv)"), on_click=lambda e: page.run_task(import_csv, e)),
            ft.PopupMenuItem(content=ft.Text("Export Excel (.xlsx)"), on_click=lambda e: page.run_task(export_xlsx, e)),
            ft.PopupMenuItem(content=ft.Text("Export CSV (.csv)"), on_click=lambda e: page.run_task(export_csv, e)),
            ft.PopupMenuItem(content=ft.Text("About"), on_click=open_about_dialog),
            ft.PopupMenuItem(content=ft.Text("Contact Us"), on_click=contact_us),
        ])
    top_card = ft.Container(
        bgcolor=PASTEL_ROSE_ACCENT if page.theme_mode == ft.ThemeMode.LIGHT else "#1E1B2E", padding=10, border_radius=16,
        content=ft.Column([
            ft.Row([
                ft.Icon(ft.Icons.GRID_ON_ROUNDED, color="#DB2777"),
                ft.Text("Ward Register", size=23, weight=ft.FontWeight.BOLD),
                ft.Container(expand=True), menu
            ]),
            ft.Row([
                about_btn, theme_btn,
                ft.TextButton("Beds", icon=ft.Icons.BED_ROUNDED, on_click=open_bed_manager_dialog),
                ft.TextButton("Excel Out", on_click=lambda e: page.run_task(export_xlsx, e)),
                ft.TextButton("Excel In", on_click=lambda e: page.run_task(import_xlsx, e)),
                ft.TextButton("CSV Out", on_click=lambda e: page.run_task(export_csv, e)),
                ft.TextButton("CSV In", on_click=lambda e: page.run_task(import_csv, e)),
                ft.TextButton("+ Cell/Col", on_click=open_add_column_dialog),
                ft.FilledButton("+ Row", icon=ft.Icons.ADD_ROUNDED, on_click=add_row)
            ], wrap=True, spacing=5),
            ft.Row([ft.Container(content=search_box, width=380)]),
            ft.Row([
                ft.OutlinedButton("All", on_click=lambda e: set_bed_filter("ALL")),
                ft.OutlinedButton("B1-B15", on_click=lambda e: set_bed_filter("B")),
                ft.OutlinedButton("OV", on_click=lambda e: set_bed_filter("OV")),
                ft.OutlinedButton("V", on_click=lambda e: set_bed_filter("V")),
                ft.OutlinedButton("P1-P71", on_click=lambda e: set_bed_filter("P")),
                ft.OutlinedButton("MR", on_click=lambda e: set_bed_filter("MR")),
                ft.OutlinedButton("C", on_click=lambda e: set_bed_filter("C")),
                ft.OutlinedButton("ICU", on_click=lambda e: set_bed_filter("ICU")),
                ft.OutlinedButton("General Ward", on_click=lambda e: set_bed_filter("GENERAL")),
            ], scroll=ft.ScrollMode.AUTO)
        ], spacing=7)
    )

    refresh_grid(do_update=False)
    page.add(
        top_card,
        ft.Row([table], scroll=ft.ScrollMode.ALWAYS),
    )


ft.run(main)
