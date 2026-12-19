

import base64
import csv
import datetime
import io
import json
import os
import re
import shutil
import sqlite3
import uuid
import flet as ft
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageOps

APP_NAME = "Ward Register"
APP_VERSION = "1.3.0"
CONTACT_EMAIL = "muddassircu@gmail.com"
DEFAULT_WARD = "General"

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "ward_data")
MEDIA_DIR = os.path.join(DATA_DIR, "media")
DB_PATH = os.path.join(DATA_DIR, "ward_register.db")

os.makedirs(MEDIA_DIR, exist_ok=True)

CSV_HEADERS = [
    "🏥",
    "SL no.",
    "mobile no.",
    "bed no",
    "patient name",
    "age",
    "diagnostic keyword",
    "name of procedure",
    "Date of procedure",
    "study",
    "diagnosis",
    "presenting complaints",
    "date of admission",
    "unique drug for Rx",
    "patient id",
]

SAMPLE_SEED_ROWS = [
    ["", "1", "01XXXXXXXXX", "OV", "mina", "", "ca GB", "", "", "", "ca GB e dm", "", "", "", ""],
    ["", "2", "01XXXXXXXXX", "OV", "sokina", "", "diabetic foot", "", "", "", "diabetic foot", "", "", "", ""],
    ["", "3", "01XXXXXXXXX", "OV", "ruma", "", "hepatic abscess", "pigtail drainage", "", "", "hepatic abscess e sub phrenic collection", "", "", "", ""],
    ["", "4", "01XXXXXXXXX", "B4", "nila", "", "ca colon", "gut restoration", "", "", "gut restoration f recurrent adenocarcinoma colon e total colectomy e IRA e ileostomy", "", "", "", ""],
]

WARD_GROUPS = ["All", "B1-B15", "OV", "V", "P1-P71", "MR", "C", "ICU"]


def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def classify_ward_group(bed: str, explicit_ward: str = "") -> str:
    w = (explicit_ward or "").strip()
    if w and w not in ("", "General", "General Ward", "Default Ward"):
        return w
    b = (bed or "").strip().upper()
    if not b:
        return "All"
    if b.startswith("ICU"):
        return "ICU"
    if b.startswith("OV"):
        return "OV"
    if b.startswith("MR"):
        return "MR"
    if b.startswith("B"):
        return "B1-B15"
    if b.startswith("P"):
        return "P1-P71"
    if b.startswith("C"):
        return "C"
    if b.startswith("V"):
        return "V"
    return w or DEFAULT_WARD


def init_db():
    with get_conn() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS wards (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT UNIQUE NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS custom_columns (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                col_name TEXT UNIQUE NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS patients (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ward_name TEXT NOT NULL DEFAULT 'All',
                sl_no TEXT DEFAULT '',
                mobile_no TEXT DEFAULT '',
                bed_no TEXT DEFAULT '',
                patient_name TEXT NOT NULL DEFAULT '',
                age TEXT DEFAULT '',
                diagnostic_keyword TEXT DEFAULT '',
                procedure_name TEXT DEFAULT '',
                procedure_date TEXT DEFAULT '',
                study TEXT DEFAULT '',
                diagnosis TEXT DEFAULT '',
                presenting_complaints TEXT DEFAULT '',
                admit_date TEXT DEFAULT '',
                unique_drug_rx TEXT DEFAULT '',
                patient_id TEXT DEFAULT '',
                status TEXT DEFAULT 'Admitted',
                photos_json TEXT DEFAULT '[]',
                extra_json TEXT DEFAULT '{}',
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT
            )
            """
        )

        cols = [r["name"] for r in conn.execute("PRAGMA table_info(patients)").fetchall()]
        migrations = {
            "ward_name": "TEXT NOT NULL DEFAULT 'All'",
            "sl_no": "TEXT DEFAULT ''",
            "mobile_no": "TEXT DEFAULT ''",
            "bed_no": "TEXT DEFAULT ''",
            "age": "TEXT DEFAULT ''",
            "diagnostic_keyword": "TEXT DEFAULT ''",
            "procedure_name": "TEXT DEFAULT ''",
            "procedure_date": "TEXT DEFAULT ''",
            "study": "TEXT DEFAULT ''",
            "diagnosis": "TEXT DEFAULT ''",
            "presenting_complaints": "TEXT DEFAULT ''",
            "admit_date": "TEXT DEFAULT ''",
            "unique_drug_rx": "TEXT DEFAULT ''",
            "patient_id": "TEXT DEFAULT ''",
            "status": "TEXT DEFAULT 'Admitted'",
            "photos_json": "TEXT DEFAULT '[]'",
            "extra_json": "TEXT DEFAULT '{}'",
            "updated_at": "TEXT DEFAULT CURRENT_TIMESTAMP",
        }
        for cname, cdef in migrations.items():
            if cname not in cols:
                conn.execute(f"ALTER TABLE patients ADD COLUMN {cname} {cdef}")

        if "photo_path" in cols:
            for r in conn.execute("SELECT id, photo_path, photos_json FROM patients WHERE photo_path IS NOT NULL AND photo_path != ''").fetchall():
                try:
                    arr = json.loads(r["photos_json"] or "[]")
                except Exception:
                    arr = []
                if r["photo_path"] not in arr:
                    arr.append(r["photo_path"])
                    conn.execute("UPDATE patients SET photos_json = ? WHERE id = ?", (json.dumps(arr), r["id"]))

        for wg in WARD_GROUPS:
            if wg != "All":
                conn.execute("INSERT OR IGNORE INTO wards (name) VALUES (?)", (wg,))

        defaults = {
            "theme_mode": "light",
            "auto_delete_days": "0",
            "auto_delete_orphans": "1",
            "active_ward": "All",
        }
        for k, v in defaults.items():
            conn.execute("INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)", (k, v))
        conn.commit()


def get_setting(key: str, default: str = "") -> str:
    with get_conn() as conn:
        row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
        return row["value"] if row else default


def set_setting(key: str, value: str):
    with get_conn() as conn:
        conn.execute(
            "INSERT INTO settings (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            (key, str(value)),
        )
        conn.commit()


def compress_and_store_image(src_path: str) -> str:
    if not src_path or not os.path.exists(src_path):
        return ""
    dest_name = f"img_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}.jpg"
    dest_path = os.path.join(MEDIA_DIR, dest_name)
    try:
        with Image.open(src_path) as im:
            im = ImageOps.exif_transpose(im)
            if im.mode != "RGB":
                im = im.convert("RGB")
            im.thumbnail((1280, 1280))
            im.save(dest_path, format="JPEG", quality=82, optimize=True)
    except Exception:
        shutil.copy2(src_path, dest_path)
    return dest_path


def make_thumb_b64(path: str, size=(150, 150)) -> str:
    if not path or not os.path.exists(path):
        return ""
    try:
        with Image.open(path) as im:
            im = ImageOps.exif_transpose(im)
            if im.mode != "RGB":
                im = im.convert("RGB")
            im.thumbnail(size)
            buf = io.BytesIO()
            im.save(buf, format="JPEG", quality=72)
            return base64.b64encode(buf.getvalue()).decode("ascii")
    except Exception:
        return ""


def parse_date_safe(val: str):
    if not val:
        return None
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d", "%d %b %Y", "%d %B %Y"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except Exception:
            pass
    try:
        return datetime.date.fromisoformat(s[:10])
    except Exception:
        return None


def get_row_photos(row) -> list:
    try:
        arr = json.loads(row["photos_json"] or "[]")
        return [p for p in arr if p and os.path.exists(p)]
    except Exception:
        return []


def run_auto_delete():
    days = int(get_setting("auto_delete_days", "0") or "0")
    delete_orphans = get_setting("auto_delete_orphans", "1") == "1"
    removed_patients = 0
    removed_files = 0

    with get_conn() as conn:
        if days > 0:
            cutoff = datetime.date.today() - datetime.timedelta(days=days)
            rows = conn.execute(
                "SELECT id, admit_date, procedure_date, updated_at, status, photos_json FROM patients WHERE LOWER(status) LIKE '%discharg%'"
            ).fetchall()
            for r in rows:
                dt = (
                    parse_date_safe(r["procedure_date"])
                    or parse_date_safe(r["admit_date"])
                    or parse_date_safe(r["updated_at"])
                )
                if dt and dt <= cutoff:
                    for p in get_row_photos(r):
                        try:
                            os.remove(p)
                            removed_files += 1
                        except OSError:
                            pass
                    conn.execute("DELETE FROM patients WHERE id = ?", (r["id"],))
                    removed_patients += 1
            conn.commit()

        if delete_orphans and os.path.exists(MEDIA_DIR):
            referenced = set()
            for r in conn.execute("SELECT photos_json FROM patients").fetchall():
                for p in get_row_photos(r):
                    referenced.add(os.path.abspath(p))
            for fname in os.listdir(MEDIA_DIR):
                fpath = os.path.abspath(os.path.join(MEDIA_DIR, fname))
                if os.path.isfile(fpath) and fpath not in referenced:
                    try:
                        os.remove(fpath)
                        removed_files += 1
                    except OSError:
                        pass

    return removed_patients, removed_files


def import_rows_into_db(rows_dicts: list, fallback_ward: str = "All") -> int:
    inserted = 0
    with get_conn() as conn:
        for item in rows_dicts:
            name = (
                item.get("patient name")
                or item.get("patient_name")
                or item.get("name")
                or item.get("patient")
                or ""
            ).strip()
            if not name:
                continue

            bed = (item.get("bed no") or item.get("bed") or item.get("bed_no") or "").strip()
            explicit_w = (item.get("ward") or item.get("ward_name") or item.get("🏥") or "").strip()
            ward = classify_ward_group(bed, explicit_w if explicit_w else ("" if fallback_ward == "All" else fallback_ward))

            proc = (
                item.get("name of procedure")
                or item.get("procedure_name")
                or item.get("procedure")
                or ""
            ).strip()
            status_val = "Expired" if "expired" in proc.lower() else (item.get("status") or "Admitted")

            if ward and ward != "All":
                conn.execute("INSERT OR IGNORE INTO wards (name) VALUES (?)", (ward,))

            conn.execute(
                """
                INSERT INTO patients (
                    ward_name, sl_no, mobile_no, bed_no, patient_name, age,
                    diagnostic_keyword, procedure_name, procedure_date, study,
                    diagnosis, presenting_complaints, admit_date, unique_drug_rx,
                    patient_id, status
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    ward,
                    (item.get("sl no.") or item.get("sl no") or item.get("sl") or "").strip(),
                    (item.get("mobile no.") or item.get("mobile no") or item.get("mobile") or item.get("phone") or "").strip(),
                    bed,
                    name,
                    (item.get("age") or item.get("age/sex") or "").strip(),
                    (item.get("diagnostic keyword") or item.get("keyword") or "").strip(),
                    proc,
                    (item.get("date of procedure") or item.get("procedure date") or "").strip(),
                    (item.get("study") or "").strip(),
                    (item.get("diagnosis") or item.get("dx") or "").strip(),
                    (item.get("presenting complaints") or item.get("complaints") or "").strip(),
                    (item.get("date of admission") or item.get("admit date") or "").strip(),
                    (item.get("unique drug for rx") or item.get("rx") or item.get("drug") or "").strip(),
                    (item.get("patient id") or item.get("patient_id") or "").strip(),
                    status_val,
                ),
            )
            inserted += 1
        conn.commit()
    return inserted


def import_spreadsheet_file(path: str, fallback_ward: str = "All") -> int:
    ext = os.path.splitext(path)[1].lower()
    rows_data = []
    if ext == ".csv":
        with open(path, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                rows_data.append(
                    {(k or "").strip().lower(): (v or "").strip() for k, v in row.items() if k is not None}
                )
    else:
        # Use read_only=True first to bypass broken/corrupt Excel stylesheet XML
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
        except Exception:
            wb = load_workbook(path, data_only=True)
        ws = wb.active
        raw = list(ws.iter_rows(values_only=True))
        wb.close()
        if not raw:
            return 0
        headers = [str(h or "").strip().lower() for h in raw[0]]
        for r in raw[1:]:
            if not any(r):
                continue
            rows_data.append(
                {
                    headers[i]: str(r[i] if r[i] is not None else "").strip()
                    for i in range(len(headers))
                    if headers[i]
                }
            )
    return import_rows_into_db(rows_data, fallback_ward=fallback_ward)


def main(page: ft.Page):
    init_db()

    # Seed initial template rows (or bundled initial_register.csv) on first open
    with get_conn() as _c:
        existing_count = _c.execute("SELECT COUNT(*) AS c FROM patients").fetchone()["c"]
    if existing_count == 0:
        seed_csv = os.path.join(BASE_DIR, "initial_register.csv")
        if os.path.exists(seed_csv):
            import_spreadsheet_file(seed_csv, fallback_ward="All")
        else:
            hdrs = [h.strip().lower() for h in CSV_HEADERS]
            seed_dicts = [
                {hdrs[i]: row[i] for i in range(len(hdrs))}
                for row in SAMPLE_SEED_ROWS
            ]
            import_rows_into_db(seed_dicts, fallback_ward="All")

    auto_p, auto_f = run_auto_delete()

    page.title = APP_NAME
    page.padding = 0
    page.theme_mode = (
        ft.ThemeMode.DARK if get_setting("theme_mode", "light") == "dark" else ft.ThemeMode.LIGHT
    )

    state = {
        "active_ward": get_setting("active_ward", "All"),
        "search": "",
    }

    def notify(msg: str, error: bool = False):
        page.snack_bar = ft.SnackBar(
            content=ft.Text(msg, color=ft.Colors.WHITE),
            bgcolor=ft.Colors.RED_700 if error else ft.Colors.TEAL_700,
        )
        page.snack_bar.open = True
        page.update()

    def get_wards():
        with get_conn() as conn:
            db_wards = [r["name"] for r in conn.execute("SELECT name FROM wards ORDER BY id ASC").fetchall()]
        ordered = ["All"]
        for w in WARD_GROUPS[1:] + db_wards:
            if w not in ordered and w != "All":
                ordered.append(w)
        return ordered

    def get_custom_columns():
        with get_conn() as conn:
            return [r["col_name"] for r in conn.execute("SELECT col_name FROM custom_columns ORDER BY id ASC").fetchall()]

    def fetch_patients():
        query = "SELECT * FROM patients WHERE 1=1"
        params = []
        if state["active_ward"] != "All":
            query += " AND ward_name = ?"
            params.append(state["active_ward"])
        if state["search"].strip():
            s = f"%{state['search'].strip()}%"
            query += """
                AND (
                    patient_name LIKE ? OR bed_no LIKE ? OR mobile_no LIKE ?
                    OR patient_id LIKE ? OR diagnostic_keyword LIKE ? OR diagnosis LIKE ?
                    OR procedure_name LIKE ? OR unique_drug_rx LIKE ? OR study LIKE ?
                )
            """
            params.extend([s, s, s, s, s, s, s, s, s])
        query += " ORDER BY CAST(NULLIF(sl_no, '') AS INTEGER) ASC, id ASC"
        with get_conn() as conn:
            return conn.execute(query, params).fetchall()

    def update_field(pid: int, field: str, value: str):
        now_iso = datetime.datetime.now().isoformat(timespec="seconds")
        with get_conn() as conn:
            if field == "bed_no":
                new_ward = classify_ward_group(value)
                conn.execute(
                    "UPDATE patients SET bed_no = ?, ward_name = ?, updated_at = ? WHERE id = ?",
                    (value.strip(), new_ward, now_iso, pid),
                )
            else:
                conn.execute(
                    f"UPDATE patients SET {field} = ?, updated_at = ? WHERE id = ?",
                    (value.strip(), now_iso, pid),
                )
            conn.commit()

    def update_extra_field(pid: int, col_name: str, value: str):
        now_iso = datetime.datetime.now().isoformat(timespec="seconds")
        with get_conn() as conn:
            row = conn.execute("SELECT extra_json FROM patients WHERE id = ?", (pid,)).fetchone()
            try:
                extra = json.loads(row["extra_json"] or "{}") if row else {}
            except Exception:
                extra = {}
            extra[col_name] = value.strip()
            conn.execute(
                "UPDATE patients SET extra_json = ?, updated_at = ? WHERE id = ?",
                (json.dumps(extra), now_iso, pid),
            )
            conn.commit()

    def add_new_row():
        with get_conn() as conn:
            max_sl = conn.execute("SELECT MAX(CAST(NULLIF(sl_no, '') AS INTEGER)) AS m FROM patients").fetchone()["m"]
            next_sl = str((max_sl or 0) + 1)
            w_val = state["active_ward"] if state["active_ward"] != "All" else "OV"
            default_bed = "OV" if w_val == "OV" else ("B1" if w_val == "B1-B15" else ("P1" if w_val == "P1-P71" else ""))
            conn.execute(
                """
                INSERT INTO patients (ward_name, sl_no, bed_no, patient_name, status)
                VALUES (?, ?, ?, ?, ?)
                """,
                (w_val, next_sl, default_bed, "", "Admitted"),
            )
            conn.commit()
        refresh_table_only()
        notify(f"Added row #{next_sl}")

    def add_new_column_dialog():
        col_tf = ft.TextField(label="New Column Name (e.g., OT Notes, Hb%, Follow-up)", autofocus=True)

        def save_col(_):
            cname = col_tf.value.strip()
            if not cname:
                notify("Column name is required.", error=True)
                return
            with get_conn() as conn:
                conn.execute("INSERT OR IGNORE INTO custom_columns (col_name) VALUES (?)", (cname,))
                conn.commit()
            dlg.open = False
            refresh_all(silent=True)
            notify(f"Column '{cname}' added.")

        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text("Add Custom Column (+ Cell/Col)"),
            content=ft.Container(width=360, content=col_tf),
            actions=[
                ft.TextButton("Cancel", on_click=lambda _: setattr(dlg, "open", False) or page.update()),
                ft.FilledButton("Add Column", on_click=save_col),
            ],
        )
        page.show_dialog(dlg)

    async def attach_photo_to_row(pid: int):
        files = await ft.FilePicker().pick_files(
            allow_multiple=True,
            allowed_extensions=["jpg", "jpeg", "png", "webp"],
        )
        if not files:
            return
        added = 0
        with get_conn() as conn:
            row = conn.execute("SELECT photos_json FROM patients WHERE id = ?", (pid,)).fetchone()
            try:
                arr = json.loads(row["photos_json"] or "[]") if row else []
            except Exception:
                arr = []
            for f in files:
                if f.path:
                    stored = compress_and_store_image(f.path)
                    if stored:
                        arr.append(stored)
                        added += 1
            conn.execute("UPDATE patients SET photos_json = ? WHERE id = ?", (json.dumps(arr), pid))
            conn.commit()
        if added:
            refresh_table_only()
            notify(f"Attached {added} photo(s).")

    def open_row_photos_dialog(pid: int, patient_label: str):
        with get_conn() as conn:
            row = conn.execute("SELECT photos_json FROM patients WHERE id = ?", (pid,)).fetchone()
        photos = get_row_photos(row) if row else []

        grid = ft.Row(wrap=True, spacing=8, run_spacing=8, scroll=ft.ScrollMode.AUTO)

        def rebuild():
            grid.controls.clear()
            with get_conn() as c2:
                r2 = c2.execute("SELECT photos_json FROM patients WHERE id = ?", (pid,)).fetchone()
            cur_photos = get_row_photos(r2) if r2 else []
            if not cur_photos:
                grid.controls.append(ft.Text("No photos attached to this patient yet.", opacity=0.7))
            for p in cur_photos:
                b64 = make_thumb_b64(p, size=(220, 220))

                def del_one(_, target=p):
                    with get_conn() as c3:
                        r3 = c3.execute("SELECT photos_json FROM patients WHERE id = ?", (pid,)).fetchone()
                        arr = [x for x in get_row_photos(r3) if x != target]
                        c3.execute("UPDATE patients SET photos_json = ? WHERE id = ?", (json.dumps(arr), pid))
                        c3.commit()
                    if os.path.exists(target):
                        try:
                            os.remove(target)
                        except OSError:
                            pass
                    rebuild()
                    refresh_table_only()

                grid.controls.append(
                    ft.Container(
                        width=110,
                        height=130,
                        border_radius=8,
                        border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                        content=ft.Column(
                            spacing=2,
                            controls=[
                                ft.Image(src_base64=b64, width=110, height=96, fit=ft.BoxFit.COVER)
                                if b64
                                else ft.Container(width=110, height=96, bgcolor=ft.Colors.GREY_800),
                                ft.TextButton("Remove", on_click=del_one),
                            ],
                        ),
                    )
                )
            page.update()

        rebuild()
        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text(f"Photos • {patient_label}"),
            content=ft.Container(width=380, height=300, content=grid),
            actions=[
                ft.OutlinedButton(
                    "Add Photo",
                    icon=ft.Icons.ADD_A_PHOTO,
                    on_click=lambda _: page.run_task(attach_photo_to_row, pid),
                ),
                ft.TextButton("Close", on_click=lambda _: setattr(dlg, "open", False) or page.update()),
            ],
        )
        page.show_dialog(dlg)

    def get_export_dir() -> str:
        if os.path.exists("/storage/emulated/0/Download"):
            return "/storage/emulated/0/Download"
        dl = os.path.expanduser("~/Downloads")
        return dl if os.path.exists(dl) else DATA_DIR

    def export_template():
        out_path = os.path.join(get_export_dir(), "WardRegister_Template.xlsx")
        wb = Workbook()
        ws = wb.active
        ws.title = "Ward Register"
        ws.append(CSV_HEADERS)
        for r in SAMPLE_SEED_ROWS:
            ws.append(r)
        wb.save(out_path)
        notify(f"Template saved: {out_path}")

    def export_register(fmt: str = "xlsx"):
        rows = fetch_patients()
        custom_cols = get_custom_columns()
        headers = CSV_HEADERS + custom_cols
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        ward_slug = re.sub(r"[^A-Za-z0-9_-]+", "_", state["active_ward"])
        out_path = os.path.join(get_export_dir(), f"WardRegister_{ward_slug}_{stamp}.{fmt}")

        def row_vals(r):
            try:
                extra = json.loads(r["extra_json"] or "{}")
            except Exception:
                extra = {}
            base = [
                r["ward_name"],
                r["sl_no"],
                r["mobile_no"],
                r["bed_no"],
                r["patient_name"],
                r["age"],
                r["diagnostic_keyword"],
                r["procedure_name"],
                r["procedure_date"],
                r["study"],
                r["diagnosis"],
                r["presenting_complaints"],
                r["admit_date"],
                r["unique_drug_rx"],
                r["patient_id"],
            ]
            return base + [extra.get(c, "") for c in custom_cols]

        if fmt == "csv":
            with open(out_path, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow(headers)
                for r in rows:
                    w.writerow(row_vals(r))
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Ward Register"
            ws.append(headers)
            for r in rows:
                ws.append(row_vals(r))
            wb.save(out_path)

        notify(f"Exported {len(rows)} row(s) to {out_path}")

    async def import_file_async(allowed_exts: list):
        files = await ft.FilePicker().pick_files(
            allow_multiple=False,
            allowed_extensions=allowed_exts,
        )
        if not files or not files[0].path:
            return
        try:
            count = import_spreadsheet_file(files[0].path, fallback_ward=state["active_ward"])
            refresh_all(silent=True)
            notify(f"Imported {count} patient row(s).")
        except Exception as ex:
            notify(f"Import failed: {ex}", error=True)

    # Overflow Menu Dialogs
    def open_wards_dialog():
        new_ward_tf = ft.TextField(label="New Ward Name (e.g., Ward D)", expand=True)
        ward_list_col = ft.Column(spacing=6, scroll=ft.ScrollMode.AUTO, height=240)

        def rebuild():
            ward_list_col.controls.clear()
            with get_conn() as conn:
                wards = conn.execute("SELECT id, name FROM wards ORDER BY id ASC").fetchall()
                for w in wards:
                    w_name = w["name"]
                    cnt = conn.execute(
                        "SELECT COUNT(*) AS c FROM patients WHERE ward_name = ?", (w_name,)
                    ).fetchone()["c"]

                    def open_w(_, name=w_name):
                        state["active_ward"] = name
                        set_setting("active_ward", name)
                        dlg.open = False
                        refresh_all(silent=True)

                    def del_w(_, name=w_name):
                        with get_conn() as c2:
                            c2.execute("UPDATE patients SET ward_name = 'All' WHERE ward_name = ?", (name,))
                            c2.execute("DELETE FROM wards WHERE name = ?", (name,))
                            c2.commit()
                        if state["active_ward"] == name:
                            state["active_ward"] = "All"
                            set_setting("active_ward", "All")
                        rebuild()
                        refresh_all(silent=True)
                        notify(f"Removed ward '{name}'.")

                    ward_list_col.controls.append(
                        ft.Container(
                            padding=8,
                            border_radius=8,
                            bgcolor=ft.Colors.SURFACE_CONTAINER_HIGHEST,
                            content=ft.Row(
                                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                                controls=[
                                    ft.Column(
                                        spacing=2,
                                        controls=[
                                            ft.Text(w_name, weight=ft.FontWeight.BOLD),
                                            ft.Text(f"{cnt} patient(s)", size=12, opacity=0.75),
                                        ],
                                    ),
                                    ft.Row(
                                        spacing=4,
                                        controls=[
                                            ft.TextButton("Filter", on_click=open_w),
                                            ft.IconButton(
                                                icon=ft.Icons.DELETE_OUTLINE,
                                                icon_color=ft.Colors.RED_400,
                                                on_click=del_w,
                                            ),
                                        ],
                                    ),
                                ],
                            ),
                        )
                    )
            page.update()

        def add_w(_):
            name = new_ward_tf.value.strip()
            if not name:
                notify("Enter a ward name.", error=True)
                return
            with get_conn() as conn:
                conn.execute("INSERT OR IGNORE INTO wards (name) VALUES (?)", (name,))
                conn.commit()
            new_ward_tf.value = ""
            state["active_ward"] = name
            set_setting("active_ward", name)
            rebuild()
            refresh_all(silent=True)
            notify(f"Ward '{name}' added.")

        rebuild()
        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text("Manage Wards / Beds"),
            content=ft.Container(
                width=420,
                content=ft.Column(
                    tight=True,
                    controls=[
                        ft.Row([new_ward_tf, ft.FilledButton("Add", icon=ft.Icons.ADD, on_click=add_w)]),
                        ft.Divider(),
                        ward_list_col,
                    ],
                ),
            ),
            actions=[
                ft.TextButton("Close", on_click=lambda _: setattr(dlg, "open", False) or page.update()),
            ],
        )
        page.show_dialog(dlg)

    def open_media_gallery():
        selected_paths = set()
        tile_refs = {}
        swipe_state = {"mode": None, "last_idx": None}
        cols = 3
        tile_w = 112
        tile_h = 132

        def gather_media():
            with get_conn() as conn:
                if state["active_ward"] == "All":
                    rows = conn.execute("SELECT id, ward_name, bed_no, patient_name, photos_json FROM patients ORDER BY id DESC").fetchall()
                else:
                    rows = conn.execute(
                        "SELECT id, ward_name, bed_no, patient_name, photos_json FROM patients WHERE ward_name = ? ORDER BY id DESC",
                        (state["active_ward"],),
                    ).fetchall()
            items = []
            seen = set()
            for r in rows:
                for p in get_row_photos(r):
                    seen.add(os.path.abspath(p))
                    items.append(
                        {
                            "path": p,
                            "label": f"{r['bed_no'] or '-'} • {r['patient_name'] or 'Unnamed'}",
                            "size_kb": max(1, os.path.getsize(p) // 1024),
                        }
                    )
            if state["active_ward"] == "All" and os.path.exists(MEDIA_DIR):
                for fname in sorted(os.listdir(MEDIA_DIR), reverse=True):
                    fpath = os.path.join(MEDIA_DIR, fname)
                    if os.path.isfile(fpath) and os.path.abspath(fpath) not in seen:
                        items.append(
                            {
                                "path": fpath,
                                "label": "Unlinked Photo",
                                "size_kb": max(1, os.path.getsize(fpath) // 1024),
                            }
                        )
            return items

        media_items = gather_media()
        count_txt = ft.Text("0 selected • Swipe across photos to multi-select", size=12)
        grid = ft.GridView(
            runs_count=cols,
            max_extent=tile_w + 12,
            child_aspect_ratio=tile_w / tile_h,
            spacing=8,
            run_spacing=8,
            height=360,
        )

        def sync_tile_ui(path: str):
            is_sel = path in selected_paths
            ref = tile_refs.get(path)
            if ref:
                ref["container"].border = ft.Border.all(
                    3 if is_sel else 1,
                    ft.Colors.TEAL_400 if is_sel else ft.Colors.OUTLINE_VARIANT,
                )
                ref["check"].name = ft.Icons.CHECK_CIRCLE if is_sel else ft.Icons.RADIO_BUTTON_UNCHECKED
                ref["check"].color = ft.Colors.TEAL_400 if is_sel else ft.Colors.WHITE70
            count_txt.value = f"{len(selected_paths)} of {len(media_items)} selected • Swipe across photos to select"

        def apply_swipe_at(local_x: float, local_y: float):
            if not media_items:
                return
            col = int(local_x // (tile_w + 8))
            row = int(local_y // (tile_h + 8))
            if col < 0 or col >= cols or row < 0:
                return
            idx = row * cols + col
            if idx < 0 or idx >= len(media_items) or idx == swipe_state["last_idx"]:
                return
            swipe_state["last_idx"] = idx
            path = media_items[idx]["path"]
            if swipe_state["mode"] is None:
                swipe_state["mode"] = "remove" if path in selected_paths else "add"
            if swipe_state["mode"] == "add":
                selected_paths.add(path)
            else:
                selected_paths.discard(path)
            sync_tile_ui(path)
            page.update()

        def on_pan_start(e: ft.DragStartEvent):
            swipe_state["mode"] = None
            swipe_state["last_idx"] = None
            apply_swipe_at(e.local_x, e.local_y)

        def on_pan_update(e: ft.DragUpdateEvent):
            apply_swipe_at(e.local_x, e.local_y)

        def on_pan_end(e: ft.DragEndEvent):
            swipe_state["mode"] = None
            swipe_state["last_idx"] = None

        def toggle_tap(path: str):
            if path in selected_paths:
                selected_paths.discard(path)
            else:
                selected_paths.add(path)
            sync_tile_ui(path)
            page.update()

        def select_all(_):
            for it in media_items:
                selected_paths.add(it["path"])
                sync_tile_ui(it["path"])
            page.update()

        def clear_all(_):
            for p in list(selected_paths):
                selected_paths.discard(p)
                sync_tile_ui(p)
            page.update()

        def delete_selected(_):
            if not selected_paths:
                notify("No photos selected.", error=True)
                return
            deleted = 0
            with get_conn() as conn:
                for r in conn.execute("SELECT id, photos_json FROM patients").fetchall():
                    cur = get_row_photos(r)
                    kept = [p for p in cur if p not in selected_paths]
                    if len(kept) != len(cur):
                        conn.execute("UPDATE patients SET photos_json = ? WHERE id = ?", (json.dumps(kept), r["id"]))
                conn.commit()
            for p in list(selected_paths):
                if os.path.exists(p):
                    try:
                        os.remove(p)
                    except OSError:
                        pass
                deleted += 1
            dlg.open = False
            refresh_table_only()
            notify(f"Deleted {deleted} photo(s).")

        for item in media_items:
            p = item["path"]
            b64 = make_thumb_b64(p)
            chk = ft.Icon(ft.Icons.RADIO_BUTTON_UNCHECKED, size=20, color=ft.Colors.WHITE70)
            img_widget = (
                ft.Image(src_base64=b64, width=tile_w, height=86, fit=ft.BoxFit.COVER)
                if b64
                else ft.Container(width=tile_w, height=86, bgcolor=ft.Colors.GREY_800)
            )
            box = ft.Container(
                width=tile_w,
                height=tile_h,
                border_radius=8,
                clip_behavior=ft.ClipBehavior.ANTI_ALIAS,
                border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                on_click=lambda _, path=p: toggle_tap(path),
                content=ft.Column(
                    spacing=2,
                    controls=[
                        ft.Stack(controls=[img_widget, ft.Container(right=4, top=4, content=chk)]),
                        ft.Container(
                            padding=ft.Padding.symmetric(horizontal=4),
                            content=ft.Text(
                                f"{item['label']} ({item['size_kb']}KB)",
                                size=10,
                                max_lines=2,
                                overflow=ft.TextOverflow.ELLIPSIS,
                            ),
                        ),
                    ],
                ),
            )
            tile_refs[p] = {"container": box, "check": chk}
            grid.controls.append(box)

        gallery_body = (
            ft.GestureDetector(
                on_pan_start=on_pan_start,
                on_pan_update=on_pan_update,
                on_pan_end=on_pan_end,
                content=grid,
            )
            if media_items
            else ft.Container(
                height=180,
                alignment=ft.Alignment.CENTER,
                content=ft.Text("No clinical photos stored yet.", opacity=0.7),
            )
        )

        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text("Media Gallery"),
            content=ft.Container(
                width=380,
                content=ft.Column(
                    tight=True,
                    controls=[
                        count_txt,
                        ft.Row(
                            spacing=6,
                            controls=[
                                ft.TextButton("Select All", on_click=select_all),
                                ft.TextButton("Clear", on_click=clear_all),
                                ft.FilledButton(
                                    "Delete Selected",
                                    icon=ft.Icons.DELETE,
                                    bgcolor=ft.Colors.RED_700,
                                    color=ft.Colors.WHITE,
                                    on_click=delete_selected,
                                ),
                            ],
                        ),
                        gallery_body,
                    ],
                ),
            ),
            actions=[
                ft.TextButton("Close", on_click=lambda _: setattr(dlg, "open", False) or page.update()),
            ],
        )
        page.show_dialog(dlg)

    def open_settings_dialog():
        dark_sw = ft.Switch(label="Dark Mode", value=(page.theme_mode == ft.ThemeMode.DARK))
        auto_days_dd = ft.Dropdown(
            label="Auto-Delete Discharged Patients After",
            value=get_setting("auto_delete_days", "0"),
            options=[
                ft.dropdown.Option("0", "Off (Keep Forever)"),
                ft.dropdown.Option("7", "7 Days"),
                ft.dropdown.Option("14", "14 Days"),
                ft.dropdown.Option("30", "30 Days"),
                ft.dropdown.Option("90", "90 Days"),
            ],
        )
        orphan_sw = ft.Switch(
            label="Auto-Delete Orphaned / Unlinked Photos",
            value=(get_setting("auto_delete_orphans", "1") == "1"),
        )

        def run_cleanup_now(_):
            set_setting("auto_delete_days", auto_days_dd.value or "0")
            set_setting("auto_delete_orphans", "1" if orphan_sw.value else "0")
            rp, rf = run_auto_delete()
            refresh_table_only()
            notify(f"Auto-delete complete: {rp} patient(s), {rf} photo(s) removed.")

        def save_settings(_):
            set_setting("theme_mode", "dark" if dark_sw.value else "light")
            set_setting("auto_delete_days", auto_days_dd.value or "0")
            set_setting("auto_delete_orphans", "1" if orphan_sw.value else "0")
            page.theme_mode = ft.ThemeMode.DARK if dark_sw.value else ft.ThemeMode.LIGHT
            rp, rf = run_auto_delete()
            dlg.open = False
            refresh_all(silent=True)
            notify(f"Settings saved ({rp} expired record(s), {rf} orphan photo(s) cleaned).")

        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text("Settings & Auto-Delete"),
            content=ft.Container(
                width=380,
                content=ft.Column(
                    tight=True,
                    spacing=12,
                    controls=[
                        dark_sw,
                        ft.Divider(),
                        auto_days_dd,
                        orphan_sw,
                        ft.OutlinedButton(
                            "Run Auto-Delete Now",
                            icon=ft.Icons.AUTO_DELETE,
                            on_click=run_cleanup_now,
                        ),
                    ],
                ),
            ),
            actions=[
                ft.TextButton("Cancel", on_click=lambda _: setattr(dlg, "open", False) or page.update()),
                ft.FilledButton("Save", on_click=save_settings),
            ],
        )
        page.show_dialog(dlg)

    def open_legal_doc_dialog(doc_title, filename):
        base_dir = os.path.dirname(os.path.abspath(__file__))
        candidates = [
            os.path.join(base_dir, "assets", filename),
            os.path.join(base_dir, filename),
            os.path.join("assets", filename),
            filename,
        ]
        doc_text = f"{filename} not found."
        for path in candidates:
            if os.path.exists(path):
                try:
                    with open(path, "r", encoding="utf-8") as f:
                        doc_text = f.read()
                    break
                except Exception as ex:
                    doc_text = f"Unable to load {filename}: {ex}"
        legal_dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text(doc_title, weight=ft.FontWeight.BOLD),
            content=ft.Container(
                width=420,
                height=380,
                content=ft.Column(
                    scroll=ft.ScrollMode.AUTO,
                    controls=[
                        ft.Markdown(doc_text)
                        if filename.endswith(".md")
                        else ft.Text(doc_text, size=12, selectable=True)
                    ],
                ),
            ),
            actions=[ft.TextButton("Close", on_click=lambda _: page.pop_dialog())],
        )
        page.show_dialog(legal_dlg)

    def open_about_contact_dialog():
        async def copy_email(_):
            await ft.Clipboard().set(CONTACT_EMAIL)
            notify(f"Copied {CONTACT_EMAIL}")

        dlg = ft.AlertDialog(
            modal=True,
            title=ft.Text(f"About {APP_NAME}"),
            content=ft.Container(
                width=380,
                content=ft.Column(
                    tight=True,
                    spacing=10,
                    controls=[
                        ft.Text(f"{APP_NAME} v{APP_VERSION}", size=18, weight=ft.FontWeight.BOLD),
                        ft.Text(
                            "Spreadsheet-style clinical ward register with inline editing, 15 standard surgical register columns + custom columns, per-patient bedside photo attachments, swipe-select media gallery, Excel/CSV import & export, and automatic retention cleanup.",
                            size=13,
                        ),
                        ft.Divider(),
                        ft.Text("Contact Us", weight=ft.FontWeight.BOLD),
                        ft.Text(f"Developer Support: {CONTACT_EMAIL}", size=13),
                    ft.Divider(),
                    ft.Text("Legal & Open-Source License", weight=ft.FontWeight.BOLD),
                    ft.Row(
                        wrap=True,
                        spacing=8,
                        controls=[
                            ft.OutlinedButton("Terms & Conditions", icon=ft.Icons.DESCRIPTION_OUTLINED, on_click=lambda _: open_legal_doc_dialog("Terms and Conditions", "TERMS.md")),
                            ft.OutlinedButton("Privacy Policy", icon=ft.Icons.PRIVACY_TIP_OUTLINED, on_click=lambda _: open_legal_doc_dialog("Privacy Policy", "PRIVACY.md")),
                            ft.OutlinedButton("MIT License", icon=ft.Icons.GAVEL_OUTLINED, on_click=lambda _: open_legal_doc_dialog("MIT License", "LICENSE")),
                        ],
                    ),
                        ft.Row(
                            spacing=8,
                            controls=[
                                ft.FilledButton(
                                    "Email Us",
                                    icon=ft.Icons.EMAIL,
                                    on_click=lambda _: page.launch_url(
                                        f"mailto:{CONTACT_EMAIL}?subject=Ward%20Register%20Support"
                                    ),
                                ),
                                ft.OutlinedButton(
                                    "Copy Email",
                                    icon=ft.Icons.COPY,
                                    on_click=copy_email,
                                ),
                            ],
                        ),
                    ],
                ),
            ),
            actions=[
                ft.TextButton("Close", on_click=lambda _: setattr(dlg, "open", False) or page.update()),
            ],
        )
        page.show_dialog(dlg)

    # Top Toolbar (matching screenshot)
    def toggle_theme(_):
        is_dark = page.theme_mode == ft.ThemeMode.DARK
        page.theme_mode = ft.ThemeMode.LIGHT if is_dark else ft.ThemeMode.DARK
        set_setting("theme_mode", "light" if is_dark else "dark")
        page.update()

    top_action_bar = ft.Row(
        scroll=ft.ScrollMode.AUTO,
        spacing=6,
        controls=[
            ft.IconButton(icon=ft.Icons.INFO_OUTLINE, tooltip="About", on_click=lambda _: open_about_contact_dialog()),
            ft.IconButton(icon=ft.Icons.DARK_MODE_OUTLINED, tooltip="Toggle Theme", on_click=toggle_theme),
            ft.TextButton("Beds", icon=ft.Icons.BED_OUTLINED, on_click=lambda _: open_wards_dialog()),
            ft.TextButton("Excel Out", icon=ft.Icons.UPLOAD_OUTLINED, on_click=lambda _: export_register("xlsx")),
            ft.TextButton("Excel In", icon=ft.Icons.DOWNLOAD_OUTLINED, on_click=lambda _: page.run_task(import_file_async, ["xlsx"])),
            ft.TextButton("CSV Out", icon=ft.Icons.TABLE_ROWS_OUTLINED, on_click=lambda _: export_register("csv")),
            ft.TextButton("CSV In", icon=ft.Icons.FILE_UPLOAD_OUTLINED, on_click=lambda _: page.run_task(import_file_async, ["csv"])),
            ft.TextButton("+ Cell/Col", icon=ft.Icons.VIEW_COLUMN_OUTLINED, on_click=lambda _: add_new_column_dialog()),
            ft.FilledButton(
                "+ Row",
                icon=ft.Icons.ADD,
                bgcolor=ft.Colors.TEAL_700,
                color=ft.Colors.WHITE,
                on_click=lambda _: add_new_row(),
            ),
        ],
    )

    search_tf = ft.TextField(
        hint_text="Search bed, name, mobile, ID, diagnosis, drug...",
        prefix_icon=ft.Icons.SEARCH,
        dense=True,
        border_radius=12,
        on_change=lambda e: (state.update({"search": e.control.value}), refresh_table_only()),
    )

    ward_chips_row = ft.Row(scroll=ft.ScrollMode.AUTO, spacing=8)
    table_rows_col = ft.Column(spacing=0, scroll=ft.ScrollMode.AUTO, expand=True)

    def refresh_ward_chips():
        ward_chips_row.controls.clear()
        for w in get_wards():
            selected = state["active_ward"] == w

            def on_chip(_, target=w):
                state["active_ward"] = target
                set_setting("active_ward", target)
                refresh_all(silent=True)

            ward_chips_row.controls.append(
                ft.Chip(
                    label=ft.Text(w, weight=ft.FontWeight.W_600 if selected else ft.FontWeight.NORMAL),
                    selected=selected,
                    on_select=on_chip,
                )
            )

    def make_cell_input(pid: int, field: str, val: str, width: int, multiline: bool = False, extra_col: str = ""):
        def on_blur_or_submit(e):
            if extra_col:
                update_extra_field(pid, extra_col, e.control.value)
            else:
                update_field(pid, field, e.control.value)
                if field == "bed_no":
                    refresh_ward_chips()
                    page.update()

        return ft.Container(
            width=width,
            padding=ft.Padding.symmetric(horizontal=4, vertical=2),
            content=ft.TextField(
                value=val or "",
                dense=True,
                multiline=multiline,
                min_lines=1,
                max_lines=2 if multiline else 1,
                text_size=12,
                border_radius=8,
                content_padding=ft.Padding.symmetric(horizontal=8, vertical=6),
                on_submit=on_blur_or_submit,
                on_blur=on_blur_or_submit,
            ),
        )

    def refresh_table_only():
        rows = fetch_patients()
        custom_cols = get_custom_columns()
        table_rows_col.controls.clear()

        # Header Row
        header_cells = [
            ft.Container(width=64, padding=8, content=ft.Text("SL", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=115, padding=8, content=ft.Text("Bed", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=145, padding=8, content=ft.Text("Patient Name", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=75, padding=8, content=ft.Text("Age", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=155, padding=8, content=ft.Text("Keyword", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=165, padding=8, content=ft.Text("Mobile", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=110, padding=8, content=ft.Text("Patient ID", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=95, padding=8, content=ft.Text("Photos", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=148, padding=8, content=ft.Text("Status", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=220, padding=8, content=ft.Text("Diagnosis", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=220, padding=8, content=ft.Text("Procedure", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=120, padding=8, content=ft.Text("Proc. Date", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=120, padding=8, content=ft.Text("Admit Date", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=190, padding=8, content=ft.Text("Unique Drug (Rx)", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=150, padding=8, content=ft.Text("Complaints", weight=ft.FontWeight.BOLD, size=12)),
            ft.Container(width=120, padding=8, content=ft.Text("Study", weight=ft.FontWeight.BOLD, size=12)),
        ]
        for cc in custom_cols:
            header_cells.append(
                ft.Container(width=140, padding=8, content=ft.Text(cc, weight=ft.FontWeight.BOLD, size=12))
            )
        header_cells.append(
            ft.Container(width=60, padding=8, content=ft.Text("Del", weight=ft.FontWeight.BOLD, size=12))
        )

        table_rows_col.controls.append(
            ft.Container(
                bgcolor=ft.Colors.SURFACE_CONTAINER_HIGHEST,
                border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                content=ft.Row(spacing=0, controls=header_cells),
            )
        )

        if not rows:
            table_rows_col.controls.append(
                ft.Container(
                    padding=24,
                    content=ft.Text("No matching rows. Tap '+ Row' to add a patient or 'Excel In' / 'CSV In' to import.", opacity=0.7),
                )
            )
            page.update()
            return

        for r in rows:
            pid = r["id"]
            photos = get_row_photos(r)
            photo_count = len(photos)
            mobile_val = (r["mobile_no"] or "").strip()
            try:
                extra = json.loads(r["extra_json"] or "{}")
            except Exception:
                extra = {}

            def delete_row(_, target_id=pid):
                with get_conn() as conn:
                    r_del = conn.execute("SELECT photos_json FROM patients WHERE id = ?", (target_id,)).fetchone()
                    if r_del:
                        for p in get_row_photos(r_del):
                            if os.path.exists(p):
                                try:
                                    os.remove(p)
                                except OSError:
                                    pass
                    conn.execute("DELETE FROM patients WHERE id = ?", (target_id,))
                    conn.commit()
                refresh_table_only()
                notify("Row deleted.")

            status_dd = ft.Container(
                width=125,
                padding=ft.Padding.symmetric(horizontal=4, vertical=2),
                content=ft.Dropdown(
                    value=r["status"] if r["status"] in ("Admitted", "Pre-Op", "Post-Op", "Critical", "Discharged", "Expired") else "Admitted",
                    dense=True,
                    text_size=12,
                    border_radius=8,
                    options=[
                        ft.dropdown.Option("Admitted"),
                        ft.dropdown.Option("Pre-Op"),
                        ft.dropdown.Option("Post-Op"),
                        ft.dropdown.Option("Critical"),
                        ft.dropdown.Option("Discharged"),
                        ft.dropdown.Option("Expired"),
                    ],
                    on_select=lambda e, target_id=pid: update_field(target_id, "status", e.control.value),
                ),
            )

            mobile_cell = ft.Container(
                width=165,
                padding=ft.Padding.symmetric(horizontal=4, vertical=2),
                content=ft.Row(
                    spacing=2,
                    controls=[
                        ft.Container(
                            expand=True,
                            content=ft.TextField(
                                value=mobile_val,
                                dense=True,
                                text_size=12,
                                border_radius=8,
                                content_padding=ft.Padding.symmetric(horizontal=6, vertical=6),
                                on_submit=lambda e, target_id=pid: update_field(target_id, "mobile_no", e.control.value),
                                on_blur=lambda e, target_id=pid: update_field(target_id, "mobile_no", e.control.value),
                            ),
                        ),
                        ft.IconButton(
                            icon=ft.Icons.CALL,
                            icon_size=16,
                            icon_color=ft.Colors.TEAL_600 if mobile_val else ft.Colors.GREY_500,
                            tooltip="Call",
                            on_click=lambda _, ph=mobile_val: page.launch_url(f"tel:{ph}") if ph else None,
                        ),
                    ],
                ),
            )

            photos_cell = ft.Container(
                width=95,
                padding=ft.Padding.symmetric(horizontal=4, vertical=2),
                content=ft.Row(
                    spacing=0,
                    controls=[
                        ft.IconButton(
                            icon=ft.Icons.ADD_A_PHOTO_OUTLINED,
                            icon_size=17,
                            icon_color=ft.Colors.TEAL_600,
                            tooltip="Attach Photo",
                            on_click=lambda _, target_id=pid: page.run_task(attach_photo_to_row, target_id),
                        ),
                        ft.TextButton(
                            f"{photo_count}" if photo_count else "0",
                            on_click=lambda _, target_id=pid, pname=r["patient_name"]: open_row_photos_dialog(target_id, pname or "Patient"),
                        ),
                    ],
                ),
            )

            row_cells = [
                make_cell_input(pid, "sl_no", r["sl_no"], 64),
                make_cell_input(pid, "bed_no", r["bed_no"], 115),
                make_cell_input(pid, "patient_name", r["patient_name"], 145),
                make_cell_input(pid, "age", r["age"], 75),
                make_cell_input(pid, "diagnostic_keyword", r["diagnostic_keyword"], 155, multiline=True),
                mobile_cell,
                make_cell_input(pid, "patient_id", r["patient_id"], 110),
                photos_cell,
                status_dd,
                make_cell_input(pid, "diagnosis", r["diagnosis"], 220, multiline=True),
                make_cell_input(pid, "procedure_name", r["procedure_name"], 220, multiline=True),
                make_cell_input(pid, "procedure_date", r["procedure_date"], 120),
                make_cell_input(pid, "admit_date", r["admit_date"], 120),
                make_cell_input(pid, "unique_drug_rx", r["unique_drug_rx"], 190, multiline=True),
                make_cell_input(pid, "presenting_complaints", r["presenting_complaints"], 150, multiline=True),
                make_cell_input(pid, "study", r["study"], 120),
            ]
            for cc in custom_cols:
                row_cells.append(make_cell_input(pid, "", extra.get(cc, ""), 140, extra_col=cc))

            row_cells.append(
                ft.Container(
                    width=60,
                    alignment=ft.Alignment.CENTER,
                    content=ft.IconButton(
                        icon=ft.Icons.DELETE_OUTLINE,
                        icon_size=18,
                        icon_color=ft.Colors.RED_400,
                        tooltip="Delete Row",
                        on_click=delete_row,
                    ),
                )
            )

            table_rows_col.controls.append(
                ft.Container(
                    border=ft.Border.only(bottom=ft.BorderSide(1, ft.Colors.OUTLINE_VARIANT)),
                    content=ft.Row(spacing=0, controls=row_cells),
                )
            )

        page.update()

    def refresh_all(silent: bool = False):
        refresh_ward_chips()
        refresh_table_only()
        if not silent:
            notify("Ward Register refreshed.")

    # Full Overflow Menu (⋮)
    main_menu = ft.PopupMenuButton(
        icon=ft.Icons.MORE_VERT,
        tooltip="Menu",
        items=[
            ft.PopupMenuItem(
                content="Refresh",
                icon=ft.Icons.REFRESH,
                on_click=lambda _: refresh_all(silent=False),
            ),
            ft.PopupMenuItem(
                content="Add New Ward",
                icon=ft.Icons.ADD_BUSINESS,
                on_click=lambda _: open_wards_dialog(),
            ),
            ft.PopupMenuItem(
                content="Media Gallery",
                icon=ft.Icons.PHOTO_LIBRARY,
                on_click=lambda _: open_media_gallery(),
            ),
            ft.PopupMenuItem(
                content="Auto Delete & Settings",
                icon=ft.Icons.SETTINGS,
                on_click=lambda _: open_settings_dialog(),
            ),
            ft.PopupMenuItem(),
            ft.PopupMenuItem(
                content="Download Template (.xlsx)",
                icon=ft.Icons.DESCRIPTION,
                on_click=lambda _: export_template(),
            ),
            ft.PopupMenuItem(
                content="Import Excel (.xlsx)",
                icon=ft.Icons.UPLOAD_FILE,
                on_click=lambda _: page.run_task(import_file_async, ["xlsx"]),
            ),
            ft.PopupMenuItem(
                content="Import CSV (.csv)",
                icon=ft.Icons.UPLOAD_FILE,
                on_click=lambda _: page.run_task(import_file_async, ["csv"]),
            ),
            ft.PopupMenuItem(
                content="Export Excel (.xlsx)",
                icon=ft.Icons.TABLE_VIEW,
                on_click=lambda _: export_register("xlsx"),
            ),
            ft.PopupMenuItem(
                content="Export CSV (.csv)",
                icon=ft.Icons.DOWNLOAD,
                on_click=lambda _: export_register("csv"),
            ),
            ft.PopupMenuItem(),
            ft.PopupMenuItem(
                content="About",
                icon=ft.Icons.INFO_OUTLINE,
                on_click=lambda _: open_about_contact_dialog(),
            ),
            ft.PopupMenuItem(
                content="Contact Us",
                icon=ft.Icons.CONTACT_MAIL,
                on_click=lambda _: open_about_contact_dialog(),
            ),
        ],
    )

    page.appbar = ft.AppBar(
        leading=ft.Icon(ft.Icons.GRID_ON, color=ft.Colors.PINK_600),
        title=ft.Text(APP_NAME, weight=ft.FontWeight.BOLD),
        actions=[main_menu],
    )

    horizontal_sheet = ft.Row(
        scroll=ft.ScrollMode.AUTO,
        expand=True,
        controls=[table_rows_col],
    )

    page.add(
        ft.Container(
            padding=10,
            expand=True,
            content=ft.Column(
                expand=True,
                spacing=8,
                controls=[
                    top_action_bar,
                    search_tf,
                    ward_chips_row,
                    ft.Container(
                        expand=True,
                        border_radius=10,
                        border=ft.Border.all(1, ft.Colors.OUTLINE_VARIANT),
                        content=horizontal_sheet,
                    ),
                ],
            ),
        )
    )

    refresh_all(silent=True)
    if auto_p or auto_f:
        notify(f"Auto-delete cleaned {auto_p} expired record(s) and {auto_f} orphan photo(s).")


ft.run(main)



