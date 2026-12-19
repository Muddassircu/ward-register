import json
import os
import shutil
import sqlite3
from datetime import datetime
import flet as ft

BASE_DIR = os.getenv("FLET_APP_STORAGE_DATA", ".")
DB_FILE = os.path.join(BASE_DIR, "ward_register.db")
PHOTOS_DIR = os.path.join(BASE_DIR, "ward_photos")
os.makedirs(PHOTOS_DIR, exist_ok=True)

BED_OPTIONS = ["B1", "B2", "B3", "B4", "OV", "V", "P1", "P2", "P3", "P4", "P5", "P6"]
STATUS_OPTIONS = ["Pre-op", "Post-op", "Conservative", "Workup", "Discharge"]

# Pastel Material 3 Palette
PASTEL_MINT_BG = "#ECFDF5"
PASTEL_LAVENDER_HEADER = "#EDE9FE"
PASTEL_ROSE_ACCENT = "#FFE4E6"
PASTEL_SKY_CHIP = "#E0F2FE"
PASTEL_TEAL_SEED = "#5EEAD4"

def init_db():
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS patients (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sl TEXT, bed TEXT, name TEXT, keyword TEXT, proc TEXT,
            proc_date TEXT, study TEXT, diagnosis TEXT, adm_date TEXT,
            drug TEXT, mobile TEXT, pid TEXT, photos TEXT, extra_json TEXT
        )
    """)
    c.execute("CREATE TABLE IF NOT EXISTS custom_cols (col_key TEXT PRIMARY KEY, col_label TEXT)")
    # Migrate older table if extra_json column is missing
    cols = [r[1] for r in c.execute("PRAGMA table_info(patients)").fetchall()]
    if "extra_json" not in cols:
        c.execute("ALTER TABLE patients ADD COLUMN extra_json TEXT DEFAULT '{}'")

    c.execute("SELECT COUNT(*) FROM patients")
    if c.fetchone()[0] == 0:
        c.executemany("""
            INSERT INTO patients (sl, bed, name, keyword, proc, proc_date, study, diagnosis, adm_date, drug, mobile, pid, photos, extra_json)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, [
            ("1", "OV", "mina", "ca GB", "", "", "Workup", "ca GB e dm", "", "", "", "", "", "{}"),
            ("2", "B4", "nila", "ca colon", "gut restoration", "", "Post-op", "gut restoration f recurrent adenocarcinoma colon", "", "", "", "", "", "{}"),
        ])
    conn.commit()
    conn.close()

def main(page: ft.Page):
    page.title = "Ward Register"
    page.theme_mode = ft.ThemeMode.LIGHT
    page.theme = ft.Theme(color_scheme_seed=PASTEL_TEAL_SEED, use_material3=True)
    page.dark_theme = ft.Theme(color_scheme_seed="#C4B5FD", use_material3=True)
    page.bgcolor = PASTEL_MINT_BG
    page.padding = 10
    page.scroll = ft.ScrollMode.AUTO

    init_db()
    current_filter = {"bed": "ALL"}

    def get_conn():
        return sqlite3.connect(DB_FILE)

    def get_custom_cols():
        conn = get_conn()
        res = conn.execute("SELECT col_key, col_label FROM custom_cols ORDER BY rowid ASC").fetchall()
        conn.close()
        return res

    def open_about_dialog(e):
        dlg = ft.AlertDialog(
            shape=ft.RoundedRectangleBorder(radius=18),
            title=ft.Row([
                ft.Icon(ft.Icons.LOCAL_HOSPITAL_ROUNDED, color="#7C3AED"),
                ft.Text("About Ward Register", weight=ft.FontWeight.BOLD),
            ]),
            content=ft.Column([
                ft.Container(
                    bgcolor=PASTEL_LAVENDER_HEADER if page.theme_mode == ft.ThemeMode.LIGHT else "#2E1065",
                    padding=12,
                    border_radius=12,
                    content=ft.Column([
                        ft.Text("Dr. Muddassir Hossain", size=16, weight=ft.FontWeight.BOLD),
                        ft.Text("Surgery Ward • Muddassir Ltd", size=13),
                        ft.Text("Dhaka, Bangladesh", size=13),
                        ft.Text("Contact: muddassircu@gmail.com", size=12, italic=True),
                    ], spacing=4),
                ),
                ft.Text(
                    "Offline Material 3 Ward Register built for rapid bedside rounds, clinical photo documentation, and dynamic Excel-style cell & column entry.",
                    size=12,
                ),
            ], tight=True, width=320, spacing=10),
            actions=[
                ft.FilledButton("Close", on_click=lambda ev: page.pop_dialog()),
            ],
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
    about_btn = ft.IconButton(icon=ft.Icons.INFO_OUTLINE_ROUNDED, tooltip="About Developer", on_click=open_about_dialog)

    def update_field(row_id, col, value):
        conn = get_conn()
        conn.execute(f"UPDATE patients SET {col} = ? WHERE id = ?", ((value or "").strip(), row_id))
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
        row = conn.execute("SELECT photos FROM patients WHERE id = ?", (row_id,)).fetchone()
        if row and row[0]:
            for p in row[0].split("|"):
                if p and os.path.exists(p):
                    try: os.remove(p)
                    except OSError: pass
        conn.execute("DELETE FROM patients WHERE id = ?", (row_id,))
        conn.commit()
        conn.close()
        refresh_grid()

    def add_row(e):
        conn = get_conn()
        next_sl = str(conn.execute("SELECT COUNT(*) FROM patients").fetchone()[0] + 1)
        conn.execute(
            "INSERT INTO patients (sl, bed, name, keyword, proc, proc_date, study, diagnosis, adm_date, drug, mobile, pid, photos, extra_json) VALUES (?, 'B1', '', '', '', '', 'Workup', '', '', '', '', '', '', '{}')",
            (next_sl,),
        )
        conn.commit()
        conn.close()
        refresh_grid()

    file_picker = ft.FilePicker()

    async def trigger_photo_add(row_id):
        files = await file_picker.pick_files(allow_multiple=True, file_type=ft.FilePickerFileType.IMAGE)
        if not files:
            return
        conn = get_conn()
        existing = conn.execute("SELECT photos FROM patients WHERE id = ?", (row_id,)).fetchone()[0] or ""
        photo_list = [p for p in existing.split("|") if p]
        for f in files:
            if f.path:
                ext = os.path.splitext(f.name)[1] or ".jpg"
                dest = os.path.join(PHOTOS_DIR, f"pt_{row_id}_{datetime.now().strftime('%Y%m%d%H%M%S%f')}{ext}")
                shutil.copy(f.path, dest)
                photo_list.append(dest)
        conn.execute("UPDATE patients SET photos = ? WHERE id = ?", ("|".join(photo_list), row_id))
        conn.commit()
        conn.close()
        refresh_grid()

    def open_photo_viewer(row_id, photo_path):
        def remove_single_photo(e):
            conn = get_conn()
            existing = conn.execute("SELECT photos FROM patients WHERE id = ?", (row_id,)).fetchone()[0] or ""
            updated = [p for p in existing.split("|") if p and p != photo_path]
            conn.execute("UPDATE patients SET photos = ? WHERE id = ?", ("|".join(updated), row_id))
            conn.commit()
            conn.close()
            if os.path.exists(photo_path):
                try: os.remove(photo_path)
                except OSError: pass
            page.pop_dialog()
            refresh_grid()

        dlg = ft.AlertDialog(
            shape=ft.RoundedRectangleBorder(radius=18),
            title=ft.Text("Patient Clinical Photo", weight=ft.FontWeight.BOLD),
            content=ft.Image(src=photo_path, width=320, height=380, fit=ft.ImageFit.CONTAIN, border_radius=12),
            actions=[
                ft.TextButton("Delete Photo", style=ft.ButtonStyle(color=ft.Colors.RED), on_click=remove_single_photo),
                ft.FilledButton("Close", on_click=lambda e: page.pop_dialog()),
            ],
        )
        page.show_dialog(dlg)

    def make_cell(row_id, col_name, val, width=115, is_extra=False):
        return ft.TextField(
            value=val or "",
            width=width,
            text_size=13,
            border_radius=10,
            content_padding=ft.Padding.symmetric(horizontal=8, vertical=6),
            border_color="#CBD5E1",
            focused_border_color="#7C3AED",
            multiline=True,
            min_lines=1,
            max_lines=3,
            on_blur=lambda e: update_extra_field(row_id, col_name, e.control.value) if is_extra else update_field(row_id, col_name, e.control.value),
        )

    def make_dropdown(row_id, col_name, val, choices, width=98):
        opts = list(choices)
        if val and val not in opts:
            opts.insert(0, val)
        return ft.Dropdown(
            value=val if val in opts else None,
            width=width,
            text_size=13,
            border_radius=10,
            content_padding=ft.Padding.symmetric(horizontal=8, vertical=4),
            options=[ft.dropdown.Option(o) for o in opts],
            on_select=lambda e: update_field(row_id, col_name, e.control.value),
        )

    search_box = ft.TextField(
        hint_text="Search bed, name, diagnosis, drug...",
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
        columns=[],
        rows=[],
    )

    def refresh_grid():
        q = (search_box.value or "").lower().strip()
        f_bed = current_filter["bed"]
        custom_cols = get_custom_cols()

        base_headers = ["SL", "Bed", "Patient Name", "Photos", "Status", "Keyword", "Procedure", "Proc Date", "Diagnosis", "Unique Drug Rx", "Mobile"]
        table.columns = (
            [ft.DataColumn(ft.Text(h, weight=ft.FontWeight.BOLD)) for h in base_headers]
            + [ft.DataColumn(ft.Text(lbl, weight=ft.FontWeight.BOLD, color="#6D28D9")) for _, lbl in custom_cols]
            + [ft.DataColumn(ft.Text("Del", weight=ft.FontWeight.BOLD))]
        )

        conn = get_conn()
        records = conn.execute("SELECT * FROM patients ORDER BY id ASC").fetchall()
        conn.close()

        table.rows.clear()
        for r in records:
            row_id, sl, bed, name, keyword, proc, proc_date, study, diagnosis, adm_date, drug, mobile, pid, photos, extra_raw = r
            b_up = (bed or "").strip().upper()
            if f_bed == "B" and not b_up.startswith("B"): continue
            if f_bed == "OV" and b_up != "OV": continue
            if f_bed == "V" and b_up != "V": continue
            if f_bed == "P" and not b_up.startswith("P"): continue

            try:
                extra_data = json.loads(extra_raw or "{}")
            except Exception:
                extra_data = {}

            if q and not any(q in str(x or "").lower() for x in list(r[1:13]) + list(extra_data.values())):
                continue

            photo_controls = []
            for p_path in [p for p in (photos or "").split("|") if p]:
                if os.path.exists(p_path):
                    photo_controls.append(
                        ft.GestureDetector(
                            on_tap=lambda e, rid=row_id, pp=p_path: open_photo_viewer(rid, pp),
                            content=ft.Image(src=p_path, width=36, height=36, fit=ft.ImageFit.COVER, border_radius=8),
                        )
                    )
            photo_controls.append(
                ft.IconButton(
                    icon=ft.Icons.ADD_A_PHOTO_ROUNDED,
                    icon_size=18,
                    icon_color="#7C3AED",
                    tooltip="Add Photo",
                    on_click=lambda e, rid=row_id: page.run_task(trigger_photo_add, rid),
                )
            )

            row_cells = [
                ft.DataCell(make_cell(row_id, "sl", sl, 52)),
                ft.DataCell(make_dropdown(row_id, "bed", bed, BED_OPTIONS, 88)),
                ft.DataCell(make_cell(row_id, "name", name, 125)),
                ft.DataCell(ft.Row(photo_controls, spacing=4)),
                ft.DataCell(make_dropdown(row_id, "study", study, STATUS_OPTIONS, 125)),
                ft.DataCell(make_cell(row_id, "keyword", keyword, 130)),
                ft.DataCell(make_cell(row_id, "proc", proc, 170)),
                ft.DataCell(make_cell(row_id, "proc_date", proc_date, 105)),
                ft.DataCell(make_cell(row_id, "diagnosis", diagnosis, 210)),
                ft.DataCell(make_cell(row_id, "drug", drug, 170)),
                ft.DataCell(make_cell(row_id, "mobile", mobile, 115)),
            ]
            for c_key, _ in custom_cols:
                row_cells.append(ft.DataCell(make_cell(row_id, c_key, extra_data.get(c_key, ""), 120, is_extra=True)))

            row_cells.append(
                ft.DataCell(ft.IconButton(icon=ft.Icons.DELETE_OUTLINE_ROUNDED, icon_color="#E11D48", on_click=lambda e, rid=row_id: delete_row(rid)))
            )
            table.rows.append(ft.DataRow(cells=row_cells))
        page.update()

    def set_bed_filter(val):
        current_filter["bed"] = val
        refresh_grid()

    top_card = ft.Container(
        bgcolor=PASTEL_ROSE_ACCENT if page.theme_mode == ft.ThemeMode.LIGHT else "#1E1B2E",
        padding=10,
        border_radius=16,
        content=ft.Column([
            ft.Row([
                ft.Row([
                    ft.Icon(ft.Icons.GRID_ON_ROUNDED, color="#7C3AED"),
                    ft.Text("Ward Register", size=18, weight=ft.FontWeight.BOLD),
                ], spacing=6),
                ft.Row([
                    about_btn,
                    theme_btn,
                    ft.FilledTonalButton("+ Cell/Col", icon=ft.Icons.VIEW_COLUMN_ROUNDED, on_click=open_add_column_dialog),
                    ft.FilledButton("+ Row", icon=ft.Icons.ADD_ROUNDED, on_click=add_row),
                ], spacing=4),
            ], alignment=ft.MainAxisAlignment.SPACE_BETWEEN, wrap=True),
            ft.Row([search_box]),
            ft.Row([
                ft.FilledTonalButton("All", on_click=lambda e: set_bed_filter("ALL")),
                ft.FilledTonalButton("B1–B4", on_click=lambda e: set_bed_filter("B")),
                ft.FilledTonalButton("OV", on_click=lambda e: set_bed_filter("OV")),
                ft.FilledTonalButton("V", on_click=lambda e: set_bed_filter("V")),
                ft.FilledTonalButton("P1–P6", on_click=lambda e: set_bed_filter("P")),
            ], scroll=ft.ScrollMode.AUTO),
        ], spacing=8),
    )

    page.add(
        top_card,
        ft.Row([table], scroll=ft.ScrollMode.ALWAYS),
    )
    refresh_grid()

ft.run(main)
