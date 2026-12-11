"""Flet desktop application for syncing and viewing m_data_shreeji.MDB via SQLite."""

from __future__ import annotations

import asyncio
import sys
from pathlib import Path

import flet as ft

from db import PARTYNO_FILTER_TABLES, DatabaseReader
from mdb_sync import DEFAULT_TABLES, sync_mdb_to_sqlite
from report_service import export_sample_report_excel, get_gst_percentage, query_sample_report
from ui_grid import COL_WIDTH, build_grid_controls

BASE_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)


def _find_mdb_path() -> Path:
    preferred = BASE_DIR / "m_data_shreeji.MDB"
    if preferred.exists():
        return preferred
    matches = sorted(BASE_DIR.glob("*.mdb"))
    if matches:
        return matches[0]
    return preferred


DEFAULT_MDB = _find_mdb_path()
DEFAULT_DB = DEFAULT_MDB.with_suffix(".db")
DEFAULT_PASSWORD = "mannkd"


def main(page: ft.Page) -> None:
    page.title = "Shreeji MDB -> SQLite Explorer"
    page.window.width = 1280
    page.window.height = 820
    page.window.min_width = 640
    page.window.min_height = 480
    page.theme_mode = ft.ThemeMode.LIGHT
    page.theme = ft.Theme(color_scheme_seed=ft.Colors.INDIGO)
    page.padding = 0

    reader = DatabaseReader(DEFAULT_DB)

    REPORT_NAME = "Joyalukas Packing List"

    state = {
        "sidebar_tab": "tables",  # "tables" or "reports"
        "view_mode": "table",  # "table" or "sample_report"
        "tables": [],
        "selected_table": None,
        "table_filter": "",
        "partyno_filter": "",
        "report_billno": "",
        "report_rate_mode": "without_gst",
        "report_gold_rate_with_gst": 0.0,
        "report_gold_rate_without_gst": 11850.52,
        "report_mc_92_rate": 10902.4784,
        "page_size": 25,
        "page_index": 0,
        "total_rows": 0,
        "columns": [],
        "rows": [],
        "syncing": False,
        "mdb_password": DEFAULT_PASSWORD,
        "sidebar_open": True,
    }

    # --- Controls ---
    menu_toggle_btn = ft.IconButton(icon=ft.Icons.MENU_OPEN, tooltip="Hide menu", icon_size=20)
    open_menu_btn = ft.IconButton(icon=ft.Icons.MENU, tooltip="Show menu", icon_size=20, visible=False)
    sync_progress_bar = ft.ProgressBar(visible=False, height=4, color=ft.Colors.INDIGO)
    sync_status_text = ft.Text("", size=12, color=ft.Colors.INDIGO, visible=False)

    table_search_field = ft.TextField(
        hint_text="Filter tables...",
        prefix_icon=ft.Icons.SEARCH,
        dense=True,
        expand=True,
        text_size=13,
        content_padding=ft.Padding.symmetric(horizontal=10, vertical=8),
    )
    table_list_view = ft.ListView(expand=True, spacing=2, padding=ft.Padding.symmetric(horizontal=6, vertical=4))

    selected_title = ft.Text("Select a table", size=18, weight=ft.FontWeight.BOLD)
    FIELD_PAD = ft.Padding.symmetric(horizontal=10, vertical=10)
    FIELD_HEIGHT = 46
    LABEL_STYLE = ft.TextStyle(size=12)
    FIELD_BORDER = {
        ft.ControlState.DEFAULT: ft.OutlineInputBorder(
            border_radius=8,
            side=ft.BorderSide(1, ft.Colors.GREY_400),
        ),
        ft.ControlState.FOCUSED: ft.OutlineInputBorder(
            border_radius=8,
            side=ft.BorderSide(1.5, ft.Colors.INDIGO),
        ),
    }
    CHK_CONSTRAINTS = ft.BoxConstraints(max_height=28, max_width=32)
    PLAIN_SUFFIX = ft.Container(width=0, height=28)
    PLAIN_CONSTRAINTS = ft.BoxConstraints(max_height=28, max_width=2)

    partyno_field = ft.TextField(
        label="Party No",
        hint_text="Filter by partyno...",
        prefix_icon=ft.Icons.PERSON_SEARCH,
        dense=True,
        height=FIELD_HEIGHT,
        width=180,
        text_size=12.5,
        label_style=LABEL_STYLE,
        border=FIELD_BORDER,
        suffix_icon=PLAIN_SUFFIX,
        suffix_icon_size_constraints=PLAIN_CONSTRAINTS,
        content_padding=FIELD_PAD,
    )
    report_billno_field = ft.TextField(
        label="Bill No",
        hint_text="e.g. 691",
        dense=True,
        height=FIELD_HEIGHT,
        width=120,
        text_size=12.5,
        label_style=LABEL_STYLE,
        border=FIELD_BORDER,
        suffix_icon=PLAIN_SUFFIX,
        suffix_icon_size_constraints=PLAIN_CONSTRAINTS,
        content_padding=FIELD_PAD,
    )
    report_without_gst_chk = ft.Checkbox(
        value=True,
        scale=0.85,
        tooltip="Use Gold Rate (Without GST) for calculations",
    )
    report_with_gst_chk = ft.Checkbox(
        value=False,
        scale=0.85,
        tooltip="Use Gold Rate (With GST) for calculations",
    )
    report_gold_with_gst_field = ft.TextField(
        label="Gold Rate (With GST)",
        value="",
        dense=True,
        height=FIELD_HEIGHT,
        width=185,
        text_size=12.5,
        label_style=LABEL_STYLE,
        border=FIELD_BORDER,
        suffix_icon=report_with_gst_chk,
        suffix_icon_size_constraints=CHK_CONSTRAINTS,
        content_padding=FIELD_PAD,
    )
    report_gold_without_gst_field = ft.TextField(
        label="Gold Rate (Without GST)",
        value="11850.52",
        dense=True,
        height=FIELD_HEIGHT,
        width=195,
        text_size=12.5,
        label_style=LABEL_STYLE,
        border=FIELD_BORDER,
        suffix_icon=report_without_gst_chk,
        suffix_icon_size_constraints=CHK_CONSTRAINTS,
        content_padding=FIELD_PAD,
    )
    report_mc_92_field = ft.TextField(
        label="92% MC",
        value="10902.4784",
        dense=True,
        height=FIELD_HEIGHT,
        width=130,
        text_size=12.5,
        label_style=LABEL_STYLE,
        border=FIELD_BORDER,
        suffix_icon=PLAIN_SUFFIX,
        suffix_icon_size_constraints=PLAIN_CONSTRAINTS,
        content_padding=FIELD_PAD,
    )
    report_customer_box = ft.TextField(
        label="Customer",
        value="",
        read_only=True,
        dense=True,
        height=FIELD_HEIGHT,
        width=130,
        text_size=12.5,
        label_style=LABEL_STYLE,
        border=FIELD_BORDER,
        suffix_icon=PLAIN_SUFFIX,
        suffix_icon_size_constraints=PLAIN_CONSTRAINTS,
        content_padding=FIELD_PAD,
    )
    filter_controls_row = ft.Row(
        [],
        spacing=10,
        run_spacing=10,
        wrap=True,
        expand=True,
        vertical_alignment=ft.CrossAxisAlignment.CENTER,
    )
    export_excel_btn = ft.OutlinedButton(
        "Export Excel",
        icon=ft.Icons.FILE_DOWNLOAD,
        height=FIELD_HEIGHT,
        style=ft.ButtonStyle(shape=ft.RoundedRectangleBorder(radius=8)),
        visible=False,
        disabled=True,
    )
    file_picker = ft.FilePicker()
    page.services.append(file_picker)

    header_row = ft.Row(controls=[], spacing=12)
    grid_list_view = ft.ListView(expand=True, spacing=0, item_extent=34)

    table_loader_text = ft.Text("Loading...", size=13, color=ft.Colors.GREY_700)
    table_loader = ft.Container(
        content=ft.Column(
            [
                ft.ProgressRing(width=36, height=36, stroke_width=3, color=ft.Colors.INDIGO),
                table_loader_text,
            ],
            horizontal_alignment=ft.CrossAxisAlignment.CENTER,
            alignment=ft.MainAxisAlignment.CENTER,
            spacing=10,
        ),
        alignment=ft.Alignment.CENTER,
        expand=True,
        visible=False,
    )
    page_info_text = ft.Text("Page 0 of 0", size=13)
    page_size_dropdown = ft.Dropdown(
        width=90,
        dense=True,
        text_size=13,
        value="25",
        options=[
            ft.dropdown.Option("25"),
            ft.dropdown.Option("50"),
            ft.dropdown.Option("100"),
            ft.dropdown.Option("250"),
        ],
    )
    first_btn = ft.IconButton(ft.Icons.FIRST_PAGE, tooltip="First page")
    prev_btn = ft.IconButton(ft.Icons.CHEVRON_LEFT, tooltip="Previous page")
    next_btn = ft.IconButton(ft.Icons.CHEVRON_RIGHT, tooltip="Next page")
    last_btn = ft.IconButton(ft.Icons.LAST_PAGE, tooltip="Last page")

    header_bar = ft.Container(
        content=header_row,
        bgcolor=ft.Colors.INDIGO_50,
        padding=ft.Padding.symmetric(horizontal=10, vertical=10),
        border=ft.Border.only(bottom=ft.BorderSide(1, ft.Colors.INDIGO_200)),
    )
    grid_column = ft.Column([header_bar, grid_list_view], spacing=0, expand=True)
    table_scroll_container = ft.Container(
        content=ft.Row([grid_column], scroll=ft.ScrollMode.AUTO, expand=True),
        expand=True,
        margin=ft.Margin.only(top=8),
        border=ft.Border.all(1, ft.Colors.GREY_300),
        border_radius=6,
    )

    sync_btn = ft.FilledButton(
        "Sync",
        icon=ft.Icons.SYNC,
        tooltip="Sync new/updated data from MS Access (.MDB) into SQLite",
        expand=True,
        height=40,
        style=ft.ButtonStyle(
            shape=ft.RoundedRectangleBorder(radius=8),
            padding=ft.Padding.symmetric(horizontal=14, vertical=10),
        ),
    )
    sync_settings_btn = ft.IconButton(icon=ft.Icons.KEY, tooltip="Configure MDB password")

    def notify(msg: str, is_error: bool = False) -> None:
        page.show_dialog(
            ft.SnackBar(
                content=ft.Text(msg, color=ft.Colors.WHITE),
                bgcolor=ft.Colors.RED_700 if is_error else ft.Colors.GREEN_700,
            )
        )

    def _update_pagination(total: int, limit: int) -> None:
        total_pages = max(1, (total + limit - 1) // limit)
        cur_page = state["page_index"] + 1 if total > 0 else 0
        page_info_text.value = f"Page {cur_page} of {total_pages if total > 0 else 0}"
        first_btn.disabled = prev_btn.disabled = state["page_index"] <= 0
        next_btn.disabled = last_btn.disabled = (state["page_index"] + 1) >= total_pages or total == 0

    def refresh_table_data(do_update: bool = True) -> None:
        limit = state["page_size"]
        offset = state["page_index"] * limit

        if state["view_mode"] == "sample_report":
            export_excel_btn.visible = True

            active_rate = _active_gold_rate()
            cols, rows, total, customer_name = query_sample_report(
                reader,
                billno=state["report_billno"],
                gold_rate3=active_rate,
                gold_rate2=state["report_mc_92_rate"],
                limit=limit,
                offset=offset,
            )
            report_customer_box.value = customer_name
            ctrls: list[ft.Control] = [report_billno_field]
            if customer_name:
                ctrls.append(report_customer_box)
            ctrls.extend([report_gold_with_gst_field, report_gold_without_gst_field, report_mc_92_field])
            filter_controls_row.controls = ctrls
            selected_title.value = REPORT_NAME
            export_excel_btn.disabled = total == 0
        else:
            export_excel_btn.visible = False

            table = state["selected_table"]
            if not table:
                filter_controls_row.controls = []
                header_row.controls = []
                grid_list_view.controls = []
                selected_title.value = "Select a table"
                page_info_text.value = "Page 0 of 0"
                first_btn.disabled = prev_btn.disabled = next_btn.disabled = last_btn.disabled = True
                table_loader.visible = False
                table_scroll_container.visible = True
                if do_update:
                    page.update()
                return

            has_partyno = table.upper() in PARTYNO_FILTER_TABLES
            filter_controls_row.controls = [partyno_field] if has_partyno else []
            cols, rows, total = reader.query_table(
                table,
                partyno=state["partyno_filter"] if has_partyno else "",
                limit=limit,
                offset=offset,
            )
            if table.upper() == "STOCK":
                cols = ["BC WT" if c.upper() == "GOLDWT" else c for c in cols]
            selected_title.value = table

        hdr_cells, row_controls = build_grid_controls(cols, rows)
        state["columns"] = cols
        state["rows"] = rows
        state["total_rows"] = total

        grid_column.width = max(800, len(cols) * (COL_WIDTH + 12) + 20)
        header_row.controls = hdr_cells
        grid_list_view.controls = row_controls
        _update_pagination(total, limit)

        table_loader.visible = False
        table_scroll_container.visible = True
        if do_update:
            page.update()

    def render_table_list(do_update: bool = True) -> None:
        filt = state["table_filter"].strip().lower()
        items: list[ft.Control] = []

        for name, cnt in state["tables"]:
            if filt and filt not in name.lower():
                continue

            is_sel = state["view_mode"] == "table" and name == state["selected_table"]
            items.append(
                ft.Container(
                    content=ft.Row(
                        [
                            ft.Text(
                                name,
                                size=13,
                                weight=ft.FontWeight.W_600 if is_sel else ft.FontWeight.NORMAL,
                                color=ft.Colors.INDIGO_900 if is_sel else ft.Colors.GREY_900,
                                expand=True,
                                overflow=ft.TextOverflow.ELLIPSIS,
                            ),
                            ft.Container(
                                content=ft.Text(
                                    f"{cnt:,}",
                                    size=11,
                                    color=ft.Colors.INDIGO_800 if cnt > 0 else ft.Colors.GREY_600,
                                ),
                                bgcolor=ft.Colors.INDIGO_100 if cnt > 0 else ft.Colors.GREY_200,
                                padding=ft.Padding.symmetric(horizontal=7, vertical=2),
                                border_radius=10,
                            ),
                        ],
                        alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                    ),
                    bgcolor=ft.Colors.INDIGO_50 if is_sel else None,
                    border=ft.Border.all(1, ft.Colors.INDIGO_200) if is_sel else None,
                    border_radius=6,
                    padding=ft.Padding.symmetric(horizontal=10, vertical=7),
                    ink=True,
                    on_click=lambda e, t=name: select_table(t),
                )
            )

        is_rep = state["view_mode"] == "sample_report"
        sample_report_btn.bgcolor = ft.Colors.INDIGO_50 if is_rep else None
        sample_report_btn.border = ft.Border.all(1, ft.Colors.INDIGO_200) if is_rep else None
        sample_report_text.weight = ft.FontWeight.W_600 if is_rep else ft.FontWeight.NORMAL
        sample_report_text.color = ft.Colors.INDIGO_900 if is_rep else ft.Colors.GREY_900

        table_list_view.controls = items
        if do_update:
            page.update()

    def set_sidebar_tab(tab: str) -> None:
        state["sidebar_tab"] = tab
        is_tables = tab == "tables"
        tables_panel.visible = is_tables
        reports_panel.visible = not is_tables

        tables_tab_btn.bgcolor = ft.Colors.INDIGO_100 if is_tables else None
        tables_tab_text.color = ft.Colors.INDIGO_900 if is_tables else ft.Colors.GREY_700
        tables_tab_text.weight = ft.FontWeight.W_600 if is_tables else ft.FontWeight.NORMAL

        reports_tab_btn.bgcolor = ft.Colors.INDIGO_100 if not is_tables else None
        reports_tab_text.color = ft.Colors.INDIGO_900 if not is_tables else ft.Colors.GREY_700
        reports_tab_text.weight = ft.FontWeight.W_600 if not is_tables else ft.FontWeight.NORMAL
        page.update()

    def select_table(name: str) -> None:
        state["view_mode"] = "table"
        state["selected_table"] = name
        state["page_index"] = 0
        state["partyno_filter"] = ""
        partyno_field.value = ""
        render_table_list(do_update=False)
        refresh_table_data(do_update=True)

    def select_sample_report(_: ft.ControlEvent) -> None:
        state["view_mode"] = "sample_report"
        state["page_index"] = 0
        render_table_list(do_update=False)
        refresh_table_data(do_update=True)

    def reload_database(select_first: bool = False) -> None:
        if not reader.exists():
            state["tables"] = []
            state["selected_table"] = None
            render_table_list(do_update=False)
            refresh_table_data(do_update=True)
            return

        tables = reader.list_tables()
        state["tables"] = tables
        if state["report_gold_rate_without_gst"] > 0 and state["report_gold_rate_with_gst"] == 0.0:
            gst_per = get_gst_percentage(reader)
            with_gst = round(state["report_gold_rate_without_gst"] * (1.0 + gst_per / 100.0), 2)
            state["report_gold_rate_with_gst"] = with_gst
            report_gold_with_gst_field.value = f"{with_gst:.2f}"
        if select_first or (state["selected_table"] not in [t[0] for t in tables]):
            non_empty = [t[0] for t in tables if t[1] > 0]
            state["selected_table"] = non_empty[0] if non_empty else (tables[0][0] if tables else None)
            state["page_index"] = 0

        render_table_list(do_update=False)
        refresh_table_data(do_update=True)

    def run_sync(password: str) -> None:
        if state["syncing"]:
            return
        state["syncing"] = True
        sync_btn.disabled = True
        sync_btn.content = "Syncing..."
        sync_progress_bar.visible = True
        sync_progress_bar.value = None
        sync_status_text.visible = True
        sync_status_text.value = "Starting sync from MDB..."
        page.update()

        async def sync_async() -> None:
            loop = asyncio.get_running_loop()
            try:
                def on_prog(msg: str, cur: int, tot: int) -> None:
                    def _apply() -> None:
                        sync_status_text.value = msg
                        if tot > 0:
                            sync_progress_bar.value = min(1.0, cur / tot)
                        page.update()
                    loop.call_soon_threadsafe(_apply)

                summary = await asyncio.to_thread(
                    sync_mdb_to_sqlite,
                    DEFAULT_MDB,
                    DEFAULT_DB,
                    password=password,
                    progress_cb=on_prog,
                    tables=DEFAULT_TABLES,
                )
                reload_database(select_first=state["selected_table"] is None)
                added = summary.get("total_added", 0)
                per_table = summary.get("per_table", {})
                if added > 0:
                    details = ", ".join(
                        f"{t}: +{s['added']}" for t, s in per_table.items() if s.get("added", 0) > 0
                    )
                    notify(f"Synced +{added:,} new rows ({details}). Total: {summary['total_rows']:,} rows in SQLite.")
                else:
                    notify(f"Already up to date (0 new rows; {summary['total_rows']:,} total rows in SQLite).")
            except Exception as ex:
                notify(f"Sync failed: {ex}", is_error=True)
            finally:
                state["syncing"] = False
                sync_btn.disabled = False
                sync_btn.content = "Sync"
                sync_progress_bar.visible = False
                sync_status_text.visible = False
                page.update()

        page.run_task(sync_async)

    def open_sync_dialog(_: ft.ControlEvent) -> None:
        dlg_width = min(420, max(260, int((page.width or 800) - 80)))
        pwd_field = ft.TextField(
            label="MDB Password",
            value=state["mdb_password"],
            password=True,
            can_reveal_password=True,
            autofocus=True,
            width=dlg_width,
        )

        def save_and_sync(_: ft.ControlEvent) -> None:
            state["mdb_password"] = pwd_field.value or ""
            page.pop_dialog()
            run_sync(state["mdb_password"])

        page.show_dialog(
            ft.AlertDialog(
                title=ft.Text("MS Access Sync Settings", size=16, weight=ft.FontWeight.BOLD),
                content=ft.Container(
                    content=ft.Column(
                        [
                            ft.Text(f"Source: {DEFAULT_MDB.name}", size=13),
                            ft.Text(f"Target: {DEFAULT_DB.name}", size=13),
                            pwd_field,
                        ],
                        tight=True,
                        spacing=12,
                    ),
                    width=dlg_width,
                ),
                actions=[
                    ft.TextButton("Cancel", on_click=lambda _: page.pop_dialog()),
                    ft.FilledButton("Save & Sync", icon=ft.Icons.SYNC, on_click=save_and_sync),
                ],
            )
        )

    def toggle_sidebar(_: ft.ControlEvent) -> None:
        state["sidebar_open"] = not state["sidebar_open"]
        is_open = state["sidebar_open"]
        sidebar.width = 280 if is_open else 0
        sidebar.visible = is_open
        open_menu_btn.visible = not is_open
        page.update()

    def _parse_rate(val: str | None) -> float:
        try:
            return float((val or "0").strip())
        except ValueError:
            return 0.0

    def _active_gold_rate() -> float:
        return (
            state["report_gold_rate_with_gst"]
            if state["report_rate_mode"] == "with_gst"
            else state["report_gold_rate_without_gst"]
        )

    def on_table_search(e: ft.ControlEvent) -> None:
        state["table_filter"] = e.control.value or ""
        render_table_list()

    def on_partyno_change(e: ft.ControlEvent) -> None:
        state["partyno_filter"] = e.control.value or ""
        state["page_index"] = 0
        refresh_table_data()

    def on_report_filter_change(_: ft.ControlEvent) -> None:
        state["report_billno"] = report_billno_field.value or ""
        state["page_index"] = 0
        refresh_table_data()

    def _sync_mc_92_from_without_gst(without_gst: float) -> None:
        mc_92 = round(without_gst * 0.92, 4) if without_gst > 0 else 0.0
        state["report_mc_92_rate"] = mc_92
        report_mc_92_field.value = f"{mc_92:.4f}".rstrip("0").rstrip(".") if mc_92 > 0 else ""

    def on_gold_with_gst_change(_: ft.ControlEvent) -> None:
        with_gst = _parse_rate(report_gold_with_gst_field.value)
        gst_per = get_gst_percentage(reader)
        if with_gst > 0:
            without_gst = round(with_gst / (1.0 + gst_per / 100.0), 2)
            report_gold_without_gst_field.value = f"{without_gst:.2f}"
        else:
            without_gst = 0.0
            report_gold_without_gst_field.value = ""
        state["report_gold_rate_with_gst"] = with_gst
        state["report_gold_rate_without_gst"] = without_gst
        _sync_mc_92_from_without_gst(without_gst)
        state["page_index"] = 0
        refresh_table_data()

    def on_gold_without_gst_change(_: ft.ControlEvent) -> None:
        without_gst = _parse_rate(report_gold_without_gst_field.value)
        gst_per = get_gst_percentage(reader)
        if without_gst > 0:
            with_gst = round(without_gst * (1.0 + gst_per / 100.0), 2)
            report_gold_with_gst_field.value = f"{with_gst:.2f}"
        else:
            with_gst = 0.0
            report_gold_with_gst_field.value = ""
        state["report_gold_rate_without_gst"] = without_gst
        state["report_gold_rate_with_gst"] = with_gst
        _sync_mc_92_from_without_gst(without_gst)
        state["page_index"] = 0
        refresh_table_data()

    def on_mc_92_change(_: ft.ControlEvent) -> None:
        state["report_mc_92_rate"] = _parse_rate(report_mc_92_field.value)
        state["page_index"] = 0
        refresh_table_data()

    def on_without_gst_chk_change(_: ft.ControlEvent) -> None:
        state["report_rate_mode"] = "without_gst"
        report_without_gst_chk.value = True
        report_with_gst_chk.value = False
        state["page_index"] = 0
        refresh_table_data()

    def on_with_gst_chk_change(_: ft.ControlEvent) -> None:
        state["report_rate_mode"] = "with_gst"
        report_without_gst_chk.value = False
        report_with_gst_chk.value = True
        state["page_index"] = 0
        refresh_table_data()

    def on_export_excel(_: ft.ControlEvent) -> None:
        billno = state["report_billno"].strip()
        if not billno:
            return

        async def export_async() -> None:
            try:
                dest_str = await file_picker.save_file(
                    dialog_title=f"Save {REPORT_NAME} as Excel",
                    file_name=f"joyalukas_packing_list_bill_{billno}.xlsx",
                    file_type=ft.FilePickerFileType.CUSTOM,
                    allowed_extensions=["xlsx"],
                )
                if not dest_str:
                    return
                dest = Path(dest_str)
                if dest.suffix.lower() != ".xlsx":
                    dest = dest.with_suffix(".xlsx")
                count = await asyncio.to_thread(
                    export_sample_report_excel,
                    reader,
                    "",
                    dest,
                    billno,
                    "",
                    "",
                    "",
                    _active_gold_rate(),
                    state["report_mc_92_rate"],
                )
                notify(f"Exported {count:,} rows to {dest}")
            except Exception as ex:
                notify(f"Excel export failed: {ex}", is_error=True)

        page.run_task(export_async)

    def on_page_size(e: ft.ControlEvent) -> None:
        state["page_size"] = int(e.control.value or "25")
        state["page_index"] = 0
        refresh_table_data()

    def go_page(delta: int | None = None, absolute: int | None = None) -> None:
        limit = state["page_size"]
        total_pages = max(1, (state["total_rows"] + limit - 1) // limit)
        new_idx = (total_pages - 1 if absolute < 0 else absolute) if absolute is not None else state["page_index"] + (delta or 0)
        state["page_index"] = max(0, min(total_pages - 1, new_idx))
        refresh_table_data()

    # --- Event Wiring ---
    menu_toggle_btn.on_click = toggle_sidebar
    open_menu_btn.on_click = toggle_sidebar
    sync_btn.on_click = lambda _: run_sync(state["mdb_password"])
    sync_settings_btn.on_click = open_sync_dialog
    table_search_field.on_change = on_table_search
    partyno_field.on_submit = on_partyno_change
    partyno_field.on_change = on_partyno_change
    report_billno_field.on_submit = on_report_filter_change
    report_billno_field.on_change = on_report_filter_change
    report_without_gst_chk.on_change = on_without_gst_chk_change
    report_with_gst_chk.on_change = on_with_gst_chk_change
    report_gold_with_gst_field.on_submit = on_gold_with_gst_change
    report_gold_with_gst_field.on_change = on_gold_with_gst_change
    report_gold_without_gst_field.on_submit = on_gold_without_gst_change
    report_gold_without_gst_field.on_change = on_gold_without_gst_change
    report_mc_92_field.on_submit = on_mc_92_change
    report_mc_92_field.on_change = on_mc_92_change
    export_excel_btn.on_click = on_export_excel
    page_size_dropdown.on_select = on_page_size
    first_btn.on_click = lambda _: go_page(absolute=0)
    prev_btn.on_click = lambda _: go_page(delta=-1)
    next_btn.on_click = lambda _: go_page(delta=1)
    last_btn.on_click = lambda _: go_page(absolute=-1)

    # --- Layout ---
    tables_tab_text = ft.Text("Tables", size=13, weight=ft.FontWeight.W_600, color=ft.Colors.INDIGO_900)
    tables_tab_btn = ft.Container(
        content=tables_tab_text,
        alignment=ft.Alignment.CENTER,
        bgcolor=ft.Colors.INDIGO_100,
        border_radius=6,
        padding=ft.Padding.symmetric(horizontal=10, vertical=7),
        expand=True,
        ink=True,
        on_click=lambda _: set_sidebar_tab("tables"),
    )
    reports_tab_text = ft.Text("Reports", size=13, color=ft.Colors.GREY_700)
    reports_tab_btn = ft.Container(
        content=reports_tab_text,
        alignment=ft.Alignment.CENTER,
        border_radius=6,
        padding=ft.Padding.symmetric(horizontal=10, vertical=7),
        expand=True,
        ink=True,
        on_click=lambda _: set_sidebar_tab("reports"),
    )

    sample_report_text = ft.Text(REPORT_NAME, size=13, color=ft.Colors.GREY_900)
    sample_report_btn = ft.Container(
        content=ft.Row(
            [ft.Icon(ft.Icons.ASSESSMENT, size=18, color=ft.Colors.INDIGO), sample_report_text],
            spacing=8,
            vertical_alignment=ft.CrossAxisAlignment.CENTER,
        ),
        border_radius=6,
        padding=ft.Padding.symmetric(horizontal=10, vertical=8),
        margin=ft.Margin.symmetric(horizontal=6, vertical=4),
        ink=True,
        on_click=select_sample_report,
    )

    tables_panel = ft.Column(
        [
            ft.Container(
                content=table_search_field,
                padding=ft.Padding.symmetric(horizontal=10, vertical=6),
            ),
            table_list_view,
        ],
        spacing=0,
        expand=True,
        visible=True,
    )
    reports_panel = ft.Column(
        [
            ft.Container(
                content=ft.Column([sample_report_btn], spacing=4),
                padding=ft.Padding.symmetric(horizontal=4, vertical=6),
            ),
        ],
        spacing=0,
        expand=True,
        visible=False,
    )

    sidebar = ft.Container(
        content=ft.Column(
            [
                ft.Container(
                    content=ft.Row(
                        [
                            menu_toggle_btn,
                            tables_tab_btn,
                            reports_tab_btn,
                        ],
                        spacing=6,
                        vertical_alignment=ft.CrossAxisAlignment.CENTER,
                    ),
                    padding=ft.Padding.only(left=6, right=10, top=10, bottom=6),
                    border=ft.Border.only(bottom=ft.BorderSide(1, ft.Colors.GREY_200)),
                ),
                tables_panel,
                reports_panel,
                ft.Container(
                    content=ft.Column(
                        [
                            sync_status_text,
                            sync_progress_bar,
                            ft.Row(
                                [sync_settings_btn, sync_btn],
                                spacing=6,
                                vertical_alignment=ft.CrossAxisAlignment.CENTER,
                            ),
                        ],
                        spacing=6,
                    ),
                    padding=ft.Padding.symmetric(horizontal=10, vertical=10),
                    border=ft.Border.only(top=ft.BorderSide(1, ft.Colors.GREY_300)),
                ),
            ],
            spacing=0,
        ),
        width=280,
        bgcolor=ft.Colors.GREY_50,
        border=ft.Border.only(right=ft.BorderSide(1, ft.Colors.GREY_300)),
    )

    main_area = ft.Container(
        content=ft.Column(
            [
                ft.Column(
                    [
                        ft.Row(
                            [
                                open_menu_btn,
                                ft.Container(content=selected_title, alignment=ft.Alignment.CENTER, expand=True),
                            ],
                            vertical_alignment=ft.CrossAxisAlignment.CENTER,
                        ),
                        ft.Container(
                            content=ft.Row(
                                [
                                    filter_controls_row,
                                    export_excel_btn,
                                ],
                                alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                                vertical_alignment=ft.CrossAxisAlignment.CENTER,
                                spacing=12,
                            ),
                            padding=ft.Padding.only(top=8),
                        ),
                    ],
                    spacing=8,
                ),
                ft.Stack([table_scroll_container, table_loader], expand=True),
                ft.Row(
                    [
                        ft.Row(
                            [ft.Text("Rows per page:", size=12, color=ft.Colors.GREY_700), page_size_dropdown],
                            spacing=6,
                        ),
                        ft.Row([first_btn, prev_btn, page_info_text, next_btn, last_btn], spacing=4),
                    ],
                    alignment=ft.MainAxisAlignment.SPACE_BETWEEN,
                    vertical_alignment=ft.CrossAxisAlignment.CENTER,
                ),
            ],
            expand=True,
            spacing=6,
        ),
        expand=True,
        padding=14,
        bgcolor=ft.Colors.WHITE,
    )

    page.add(ft.Row([sidebar, main_area], expand=True, spacing=0))

    reload_database(select_first=True)
    if not reader.exists() and DEFAULT_MDB.exists():
        run_sync(state["mdb_password"])


if __name__ == "__main__":
    ft.run(main)
