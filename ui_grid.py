"""Reusable flat virtualized data-grid controls for Flet."""

from __future__ import annotations

import flet as ft

COL_WIDTH = 130


def format_cell(val: object) -> str:
    if val is None:
        return ""
    s = str(val)
    return s if len(s) <= 60 else s[:57] + "..."


def build_row_controls(rows: list[tuple], start_idx: int = 0) -> list[ft.Control]:
    row_controls: list[ft.Control] = []
    for idx, row in enumerate(rows, start=start_idx):
        bg = ft.Colors.WHITE if idx % 2 == 0 else ft.Colors.GREY_50
        cells = [
            ft.Text(
                format_cell(v),
                size=12,
                width=COL_WIDTH,
                overflow=ft.TextOverflow.ELLIPSIS,
                max_lines=1,
            )
            for v in row
        ]
        row_controls.append(
            ft.Container(
                content=ft.Row(cells, spacing=12, vertical_alignment=ft.CrossAxisAlignment.CENTER),
                height=34,
                padding=ft.Padding.symmetric(horizontal=10),
                bgcolor=bg,
                border=ft.Border.only(bottom=ft.BorderSide(0.5, ft.Colors.GREY_200)),
            )
        )
    return row_controls


def build_grid_controls(cols: list[str], rows: list[tuple]) -> tuple[list[ft.Control], list[ft.Control]]:
    hdr_cells = [
        ft.Text(
            c,
            weight=ft.FontWeight.BOLD,
            size=12,
            color=ft.Colors.INDIGO_900,
            width=COL_WIDTH,
            overflow=ft.TextOverflow.ELLIPSIS,
            max_lines=1,
        )
        for c in cols
    ]
    return hdr_cells, build_row_controls(rows, start_idx=0)
