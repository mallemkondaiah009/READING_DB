"""Persistent SQLite database reader (no in-memory caching)."""

from __future__ import annotations

import sqlite3
from contextlib import closing
from pathlib import Path

PARTYNO_FILTER_TABLES = ("STOCK", "STOCK_STONE", "CUST_WSMC", "CUST_STONERATE")


def quote_ident(name: str) -> str:
    """Safely quote a SQLite identifier."""
    return '"' + name.replace('"', '""') + '"'


class DatabaseReader:
    """Read-only helper for querying the synced SQLite database."""

    def __init__(self, db_path: Path) -> None:
        self.db_path = db_path

    def exists(self) -> bool:
        return self.db_path.exists() and self.db_path.stat().st_size > 0

    def connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn

    def get_meta(self) -> dict[str, str]:
        if not self.exists():
            return {}
        with closing(self.connect()) as conn:
            has_meta = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='_sync_meta';"
            ).fetchone()
            if not has_meta:
                return {}
            rows = conn.execute("SELECT key, value FROM _sync_meta;").fetchall()
            return {r["key"]: r["value"] for r in rows}

    def list_tables(self) -> list[tuple[str, int]]:
        if not self.exists():
            return []
        with closing(self.connect()) as conn:
            names = [
                r["name"]
                for r in conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table' "
                    "AND name NOT LIKE 'sqlite_%' AND name != '_sync_meta' "
                    "ORDER BY name COLLATE NOCASE;"
                ).fetchall()
            ]
            result: list[tuple[str, int]] = []
            for name in names:
                cnt = conn.execute(f"SELECT COUNT(*) FROM {quote_ident(name)};").fetchone()[0]
                result.append((name, cnt))
            return result

    def get_columns(self, table: str) -> list[str]:
        with closing(self.connect()) as conn:
            rows = conn.execute(f"PRAGMA table_info({quote_ident(table)});").fetchall()
            return [r["name"] for r in rows]

    def list_customers(self) -> list[tuple[str, str]]:
        if not self.exists():
            return []
        with closing(self.connect()) as conn:
            has_cust = conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='CUSTOMER';"
            ).fetchone()
            if not has_cust:
                return []
            rows = conn.execute(
                'SELECT TRIM(CAST("PARTYCODE" AS TEXT)) AS code, TRIM(COALESCE("PARTYNAME", \'\')) AS name '
                'FROM "CUSTOMER" ORDER BY name COLLATE NOCASE;'
            ).fetchall()
            return [(r["code"], r["name"]) for r in rows if r["code"]]

    def query_table(
        self,
        table: str,
        search: str = "",
        partyno: str = "",
        sort_col: str | None = None,
        sort_desc: bool = False,
        limit: int = 50,
        offset: int = 0,
    ) -> tuple[list[str], list[tuple], int]:
        cols = self.get_columns(table)
        if not cols:
            return [], [], 0

        conditions: list[str] = []
        params: list[object] = []

        partyno = partyno.strip()
        if partyno:
            if "PARTYNO" in cols:
                try:
                    num_val = float(partyno)
                    conditions.append('("PARTYNO" = ? OR CAST("PARTYNO" AS TEXT) LIKE ?)')
                    params.extend([num_val, f"%{partyno}%"])
                except ValueError:
                    conditions.append('CAST("PARTYNO" AS TEXT) LIKE ?')
                    params.append(f"%{partyno}%")
            elif table.upper() in ("CUST_WSMC", "CUST_STONERATE") and "ACT_CODE" in cols:
                try:
                    num_val = float(partyno)
                    conditions.append(
                        '"ACT_CODE" IN (SELECT DISTINCT "custcode" FROM "STOCK" '
                        'WHERE "custcode" IS NOT NULL AND "custcode" != \'\' '
                        'AND ("PARTYNO" = ? OR CAST("PARTYNO" AS TEXT) LIKE ?))'
                    )
                    params.extend([num_val, f"%{partyno}%"])
                except ValueError:
                    conditions.append(
                        '"ACT_CODE" IN (SELECT DISTINCT "custcode" FROM "STOCK" '
                        'WHERE "custcode" IS NOT NULL AND "custcode" != \'\' '
                        'AND CAST("PARTYNO" AS TEXT) LIKE ?)'
                    )
                    params.append(f"%{partyno}%")

        search = search.strip()
        if search:
            clauses = [f"CAST({quote_ident(c)} AS TEXT) LIKE ?" for c in cols]
            conditions.append("(" + " OR ".join(clauses) + ")")
            params.extend([f"%{search}%"] * len(cols))

        where_sql = (" WHERE " + " AND ".join(conditions)) if conditions else ""

        order_sql = ""
        if sort_col and sort_col in cols:
            direction = "DESC" if sort_desc else "ASC"
            order_sql = f" ORDER BY {quote_ident(sort_col)} {direction}"

        with closing(self.connect()) as conn:
            if where_sql:
                total = conn.execute(
                    f"SELECT COUNT(*) FROM {quote_ident(table)}{where_sql};",
                    params,
                ).fetchone()[0]
            else:
                total = conn.execute(f"SELECT COUNT(*) FROM {quote_ident(table)};").fetchone()[0]
            rows = conn.execute(
                f"SELECT * FROM {quote_ident(table)}{where_sql}{order_sql} LIMIT ? OFFSET ?;",
                [*params, limit, offset],
            ).fetchall()
            return cols, [tuple(r) for r in rows], total
