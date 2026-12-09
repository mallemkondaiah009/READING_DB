"""Sync Microsoft Access (.mdb) tables into a local SQLite database.

Uses 32-bit Windows PowerShell + the 32-bit Microsoft Access ODBC driver
so that older Jet 3.x/4.x .mdb files can be read from 64-bit Python.
"""

from __future__ import annotations

import json
import os
import shutil
import sqlite3
import subprocess
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable

ProgressCallback = Callable[[str, int, int], None]
DEFAULT_TABLES = (
    "CUSTOMER",
    "ITEM_MAST",
    "STONE_MAST",
    "STOCK",
    "STOCK_STONE",
    "CUST_WSMC",
    "CUST_STONERATE",
    "PARAM",
)
TABLE_KEY_COLUMNS = {
    "CUSTOMER": "PARTYCODE",
    "ITEM_MAST": "ITEMNO",
    "STONE_MAST": "SITEMNO",
}

_PS_SCRIPT = r"""
param(
    [Parameter(Mandatory=$true)][string]$MdbPath,
    [Parameter(Mandatory=$true)][string]$Password,
    [Parameter(Mandatory=$true)][string]$OutDir,
    [int]$MaxRows = -1,
    [string]$TableFilter = ""
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Web.Extensions
$serializer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$serializer.MaxJsonLength = [int]::MaxValue

function Map-SqlType([System.Type]$t) {
    if ($null -eq $t) { return "TEXT" }
    switch ($t.FullName) {
        "System.Byte"    { return "INTEGER" }
        "System.SByte"   { return "INTEGER" }
        "System.Int16"   { return "INTEGER" }
        "System.UInt16"  { return "INTEGER" }
        "System.Int32"   { return "INTEGER" }
        "System.UInt32"  { return "INTEGER" }
        "System.Int64"   { return "INTEGER" }
        "System.UInt64"  { return "INTEGER" }
        "System.Boolean" { return "INTEGER" }
        "System.Single"  { return "REAL" }
        "System.Double"  { return "REAL" }
        "System.Decimal" { return "REAL" }
        "System.Byte[]"  { return "BLOB" }
        default          { return "TEXT" }
    }
}

$connStr = "Driver={Microsoft Access Driver (*.mdb)};Dbq=$MdbPath;Pwd=$Password;"
$conn = New-Object System.Data.Odbc.OdbcConnection($connStr)
$conn.Open()

try {
    $tables = @($conn.GetSchema("Tables") | Where-Object { $_.TABLE_TYPE -eq "TABLE" } | Select-Object -ExpandProperty TABLE_NAME | Sort-Object)
    if ($TableFilter -ne "") {
        $wanted = @($TableFilter.Split(",") | ForEach-Object { $_.Trim().ToUpperInvariant() } | Where-Object { $_ -ne "" })
        $tables = @($tables | Where-Object { $wanted -contains $_.ToUpperInvariant() })
    }
    $total = $tables.Count
    $schemaList = @()

    for ($i = 0; $i -lt $total; $i++) {
        $table = $tables[$i]
        Write-Output ("PROGRESS:{0}:{1}:{2}" -f ($i + 1), $total, $table)

        $cmd = $conn.CreateCommand()
        $cmd.CommandText = "SELECT * FROM [$table]"
        $reader = $cmd.ExecuteReader()

        $colCount = $reader.FieldCount
        $cols = @()
        for ($c = 0; $c -lt $colCount; $c++) {
            $cols += @{
                name = $reader.GetName($c)
                type = (Map-SqlType $reader.GetFieldType($c))
            }
        }

        $safeName = ($table -replace '[^A-Za-z0-9_.-]', '_')
        $dataFile = Join-Path $OutDir ("table_{0}_{1}.jsonl" -f $i, $safeName)
        $writer = New-Object System.IO.StreamWriter($dataFile, $false, [System.Text.UTF8Encoding]::new($false))

        $rowCount = 0
        try {
            $vals = New-Object object[] $colCount
            while (($MaxRows -lt 0 -or $rowCount -lt $MaxRows) -and $reader.Read()) {
                for ($c = 0; $c -lt $colCount; $c++) {
                    if ($reader.IsDBNull($c)) {
                        $vals[$c] = $null
                    } else {
                        $v = $reader.GetValue($c)
                        if ($v -is [DateTime]) {
                            $vals[$c] = $v.ToString("yyyy-MM-dd HH:mm:ss")
                        } elseif ($v -is [bool]) {
                            $vals[$c] = if ($v) { 1 } else { 0 }
                        } elseif ($v -is [decimal]) {
                            $vals[$c] = [double]$v
                        } elseif ($v -is [byte[]]) {
                            $vals[$c] = [Convert]::ToBase64String($v)
                        } else {
                            $vals[$c] = $v
                        }
                    }
                }
                $writer.WriteLine($serializer.Serialize($vals))
                $rowCount++
            }
        } finally {
            $writer.Close()
            $reader.Close()
        }

        $schemaList += @{
            table = $table
            file = $dataFile
            rows = $rowCount
            columns = $cols
        }
    }

    $manifestPath = Join-Path $OutDir "manifest.json"
    $manifestJson = ConvertTo-Json -InputObject $schemaList -Depth 6 -Compress
    [System.IO.File]::WriteAllText($manifestPath, $manifestJson, [System.Text.UTF8Encoding]::new($false))
    Write-Output "DONE:$manifestPath"
} finally {
    $conn.Close()
}
"""


def _powershell_32_exe() -> str:
    sys_root = os.environ.get("SystemRoot", r"C:\Windows")
    ps32 = os.path.join(sys_root, "SysWOW64", "WindowsPowerShell", "v1.0", "powershell.exe")
    if os.path.exists(ps32):
        return ps32
    raise FileNotFoundError(f"32-bit PowerShell not found at {ps32}")


def _quote_ident(name: str) -> str:
    return '"' + name.replace('"', '""') + '"'


def _read_existing_state(
    sqlite_path: Path, tables: list[str]
) -> dict[str, tuple[int, set]]:
    """Return {table: (row_count, key_set)} from an existing SQLite DB."""
    if not sqlite_path.exists() or sqlite_path.stat().st_size == 0:
        return {}
    state: dict[str, tuple[int, set]] = {}
    try:
        conn = sqlite3.connect(sqlite_path)
        try:
            existing = {
                r[0]
                for r in conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table';"
                ).fetchall()
            }
            for t in tables:
                if t not in existing:
                    continue
                cnt = conn.execute(f"SELECT COUNT(*) FROM {_quote_ident(t)};").fetchone()[0]
                key_col = TABLE_KEY_COLUMNS.get(t.upper())
                keys: set = set()
                if key_col:
                    cols = {r[1] for r in conn.execute(f"PRAGMA table_info({_quote_ident(t)});").fetchall()}
                    if key_col in cols:
                        keys = {
                            r[0]
                            for r in conn.execute(
                                f"SELECT {_quote_ident(key_col)} FROM {_quote_ident(t)};"
                            ).fetchall()
                        }
                state[t] = (cnt, keys)
        finally:
            conn.close()
    except sqlite3.Error:
        return {}
    return state


def sync_mdb_to_sqlite(
    mdb_path: str | Path,
    sqlite_path: str | Path,
    password: str = "",
    progress_cb: ProgressCallback | None = None,
    max_rows_per_table: int | None = None,
    tables: list[str] | tuple[str, ...] | None = DEFAULT_TABLES,
) -> dict:
    """Export all tables from an .mdb file into a SQLite database.

    Returns a summary dict with `table_count`, `total_rows`, `synced_at`, and `sqlite_path`.
    """
    mdb_path = Path(mdb_path).resolve()
    sqlite_path = Path(sqlite_path).resolve()
    if not mdb_path.exists():
        raise FileNotFoundError(f"MDB file not found: {mdb_path}")

    ps32 = _powershell_32_exe()
    tmp_dir = Path(tempfile.mkdtemp(prefix="mdb_sync_"))

    try:
        ps1_path = tmp_dir / "export_mdb.ps1"
        ps1_path.write_text(_PS_SCRIPT, encoding="utf-8")

        cmd = [
            ps32,
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(ps1_path),
            "-MdbPath",
            str(mdb_path),
            "-Password",
            password,
            "-OutDir",
            str(tmp_dir),
            "-MaxRows",
            str(-1 if max_rows_per_table is None else max_rows_per_table),
            "-TableFilter",
            ",".join(tables) if tables else "",
        ]

        if progress_cb:
            progress_cb("Connecting to Access database...", 0, 1)

        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )

        output_lines: list[str] = []
        manifest_path: Path | None = None

        assert proc.stdout is not None
        for raw_line in proc.stdout:
            line = raw_line.strip()
            if not line:
                continue
            output_lines.append(line)
            if line.startswith("PROGRESS:"):
                parts = line.split(":", 3)
                if len(parts) == 4:
                    idx, total, tbl = int(parts[1]), int(parts[2]), parts[3]
                    if progress_cb:
                        progress_cb(f"Reading {tbl} ({idx}/{total})...", idx, total * 2)
            elif line.startswith("DONE:"):
                manifest_path = Path(line[5:])

        rc = proc.wait()
        if rc != 0 or manifest_path is None or not manifest_path.exists():
            tail = "\n".join(output_lines[-15:])
            raise RuntimeError(f"Failed to read MDB (exit code {rc}):\n{tail}")

        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        total_tables = len(manifest)
        prev_state = _read_existing_state(sqlite_path, [e["table"] for e in manifest])

        tmp_sqlite = sqlite_path.with_suffix(".db.tmp")
        if tmp_sqlite.exists():
            tmp_sqlite.unlink()

        conn = sqlite3.connect(tmp_sqlite)
        total_rows = 0
        per_table_stats: dict[str, dict[str, int]] = {}
        try:
            conn.execute("PRAGMA journal_mode = OFF;")
            conn.execute("PRAGMA synchronous = OFF;")
            conn.execute("PRAGMA temp_store = MEMORY;")

            for idx, entry in enumerate(manifest, start=1):
                table = entry["table"]
                cols = entry["columns"]
                data_file = Path(entry["file"])
                key_col = TABLE_KEY_COLUMNS.get(table.upper())
                key_idx = next((i for i, c in enumerate(cols) if c["name"] == key_col), None) if key_col else None
                new_keys: set = set()

                if progress_cb:
                    progress_cb(
                        f"Writing SQLite: {table} ({idx}/{total_tables})...",
                        total_tables + idx,
                        total_tables * 2,
                    )

                col_defs = ", ".join(
                    f"{_quote_ident(c['name'])} {c['type']}" for c in cols
                )
                conn.execute(f"CREATE TABLE {_quote_ident(table)} ({col_defs});")

                table_rows = 0
                if entry["rows"] > 0 and data_file.exists():
                    placeholders = ", ".join("?" for _ in cols)
                    insert_sql = f"INSERT INTO {_quote_ident(table)} VALUES ({placeholders});"
                    batch: list[list] = []
                    with data_file.open("r", encoding="utf-8") as fh:
                        for line in fh:
                            line = line.strip()
                            if not line:
                                continue
                            row = json.loads(line)
                            if key_idx is not None:
                                new_keys.add(row[key_idx])
                            batch.append(row)
                            if len(batch) >= 2000:
                                conn.executemany(insert_sql, batch)
                                table_rows += len(batch)
                                total_rows += len(batch)
                                batch.clear()
                    if batch:
                        conn.executemany(insert_sql, batch)
                        table_rows += len(batch)
                        total_rows += len(batch)

                prev_cnt, prev_keys = prev_state.get(table, (0, set()))
                if prev_keys and key_idx is not None:
                    added = len(new_keys - prev_keys)
                else:
                    added = max(0, table_rows - prev_cnt)
                per_table_stats[table] = {
                    "previous": prev_cnt,
                    "current": table_rows,
                    "added": added,
                }

            synced_at = datetime.now(timezone.utc).astimezone().strftime("%Y-%m-%d %H:%M:%S")
            conn.execute(
                """
                CREATE TABLE _sync_meta (
                    key TEXT PRIMARY KEY,
                    value TEXT
                );
                """
            )
            conn.executemany(
                "INSERT INTO _sync_meta (key, value) VALUES (?, ?);",
                [
                    ("mdb_path", str(mdb_path)),
                    ("synced_at", synced_at),
                    ("table_count", str(total_tables)),
                    ("total_rows", str(total_rows)),
                ],
            )
            conn.commit()
        finally:
            conn.close()

        os.replace(tmp_sqlite, sqlite_path)
        if progress_cb:
            progress_cb(f"Synced {total_tables} tables ({total_rows:,} rows).", total_tables * 2, total_tables * 2)

        total_added = sum(s["added"] for s in per_table_stats.values())
        return {
            "table_count": total_tables,
            "total_rows": total_rows,
            "total_added": total_added,
            "per_table": per_table_stats,
            "synced_at": synced_at,
            "sqlite_path": str(sqlite_path),
        }
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Sync .mdb tables to SQLite")
    parser.add_argument("--max-rows", type=int, default=None, help="Optional row limit per table (0 for schema only)")
    parser.add_argument(
        "--tables",
        type=str,
        default=",".join(DEFAULT_TABLES),
        help="Comma-separated table names to sync (use 'ALL' for every table)",
    )
    args = parser.parse_args()

    selected_tables = None if args.tables.strip().upper() == "ALL" else [t.strip() for t in args.tables.split(",") if t.strip()]

    base = Path(__file__).resolve().parent
    mdb = base / "m_data_shreeji.MDB"
    db = base / "shreeji_data.db"

    def _print_prog(msg: str, cur: int, tot: int) -> None:
        print(f"[{cur}/{tot}] {msg}")

    summary = sync_mdb_to_sqlite(
        mdb,
        db,
        password="mannkd",
        progress_cb=_print_prog,
        max_rows_per_table=args.max_rows,
        tables=selected_tables,
    )
    print("Sync complete:", summary)
