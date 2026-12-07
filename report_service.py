"""VB6-compatible Sample Report query and Excel export service."""

from __future__ import annotations

import sqlite3
from contextlib import closing
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill

from db import DatabaseReader

BASE_REPORT_COLUMNS = [
    "ITEMNO",
    "ITEM_TAG",
    "OURDESIGNNO",
    "HUID1",
    "HUID2",
    "PCS",
    "GRWT",
    "NTWT",
    "TOTAL",
    "METAL_TYPE",
    "HALLMARK",
    "PURITY",
    "GOLD_NET_WT",
    "GOLD_VAL",
    "BC_TYPE",
    "BC_PURITY",
    "BC_WT",
    "BC_GOLD_VAL",
    "MC_CODE",
    "MC_VAL",
    "HM_CODE",
    "HM_CHG",
    "BC_MC_CODE",
    "BC_MC_VAL",
    "STONE_AMT",
]


def query_sample_report(
    reader: DatabaseReader,
    partyno: str,
    from_date: str = "",
    to_date: str = "",
    gold_rate3: float = 0.0,
    gold_rate2: float = 0.0,
    limit: int = 25,
    offset: int = 0,
) -> tuple[list[str], list[tuple], int, str]:
    """Compute the VB6-style report rows for a given partyno from SQLite."""
    partyno = partyno.strip()
    if not partyno:
        return list(BASE_REPORT_COLUMNS), [], 0, ""

    conditions = ['s."SALE" = ?']
    params: list[object] = ["N"]

    try:
        num_val = float(partyno)
        conditions.append('(s."PARTYNO" = ? OR CAST(s."PARTYNO" AS TEXT) LIKE ?)')
        params.extend([num_val, f"%{partyno}%"])
    except ValueError:
        conditions.append('CAST(s."PARTYNO" AS TEXT) LIKE ?')
        params.append(f"%{partyno}%")

    from_date = from_date.strip()
    to_date = to_date.strip()
    if from_date:
        conditions.append('substr(COALESCE(s."BILLDT", \'\'), 1, 10) >= ?')
        params.append(from_date[:10])
    if to_date:
        conditions.append('substr(COALESCE(s."BILLDT", \'\'), 1, 10) <= ?')
        params.append(to_date[:10])

    where_sql = "WHERE " + " AND ".join(conditions)

    with closing(reader.connect()) as conn:
        cust_row = conn.execute(
            f"""
            SELECT COALESCE(c."PARTYNAME", '') AS customer_name
            FROM "STOCK" s
            LEFT JOIN "CUSTOMER" c
                ON TRIM(CAST(s."custcode" AS TEXT)) = TRIM(CAST(c."PARTYCODE" AS TEXT))
            {where_sql} AND COALESCE(c."PARTYNAME", '') != ''
            LIMIT 1;
            """,
            params,
        ).fetchone()
        customer_name = cust_row[0] if cust_row else ""

        stock_rows = conn.execute(
            f"""
            SELECT
                s."ITEMNO", s."TAG", s."PCS", s."GRWT", s."NTWT", s."GOLDWT",
                s."DESC1", s."huidno1", s."huidno2", s."custcode",
                im."ITEMNAME", im."MHPCS", im."MHRATE"
            FROM "STOCK" s
            JOIN "ITEM_MAST" im ON TRIM(s."ITEMNO") = TRIM(im."ITEMNO")
            {where_sql}
            ORDER BY im."ITEMNAME", s."TAG";
            """,
            params,
        ).fetchall()

        if not stock_rows:
            return list(BASE_REPORT_COLUMNS), [], 0, customer_name

        custcodes = {str(r["custcode"] or "").strip() for r in stock_rows}
        placeholders = ",".join("?" for _ in custcodes)

        wsmc_map: dict[tuple[str, str], tuple[float, float]] = {}
        for wr in conn.execute(
            f'SELECT "ACT_CODE", "GROUPDESC", "WSPER", "WS_RATE" FROM "CUST_WSMC" WHERE TRIM("ACT_CODE") IN ({placeholders});',
            list(custcodes),
        ).fetchall():
            key = (str(wr["ACT_CODE"] or "").strip(), str(wr["GROUPDESC"] or "").strip().upper())
            wsmc_map[key] = (float(wr["WSPER"] or 0), float(wr["WS_RATE"] or 0))

        stonerate_map: dict[tuple[str, str], float] = {}
        for sr in conn.execute(
            f'SELECT "ACT_CODE", "ITEMNO", "RATE" FROM "CUST_STONERATE" WHERE TRIM("ACT_CODE") IN ({placeholders});',
            list(custcodes),
        ).fetchall():
            key = (str(sr["ACT_CODE"] or "").strip(), str(sr["ITEMNO"] or "").strip().upper())
            stonerate_map[key] = float(sr["RATE"] or 0)

        item_list = list({str(r["ITEMNO"] or "").strip() for r in stock_rows})
        it_ph = ",".join("?" for _ in item_list)
        stone_by_item_tag: dict[tuple[str, object], list[sqlite3.Row]] = {}
        for st in conn.execute(
            f"""
            SELECT ss."ITEMNO", ss."TAG", ss."SCODE", ss."SWT", ss."SPCS",
                   sm."STONEUNIT", sm."dstonegroup3"
            FROM "STOCK_STONE" ss
            JOIN "STONE_MAST" sm ON ss."SCODE" = sm."SITEMNO"
            WHERE ss."SALE" = 'N' AND TRIM(ss."ITEMNO") IN ({it_ph})
            ORDER BY sm."dstonegroup3";
            """,
            item_list,
        ).fetchall():
            k = (str(st["ITEMNO"] or "").strip(), st["TAG"])
            stone_by_item_tag.setdefault(k, []).append(st)

    seen_keys: set[str] = set()
    computed_rows: list[tuple[list[object], list[tuple[object, ...]]]] = []
    max_stones = 0

    for r in stock_rows:
        itemno = str(r["ITEMNO"] or "").strip()
        tag = r["TAG"]
        item_tag = f"{itemno}-{tag}"
        if item_tag in seen_keys:
            continue
        seen_keys.add(item_tag)

        custcode = str(r["custcode"] or "").strip()
        pcs = r["PCS"] or 0
        grwt = float(r["GRWT"] or 0)
        ntwt = float(r["NTWT"] or 0)
        goldwt = float(r["GOLDWT"] or 0)
        ourdesignno = r["DESC1"] or ""
        huid1 = r["huidno1"] or ""
        huid2 = r["huidno2"] or ""
        mhpcs = float(r["MHPCS"] or 0)
        mhrate = float(r["MHRATE"] or 0)

        wsper, ws_rate = wsmc_map.get((custcode, itemno.upper()), (0.0, 0.0))

        vtotal = 0.0
        bc_type = "SMIS22K-NOR" if goldwt > 0 else ""
        bc_mc_code = "SAW_MC" if goldwt > 0 else ""
        bc_wt: object = round(goldwt, 3) if goldwt > 0 else ""
        bc_gold_val: object = ""
        bc_mc_val: object = ""

        if goldwt > 0:
            vwsper_bc = ws_rate - 92.0
            gold_net_wt = round(ntwt - goldwt, 3)
            bg_val = round(goldwt * gold_rate3, 3)
            bc_gold_val = bg_val
            vtotal += bg_val
            if vwsper_bc > 0:
                vmcwt_bc = (goldwt * vwsper_bc) / 100.0
                bm_val = round(vmcwt_bc * gold_rate2, 3)
                bc_mc_val = bm_val
                vtotal += bm_val
        else:
            gold_net_wt = round(ntwt, 3)

        gold_val = round((ntwt - goldwt) * gold_rate3, 4)
        vtotal += gold_val

        vwsper = wsper - 92.0
        vmcwt = ((ntwt - goldwt) * vwsper) / 100.0
        mc_val = round(vmcwt * gold_rate2, 3)
        vtotal += mc_val

        hm_chg = round(mhpcs * mhrate, 3)
        vtotal += hm_chg

        stone_groups: list[tuple[object, ...]] = []
        xstoneamt = 0.0
        st_rows = stone_by_item_tag.get((itemno, tag), [])
        idx = 0
        while idx < len(st_rows):
            vdgroup = str(st_rows[idx]["dstonegroup3"] or "")
            vsitem = str(st_rows[idx]["SCODE"] or "").strip()
            vswt = 0.0
            while idx < len(st_rows) and str(st_rows[idx]["dstonegroup3"] or "") == vdgroup:
                vswt += float(st_rows[idx]["SWT"] or 0)
                idx += 1
            rate = stonerate_map.get((custcode, vsitem.upper()), 0.0)
            st_amt = round(vswt * rate, 2)
            xstoneamt += st_amt
            stone_groups.append(
                (vdgroup, "Default", "Default", "Default", round(vswt, 3), "1", "Taram", st_amt)
            )

        max_stones = max(max_stones, len(stone_groups))
        grand_total = round(vtotal + xstoneamt, 2)

        base_vals = [
            itemno,
            item_tag,
            ourdesignno,
            huid1,
            huid2,
            pcs,
            round(grwt, 3),
            round(ntwt, 3),
            grand_total,
            "GOLD_92",
            "YES",
            "92",
            gold_net_wt,
            gold_val,
            bc_type,
            "92",
            bc_wt,
            bc_gold_val,
            "PMNP",
            mc_val,
            "PHM",
            hm_chg,
            bc_mc_code,
            bc_mc_val,
            round(xstoneamt, 2),
        ]
        computed_rows.append((base_vals, stone_groups))

    cols = list(BASE_REPORT_COLUMNS)
    for s_idx in range(1, max_stones + 1):
        cols.extend(
            [
                f"ST{s_idx}_CODE",
                f"ST{s_idx}_COL2",
                f"ST{s_idx}_COL3",
                f"ST{s_idx}_COL4",
                f"ST{s_idx}_WT",
                f"ST{s_idx}_PCS",
                f"ST{s_idx}_NAME",
                f"ST{s_idx}_AMT",
            ]
        )

    full_rows: list[tuple] = []
    for base_vals, stone_groups in computed_rows:
        row_vals = list(base_vals)
        for s_idx in range(max_stones):
            if s_idx < len(stone_groups):
                row_vals.extend(stone_groups[s_idx])
            else:
                row_vals.extend(["", "", "", "", "", "", "", ""])
        full_rows.append(tuple(row_vals))

    total = len(full_rows)
    paged_rows = full_rows[offset : offset + limit]
    return cols, paged_rows, total, customer_name


def export_sample_report_excel(
    reader: DatabaseReader,
    partyno: str,
    out_path: Path,
    from_date: str = "",
    to_date: str = "",
    gold_rate3: float = 0.0,
    gold_rate2: float = 0.0,
) -> int:
    """Export the full VB6 Sample Report for a partyno to an .xlsx workbook."""
    cols, rows, total, customer_name = query_sample_report(
        reader,
        partyno,
        from_date=from_date,
        to_date=to_date,
        gold_rate3=gold_rate3,
        gold_rate2=gold_rate2,
        limit=1_000_000,
        offset=0,
    )
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sample Report"

    if customer_name:
        ws.append([f"Customer: {customer_name}", f"Party No: {partyno}"])
        ws[1][0].font = Font(bold=True)
        ws[1][1].font = Font(bold=True)

    ws.append(cols)
    header_row_idx = ws.max_row
    header_fill = PatternFill(start_color="E8EAF6", end_color="E8EAF6", fill_type="solid")
    header_font = Font(bold=True, color="1A237E")
    for cell in ws[header_row_idx]:
        cell.fill = header_fill
        cell.font = header_font

    for r in rows:
        ws.append(list(r))

    for col_cells in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max(max_len + 4, 12), 40)

    wb.save(out_path)
    return total
