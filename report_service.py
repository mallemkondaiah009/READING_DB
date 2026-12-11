"""VB6-compatible Packing List report query and 210-column Excel export service."""

from __future__ import annotations

import sqlite3
from contextlib import closing
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from db import DatabaseReader


def _build_packing_list_headers() -> list[str]:
    """Return the exact 210-column headers from the Joy Packing List Excel template."""
    headers = [
        "PurchID",
        "JobID",
        "FGItemCode",
        "JADesignCode",
        "OrnamentPcs",
        "GrossWeight",
        "NetWeight",
        "IGCertificateNum",
        "AddWeight_ItemID",
        "AddWeight_ItemIDWt",
        "AddWtStoneItemID",
        "AddWtStoneQty",
        "PurchaseTotalCost",
        "PTLMetalItemID1",
        "PTLMetalIsPrimary",
        "PTLMetalItemID1TransPur",
        "PTLMetalItemID1Qty",
        "PTLMetalItemID1Value",
        "PTLMetalItemID2",
        "PTLMetalItemID2Qty",
        "PTLMetalItemID2TransPur",
        "PTLMetalItemID2Value",
        "SupplierAddWtItemID",
        "SupplierAddWtTransPurity",
        "SupplierItemGrossWt",
        "SupplierItemValue",
        "ServiceItemID1",
        "ServiceItemID1Value",
        "ServiceItemID2",
        "ServiceItemID2Value",
        "ServiceItemID3",
        "ServiceItemID3Value",
        "ServiceItemID4",
        "ServiceItemID4Value",
        "ServiceItemID5",
        "ServiceItemID5Value",
        "ServiceItemID6",
        "ServiceItemID6Value",
        "ServiceItemID7",
        "ServiceItemID7Value",
        "ServiceItemID8",
        "ServiceItemID8Value",
    ]
    for idx in range(1, 21):
        headers.extend(
            [
                f"PTLStoneItemID{idx}Stone",
                f"PTLStoneItemID{idx}Clarity",
                f"PTLStoneItemID{idx}Color",
                f"PTLStoneItemID{idx}Shape",
                f"PTLStoneItemID{idx}Carat",
                f"PTLStoneItemID{idx}Nos",
                f"PTLStoneItemID{idx}Cut",
                f"PTLStoneItemID{idx}Value",
            ]
        )
    headers.extend(
        [
            "HallMarking",
            "KARIMONYTAGNO",
            "ORN SIZE",
            "ORDER SITE",
            "ORDER REF ID",
            "HUID1",
            "HUID2",
            "VEND DESIGN",
        ]
    )
    return headers


PACKING_LIST_HEADERS = _build_packing_list_headers()

UI_PREVIEW_COLUMNS = [
    "PurchID",
    "JobID",
    "FGItemCode",
    "JADesignCode",
    "OrnamentPcs",
    "GrossWeight",
    "NetWeight",
    "PurchaseTotalCost",
    "PTLMetalItemID1",
    "PTLMetalIsPrimary",
    "PTLMetalItemID1TransPur",
    "PTLMetalItemID1Qty",
    "PTLMetalItemID1Value",
    "SupplierAddWtItemID",
    "SupplierAddWtTransPurity",
    "SupplierItemGrossWt",
    "SupplierItemValue",
    "ServiceItemID1",
    "ServiceItemID1Value",
    "ServiceItemID2",
    "ServiceItemID2Value",
    "ServiceItemID3",
    "ServiceItemID3Value",
    "HUID1",
    "HUID2",
    "HallMarking",
    "KARIMONYTAGNO",
    "ORDER SITE",
    "VEND DESIGN",
]


def _row_get(row: sqlite3.Row, col_map: dict[str, str], name: str, default: object = "") -> object:
    actual = col_map.get(name.lower())
    if actual is None:
        return default
    val = row[actual]
    return default if val is None else val


def _compute_report_records(
    reader: DatabaseReader,
    partyno: str = "",
    billno: str = "",
    rate_custcode: str = "",
    from_date: str = "",
    to_date: str = "",
    gold_rate3: float = 0.0,
    gold_rate2: float = 0.0,
) -> tuple[list[dict], int, str]:
    partyno = partyno.strip()
    billno = billno.strip()
    if not partyno and not billno:
        return [], 0, ""

    conditions: list[str] = []
    params: list[object] = []

    if partyno:
        try:
            num_val = float(partyno)
            conditions.append(
                '(s."PARTYNO" = ? OR TRIM(CAST(s."custcode" AS TEXT)) = ? OR CAST(s."PARTYNO" AS TEXT) LIKE ?)'
            )
            params.extend([num_val, partyno, f"%{partyno}%"])
        except ValueError:
            conditions.append(
                '(TRIM(CAST(s."custcode" AS TEXT)) = ? OR CAST(s."PARTYNO" AS TEXT) LIKE ?)'
            )
            params.extend([partyno, f"%{partyno}%"])

    if billno:
        conditions.append('TRIM(CAST(s."BILLNO" AS TEXT)) = ?')
        params.append(billno)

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

        im_cols = {r[1].lower(): r[1] for r in conn.execute('PRAGMA table_info("ITEM_MAST");').fetchall()}
        im_select = ", ".join(
            f'im."{im_cols[c]}" AS "_im_{c}"' if c in im_cols else f"NULL AS \"_im_{c}\""
            for c in ("itemname", "mhpcs", "mhrate")
        )
        order_expr = f'im."{im_cols["itemname"]}", s."TAG"' if "itemname" in im_cols else 's."ITEMNO", s."TAG"'

        stock_rows = conn.execute(
            f"""
            SELECT s.*, {im_select}
            FROM "STOCK" s
            JOIN "ITEM_MAST" im ON TRIM(s."ITEMNO") = TRIM(im."ITEMNO")
            {where_sql}
            ORDER BY {order_expr};
            """,
            params,
        ).fetchall()

        if not stock_rows:
            return [], 0, customer_name

        stock_col_map = {k.lower(): k for k in stock_rows[0].keys()}

        rate_custcode = rate_custcode.strip()
        custcodes = {str(_row_get(r, stock_col_map, "custcode", "")).strip() for r in stock_rows}
        if rate_custcode:
            custcodes.add(rate_custcode)
        placeholders = ",".join("?" for _ in custcodes)

        wsmc_map: dict[tuple[str, str], tuple[float, float, float, str, str, float]] = {}
        wsmc_rows = conn.execute(
            f'SELECT * FROM "CUST_WSMC" WHERE TRIM("ACT_CODE") IN ({placeholders});',
            list(custcodes),
        ).fetchall()
        if wsmc_rows:
            wsmc_col_map = {k.lower(): k for k in wsmc_rows[0].keys()}
            for wr in wsmc_rows:
                act_code = str(_row_get(wr, wsmc_col_map, "ACT_CODE", "")).strip()
                item_key = str(
                    _row_get(wr, wsmc_col_map, "GROUPDESC", "")
                    or _row_get(wr, wsmc_col_map, "ITEMNO", "")
                ).strip().upper()
                bcmc_val = float(
                    _row_get(wr, wsmc_col_map, "BCMC", 0.0)
                    or _row_get(wr, wsmc_col_map, "BC_MC", 0.0)
                )
                wsmc_map[(act_code, item_key)] = (
                    float(_row_get(wr, wsmc_col_map, "WSPER", 0.0)),
                    float(_row_get(wr, wsmc_col_map, "WS_RATE", 0.0)),
                    float(_row_get(wr, wsmc_col_map, "MAKING_RATE", 0.0)),
                    str(_row_get(wr, wsmc_col_map, "MAKING_GR_NT", "")).strip().upper(),
                    str(_row_get(wr, wsmc_col_map, "WS_GR_NT", "")).strip().upper(),
                    bcmc_val,
                )

        stonerate_map: dict[tuple[str, str], float] = {}
        for sr in conn.execute(
            f'SELECT "ACT_CODE", "ITEMNO", "RATE" FROM "CUST_STONERATE" WHERE TRIM("ACT_CODE") IN ({placeholders});',
            list(custcodes),
        ).fetchall():
            key = (str(sr["ACT_CODE"] or "").strip(), str(sr["ITEMNO"] or "").strip().upper())
            stonerate_map[key] = float(sr["RATE"] or 0)

        has_param = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='PARAM';"
        ).fetchone()
        joy_hm_rate = 0.0
        if has_param:
            param_rows = conn.execute('SELECT * FROM "PARAM" LIMIT 1;').fetchall()
            if param_rows:
                p_col_map = {k.lower(): k for k in param_rows[0].keys()}
                joy_hm_rate = float(_row_get(param_rows[0], p_col_map, "Joy_HM_rate", 0.0))

        sm_cols = {r[1].lower(): r[1] for r in conn.execute('PRAGMA table_info("STONE_MAST");').fetchall()}
        joy_stone_col = (
            sm_cols.get("joy_stone_code")
            or sm_cols.get("joynewcode")
            or sm_cols.get("joycode")
        )
        joy_chakri_col = sm_cols.get("joy_stone_code_chakri")
        joy_select = f'sm."{joy_stone_col}" AS "JOYSTONE"' if joy_stone_col else 'NULL AS "JOYSTONE"'
        joy_chakri_select = (
            f'sm."{joy_chakri_col}" AS "JOYSTONE_CHAKRI"'
            if joy_chakri_col
            else 'NULL AS "JOYSTONE_CHAKRI"'
        )

        item_list = list({str(r["ITEMNO"] or "").strip() for r in stock_rows})
        it_ph = ",".join("?" for _ in item_list)
        stone_by_item_tag: dict[tuple[str, object], list[sqlite3.Row]] = {}
        for st in conn.execute(
            f"""
            SELECT ss."ITEMNO", ss."TAG", ss."SCODE", ss."SWT", ss."SPCS",
                   sm."STONEUNIT", sm."dstonegroup3", {joy_select}, {joy_chakri_select}
            FROM "STOCK_STONE" ss
            JOIN "STONE_MAST" sm ON ss."SCODE" = sm."SITEMNO"
            WHERE TRIM(ss."ITEMNO") IN ({it_ph})
            ORDER BY sm."dstonegroup3";
            """,
            item_list,
        ).fetchall():
            k = (str(st["ITEMNO"] or "").strip(), st["TAG"])
            stone_by_item_tag.setdefault(k, []).append(st)

    seen_keys: set[str] = set()
    records: list[dict] = []
    max_stones = 0
    stone_freq: dict[str, int] = {}
    stone_order_key: dict[str, tuple[str, str]] = {}

    for r in stock_rows:
        itemno = str(_row_get(r, stock_col_map, "ITEMNO", "")).strip()
        tag = _row_get(r, stock_col_map, "TAG", "")
        item_tag = f"{itemno}-{tag}"
        if item_tag in seen_keys:
            continue
        seen_keys.add(item_tag)

        custcode = rate_custcode or str(_row_get(r, stock_col_map, "custcode", "")).strip()
        pcs = _row_get(r, stock_col_map, "PCS", 0)
        grwt = float(_row_get(r, stock_col_map, "GRWT", 0.0))
        ntwt = float(_row_get(r, stock_col_map, "NTWT", 0.0))
        goldwt = float(_row_get(r, stock_col_map, "GOLDWT", 0.0))
        ourdesignno = _row_get(r, stock_col_map, "DESC1", "")
        vend_design = str(_row_get(r, stock_col_map, "VEND DESIGN", "") or "").strip()
        if not vend_design:
            design_code = str(_row_get(r, stock_col_map, "DESIGNCODE", "")).strip()
            design_no = _row_get(r, stock_col_map, "DESIGNNO", "")
            vend_design = (
                f"{design_code}-{design_no}"
                if design_code and design_no not in ("", 0, None)
                else (design_code or _row_get(r, stock_col_map, "DESC2", ""))
            )
        huid1 = _row_get(r, stock_col_map, "huidno1", "")
        huid2 = _row_get(r, stock_col_map, "huidno2", "")
        mhpcs = float(_row_get(r, stock_col_map, "_im_mhpcs", 0.0))
        mhrate = float(_row_get(r, stock_col_map, "_im_mhrate", 0.0))

        stone_groups_by_code: dict[str, tuple[object, ...]] = {}
        stone_rates_by_code: dict[str, float] = {}
        xstoneamt = 0.0
        total_stone_carats = 0.0
        st_rows = sorted(
            stone_by_item_tag.get((itemno, tag), []),
            key=lambda sr: (str(sr["dstonegroup3"] or ""), str(sr["SCODE"] or "").strip().upper()),
        )
        has_chakri_or_polki = any(
            str(sr["SCODE"] or "").strip().upper() in ("CK", "CKP", "P")
            for sr in st_rows
        )
        idx = 0
        while idx < len(st_rows):
            row_scode = str(st_rows[idx]["SCODE"] or "").strip().upper()
            dgroup3 = str(st_rows[idx]["dstonegroup3"] or "")
            if has_chakri_or_polki:
                joy_stone_code = (
                    str(st_rows[idx]["JOYSTONE_CHAKRI"] or "").strip()
                    or str(st_rows[idx]["JOYSTONE"] or "").strip()
                    or row_scode
                )
            else:
                joy_stone_code = str(st_rows[idx]["JOYSTONE"] or "").strip() or row_scode
            vswt = 0.0
            vspcs = 0
            st_amt = 0.0
            rate = stonerate_map.get((custcode, row_scode), 0.0)
            while idx < len(st_rows) and str(st_rows[idx]["SCODE"] or "").strip().upper() == row_scode:
                row_wt = float(st_rows[idx]["SWT"] or 0)
                row_pcs = int(st_rows[idx]["SPCS"] or 0)
                vswt += row_wt
                vspcs += row_pcs
                st_amt += row_wt * rate
                idx += 1
            total_stone_carats += vswt
            st_amt = round(st_amt, 2)
            xstoneamt += st_amt
            cut_val = (
                "ANMOL"
                if (joy_stone_code.upper().endswith("RC") or row_scode in ("CK", "CKP", "P"))
                else "DEFAULT"
            )
            stone_groups_by_code[row_scode] = (
                joy_stone_code,
                "DEFAULT",
                "DEFAULT",
                "DEFAULT",
                round(vswt, 3),
                vspcs or 1,
                cut_val,
                st_amt,
            )
            stone_rates_by_code[row_scode] = rate
            stone_freq[row_scode] = stone_freq.get(row_scode, 0) + 1
            stone_order_key.setdefault(row_scode, (dgroup3, row_scode))

        # OLD FORMAT.xls + BC WT (STOCK.GOLDWT = Backchain Weight):
        # STOCK.GRWT includes GOLDWT, so GrossWeight (without BC) = GRWT - GOLDWT
        # NetWeight = GrossWeight - SUM(StoneCarats) / 5
        # R (PTLMetalItemID1Value) uses 92% rate in all rows (gold_rate2 or gold_rate3 * 0.92)
        eff_92_rate = gold_rate2 if gold_rate2 > 0 else round(gold_rate3 * 0.92, 4)
        calc_grwt = round(grwt - goldwt, 3)
        calc_ntwt = round(calc_grwt - (total_stone_carats / 5.0), 3)
        gold_net_wt = calc_ntwt
        gold_val = round(gold_net_wt * eff_92_rate, 4)
        vtotal = gold_val

        wsper, _ws_rate, making_rate, making_gr_nt, ws_gr_nt, bcmc = wsmc_map.get(
            (custcode, itemno.upper()), (0.0, 0.0, 0.0, "", "", 0.0)
        )

        # Backchain (BC WT = STOCK.GOLDWT > 0):
        # Z = BC_WT * GoldRate, AF = BC_WT * BCMC (default 300)
        bc_type = "SMIS22K-NOR" if goldwt > 0 else None
        bc_purity = 92 if goldwt > 0 else None
        bc_wt = round(goldwt, 3) if goldwt > 0 else None
        bc_gold_val = None
        bc_mc_code = "SAW_MC" if goldwt > 0 else None
        bc_mc_val = None
        bc_mc_rate = bcmc if bcmc > 0.0 else 300.0

        if goldwt > 0:
            bc_gold_val = round(goldwt * gold_rate3, 4)
            bc_mc_val = round(goldwt * bc_mc_rate, 3)
            vtotal += bc_gold_val + bc_mc_val

        # Making (AB / ServiceItemID1Value):
        # 1) If CUST_WSMC.WSPER > 92 -> (base_wt * (WSPER - 92)%) * GoldRate (gold_rate3)
        # 2) Else if CUST_WSMC.MAKING_RATE > 0 -> base_wt * MAKING_RATE
        # 3) Else -> NetWeight * 300
        if wsper > 92.0:
            ws_base_wt = calc_grwt if ws_gr_nt == "GR WT" else gold_net_wt
            mc_val = round((ws_base_wt * ((wsper - 92.0) / 100.0)) * gold_rate3, 4)
        elif making_rate > 0.0:
            mc_base_wt = calc_grwt if making_gr_nt == "GR WT" else gold_net_wt
            mc_val = round(mc_base_wt * making_rate, 4)
        else:
            mc_val = round(gold_net_wt * 300.0, 2)
        vtotal += mc_val

        # PHM = STOCK.PCS * PARAM.Joy_HM_rate (fallback to MHPCS * MHRATE)
        if joy_hm_rate > 0.0:
            hm_chg = round(float(pcs or 1) * joy_hm_rate, 3)
        else:
            hm_chg = round(mhpcs * mhrate, 3)
        vtotal += hm_chg

        grand_total = round(vtotal + xstoneamt, 2)

        records.append(
            {
                "PurchID": None,
                "JobID": None,
                "FGItemCode": None,
                "JADesignCode": None,
                "OrnamentPcs": 1,
                "GrossWeight": round(grwt, 3),
                "NetWeight": round(grwt - (total_stone_carats / 5.0), 3),
                "IGCertificateNum": None,
                "AddWeight_ItemID": None,
                "PurchaseTotalCost": grand_total,
                "PTLMetalItemID1": "GOLD_92",
                "PTLMetalIsPrimary": "YES",
                "PTLMetalItemID1TransPur": 92,
                "PTLMetalItemID1Qty": gold_net_wt,
                "PTLMetalItemID1Value": gold_val,
                "SupplierAddWtItemID": bc_type,
                "SupplierAddWtTransPurity": bc_purity,
                "SupplierItemGrossWt": bc_wt,
                "SupplierItemValue": bc_gold_val,
                "ServiceItemID1": "PMNP",
                "ServiceItemID1Value": mc_val,
                "ServiceItemID2": "PHM",
                "ServiceItemID2Value": hm_chg,
                "ServiceItemID3": bc_mc_code,
                "ServiceItemID3Value": bc_mc_val,
                "HUID1": huid1,
                "HUID2": huid2,
                "HallMarking": "YES",
                "KARIMONYTAGNO": tag,
                "ORDER SITE": ourdesignno,
                "VEND DESIGN": vend_design,
                "stones_by_code": stone_groups_by_code,
                "stone_rates_by_code": stone_rates_by_code,
                "_goldwt": goldwt,
                "_wsper": wsper,
                "_making_rate": making_rate,
                "_ws_gr_nt": ws_gr_nt,
                "_making_gr_nt": making_gr_nt,
                "_bc_mc_rate": bc_mc_rate,
            }
        )

    # Align each stone code to a consistent slot across all rows (common stones first)
    ordered_codes = sorted(
        stone_freq.keys(),
        key=lambda sc: (-stone_freq[sc], stone_order_key[sc]),
    )[:20]
    max_stones = len(ordered_codes)
    for rec in records:
        s_map = rec.pop("stones_by_code")
        r_map = rec.pop("stone_rates_by_code")
        rec["stones"] = [s_map[sc] if sc in s_map else None for sc in ordered_codes]
        rec["stone_rates"] = [r_map.get(sc, 0.0) for sc in ordered_codes]

    return records, max_stones, customer_name


def _build_210_values_row(rec: dict) -> list[object]:
    """Build a 210-column row of computed values matching PACKING_LIST_HEADERS."""
    row: list[object] = [""] * len(PACKING_LIST_HEADERS)
    row[0] = rec["PurchID"] or ""
    row[1] = rec["JobID"] or ""
    row[2] = rec["FGItemCode"] or ""
    row[3] = rec["JADesignCode"] or ""
    row[4] = rec["OrnamentPcs"]
    row[5] = rec["GrossWeight"]
    row[6] = rec["NetWeight"]
    row[7] = rec["IGCertificateNum"] or ""
    row[8] = rec["AddWeight_ItemID"] or ""
    row[12] = rec["PurchaseTotalCost"]
    row[13] = rec["PTLMetalItemID1"]
    row[14] = rec["PTLMetalIsPrimary"]
    row[15] = rec["PTLMetalItemID1TransPur"]
    row[16] = rec["PTLMetalItemID1Qty"]
    row[17] = rec["PTLMetalItemID1Value"]
    row[22] = rec["SupplierAddWtItemID"] or ""
    row[23] = rec["SupplierAddWtTransPurity"] or ""
    row[24] = rec["SupplierItemGrossWt"] or ""
    row[25] = rec["SupplierItemValue"] or ""
    row[26] = rec["ServiceItemID1"]
    row[27] = rec["ServiceItemID1Value"]
    row[28] = rec["ServiceItemID2"]
    row[29] = rec["ServiceItemID2Value"]
    row[30] = rec["ServiceItemID3"] or ""
    row[31] = rec["ServiceItemID3Value"] or ""

    for s_idx, st in enumerate(rec["stones"][:20]):
        if st is not None:
            base = 42 + s_idx * 8
            row[base : base + 8] = list(st)

    row[202] = rec["HallMarking"]
    row[203] = rec["KARIMONYTAGNO"]
    row[205] = rec["ORDER SITE"] or ""
    row[207] = rec["HUID1"] or ""
    row[208] = rec["HUID2"] or ""
    row[209] = rec["VEND DESIGN"] or ""
    return row


def get_gst_percentage(reader: DatabaseReader) -> float:
    """Return GST percentage from PARAM.GST_per (defaults to 3.0 if unavailable)."""
    if not reader.exists():
        return 3.0
    with closing(reader.connect()) as conn:
        has_param = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type='table' AND name='PARAM';"
        ).fetchone()
        if not has_param:
            return 3.0
        row = conn.execute('SELECT * FROM "PARAM" LIMIT 1;').fetchone()
        if not row:
            return 3.0
        p_col_map = {k.lower(): k for k in row.keys()}
        gst_per = float(_row_get(row, p_col_map, "GST_per", 0.0) or 0.0)
        return gst_per if gst_per > 0.0 else 3.0


def query_sample_report(
    reader: DatabaseReader,
    partyno: str = "",
    billno: str = "",
    rate_custcode: str = "",
    from_date: str = "",
    to_date: str = "",
    gold_rate3: float = 0.0,
    gold_rate2: float = 0.0,
    limit: int = 25,
    offset: int = 0,
) -> tuple[list[str], list[tuple], int, str]:
    """Return all 210 Packing List columns and paged rows for the UI table view."""
    records, _, customer_name = _compute_report_records(
        reader,
        partyno=partyno,
        billno=billno,
        rate_custcode=rate_custcode,
        from_date=from_date,
        to_date=to_date,
        gold_rate3=gold_rate3,
        gold_rate2=gold_rate2,
    )
    total = len(records)
    paged_rows = [tuple(_build_210_values_row(rec)) for rec in records[offset : offset + limit]]
    return list(PACKING_LIST_HEADERS), paged_rows, total, customer_name


def export_sample_report_excel(
    reader: DatabaseReader,
    partyno: str = "",
    out_path: Path | None = None,
    billno: str = "",
    rate_custcode: str = "",
    from_date: str = "",
    to_date: str = "",
    gold_rate3: float = 0.0,
    gold_rate2: float = 0.0,
) -> int:
    """Export the exact 210-column Packing List .xlsx workbook with live Excel formulas."""
    assert out_path is not None
    records, _, _ = _compute_report_records(
        reader,
        partyno=partyno,
        billno=billno,
        rate_custcode=rate_custcode,
        from_date=from_date,
        to_date=to_date,
        gold_rate3=gold_rate3,
        gold_rate2=gold_rate2,
    )
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PACKING LIST"

    ws.append(PACKING_LIST_HEADERS)
    thin_side = Side(style="thin", color="CFD8DC")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_fill = PatternFill(start_color="E8EAF6", end_color="E8EAF6", fill_type="solid")
    header_font = Font(bold=True, color="1A237E", size=11)
    header_align = Alignment(horizontal="center", vertical="center")
    even_fill = PatternFill(start_color="F8F9FA", end_color="F8F9FA", fill_type="solid")

    ws.row_dimensions[1].height = 26
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_align
        cell.border = cell_border

    carat_cols = [get_column_letter(43 + i * 8 + 4) for i in range(20)]
    stone_val_cols = [get_column_letter(43 + i * 8 + 7) for i in range(20)]

    for row_idx, rec in enumerate(records, start=2):
        row = [None] * len(PACKING_LIST_HEADERS)
        row[0] = rec["PurchID"]
        row[1] = rec["JobID"]
        row[2] = rec["FGItemCode"]
        row[3] = rec["JADesignCode"]
        row[4] = rec["OrnamentPcs"]
        row[5] = rec["GrossWeight"]

        # NetWeight = GrossWeight - SUM(StoneCarats)/5  (OLD .xls: =K5-(Y5+...)/5)
        carat_sum_expr = "+".join(f"{col}{row_idx}" for col in carat_cols)
        row[6] = f"=F{row_idx}-({carat_sum_expr})/5"
        row[7] = None
        row[8] = None

        # PurchaseTotalCost = MetalValue + Making + HM + populated StoneValues (+ Backchain Z & AF when With BC)
        active_stone_cols = [
            stone_val_cols[s_idx]
            for s_idx, st in enumerate(rec["stones"][:20])
            if st is not None
        ]
        cost_terms = [
            f"R{row_idx}",
            f"AB{row_idx}",
            f"AD{row_idx}",
            *[f"{col}{row_idx}" for col in active_stone_cols],
        ]
        if rec["_goldwt"] > 0:
            cost_terms.extend([f"Z{row_idx}", f"AF{row_idx}"])
        row[12] = "=" + "+".join(cost_terms)

        eff_92_rate = gold_rate2 if gold_rate2 > 0 else round(gold_rate3 * 0.92, 4)
        row[13] = rec["PTLMetalItemID1"]
        row[14] = rec["PTLMetalIsPrimary"]
        row[15] = rec["PTLMetalItemID1TransPur"]
        row[16] = f"=G{row_idx}-Y{row_idx}" if rec["_goldwt"] > 0 else f"=G{row_idx}"
        row[17] = f"=Q{row_idx}*{eff_92_rate}"

        if rec["_goldwt"] > 0:
            row[22] = rec["SupplierAddWtItemID"]
            row[23] = rec["SupplierAddWtTransPurity"]
            row[24] = rec["SupplierItemGrossWt"]
            row[25] = f"=Y{row_idx}*{gold_rate3}"

        # ServiceItemID1Value (AB): WSPER > 92 -> %, else MAKING_RATE > 0 -> per-gram, else Q*300
        row[26] = rec["ServiceItemID1"]
        wsper = rec["_wsper"]
        making_rate = rec["_making_rate"]
        gr_expr = f"(F{row_idx}-Y{row_idx})" if rec["_goldwt"] > 0 else f"F{row_idx}"
        if wsper > 92.0:
            base_expr = gr_expr if rec["_ws_gr_nt"] == "GR WT" else f"Q{row_idx}"
            row[27] = f"=({base_expr}*({wsper}-92)%)*{gold_rate3}"
        elif making_rate > 0.0:
            base_expr = gr_expr if rec["_making_gr_nt"] == "GR WT" else f"Q{row_idx}"
            row[27] = f"={base_expr}*{making_rate}"
        else:
            row[27] = f"=Q{row_idx}*300"

        row[28] = rec["ServiceItemID2"]
        row[29] = rec["ServiceItemID2Value"]

        if rec["_goldwt"] > 0:
            row[30] = rec["ServiceItemID3"]
            row[31] = f"=Y{row_idx}*{rec['_bc_mc_rate']}"

        for s_idx, (st, s_rate) in enumerate(zip(rec["stones"][:20], rec["stone_rates"][:20])):
            if st is not None:
                base = 42 + s_idx * 8
                row[base : base + 7] = list(st[:7])
                c_col = get_column_letter(base + 5)
                row[base + 7] = f"={c_col}{row_idx}*{s_rate}"

        row[202] = rec["HallMarking"]
        row[203] = rec["KARIMONYTAGNO"]
        row[205] = rec["ORDER SITE"] or None
        row[207] = rec["HUID1"] or None
        row[208] = rec["HUID2"] or None
        row[209] = rec["VEND DESIGN"] or None
        ws.append(row)

        ws.row_dimensions[row_idx].height = 20
        is_even = row_idx % 2 == 1
        for cell in ws[row_idx]:
            cell.border = cell_border
            if is_even:
                cell.fill = even_fill

    # Auto-fit column widths so headers and values are not clipped
    for col_idx, header_name in enumerate(PACKING_LIST_HEADERS, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = len(str(header_name or ""))
        for r_idx in range(2, len(records) + 2):
            val = ws.cell(r_idx, col_idx).value
            if val is not None and not (isinstance(val, str) and val.startswith("=")):
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 32)

    ws.freeze_panes = "A2"
    last_col = get_column_letter(len(PACKING_LIST_HEADERS))
    last_row = max(1, len(records) + 1)
    ws.auto_filter.ref = f"A1:{last_col}{last_row}"

    wb.save(out_path)
    return len(records)
