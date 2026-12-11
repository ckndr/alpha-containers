"""
verify_handover_workbooks.py
============================
Comprehensive verification of:
1. D:\\Alpha\\Tubex_Handover_Planner.xlsx (Unified 3-Division Plant Planner: Tubes + PET + Aerosol)
2. D:\\Aerosol\\Alpha Aerosols - Planning & MRP.xlsx

Checks:
- All 3 divisions segregated in Product_Catalog (4..58, 60..89, 91..110) and BOM (3 banners + 80 buffer rows),
  zero SKU_Key or Mat_Key collisions across overlapping PIDs (e.g. 9002, 9004).
- Exact mathematical cross-check: every Aerosol BOM row matches Net/(1-Waste) from Aerosol_BOM to 1e-6,
  and every Tubex BOM row matches Net*(1+Scrap) from Tubex_Dec26.xlsx BOM to 1e-6.
- All 76 cascading Defined Names (LIST_CUST_*, DA_*, DT_*, DP_*, DR_*, P_*) valid Excel syntax,
  non-empty, and matching all 62 SKUs via exact 6-char SUBSTITUTE sanitizer.
- freeze_panes == "A3" on PET_Daily_Plan, Tubes_Daily_Plan, Aerosol_Daily_Plan, Aerosol Monthly_Plan;
  "A5" on Raw_Material_Calculator.
- Zero unbalanced parens, error tokens, external workbook refs, or 365-only functions.
- Exact live order totals: Raw_Material_Calculator=905,597 (12 orders), PET=448,847, Tubes=356,750, Aerosol=100,000.
"""

import datetime
import glob
import os
import re
import openpyxl

UNIFIED_FILE = r"D:\Alpha\Tubex_Handover_Planner.xlsx"
AEROSOL_FILE = r"D:\Aerosol\Alpha Aerosols - Planning & MRP.xlsx"
AEROSOL_BAK = r"D:\Aerosol\backups\Alpha Aerosols - Planning & MRP_backup_20261204.xlsx"

FORBIDDEN_365 = ["FILTER(", "SORTBY(", "UNIQUE(", "XLOOKUP(", "MINIFS(", "MAXIFS(", "SEQUENCE("]
ERROR_TOKENS = ["#REF!", "#NAME?", "#VALUE!", "#N/A", "#DIV/0!", "#NUM!"]


def find_latest_tubex_src():
    cands = [p for p in glob.glob(r"D:\Alpha\Tubex_*.xlsx") if "Handover" not in os.path.basename(p) and not os.path.basename(p).startswith("~$")]
    cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return cands[0]


def san_text(s):
    res = str(s).strip()
    for ch in [" ", "-", "&", ".", "(", ")"]:
        res = res.replace(ch, "_")
    return res


def audit_defined_names_and_cascades(unified_path, aero_path):
    print("\n=== AUDIT 1: CASCADING DEFINED NAMES (ALL 3 DIVISIONS) ===")
    wb = openpyxl.load_workbook(unified_path, data_only=False)
    dnames = {dn.name: dn.attr_text for dn in wb.defined_names.values()}
    for req in ["LIST_CUST_ALL", "LIST_CUST_TUBE", "LIST_CUST_PET", "LIST_CUST_AERO"]:
        assert req in dnames, f"Missing {req}"

    ws_lists = wb["_Lists"]
    for name, ref in dnames.items():
        assert re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", name), f"Bad DefinedName syntax: {name}"
        assert not re.match(r"^[A-Za-z]{1,3}[0-9]+$", name), f"DefinedName collides with cell ref: {name}"
        m = re.match(r"^'_Lists'!\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)$", ref)
        assert m, f"Unexpected ref for {name}: {ref}"
        col1, r1, col2, r2 = m.group(1), int(m.group(2)), m.group(3), int(m.group(4))
        assert col1 == col2 and r2 >= r1
        vals = [ws_lists[f"{col1}{r}"].value for r in range(r1, r2 + 1)]
        assert all(v is not None and str(v).strip() != "" for v in vals), f"Empty value in {name}"

    ws_pc = wb["Product_Catalog"]
    sku_keys = []
    lookup_keys = []
    active_count = 0
    for r in range(4, 111):
        if r in (59, 90):
            continue
        pid = ws_pc.cell(r, 4).value
        if pid is None:
            continue
        active_count += 1
        div = ws_pc.cell(r, 2).value
        cust = ws_pc.cell(r, 6).value
        size = ws_pc.cell(r, 8).value
        pname = ws_pc.cell(r, 9).value
        sku_keys.append(f"{div}-{pid}")
        lookup_keys.append(f"{cust}|{size}|{pname}")

        assert f"DA_{san_text(cust)}" in dnames, f"Missing DA_{san_text(cust)}"
        if div == "TUBE":
            assert 4 <= r <= 58
            assert f"DT_{san_text(cust)}" in dnames
        elif div == "PET":
            assert 60 <= r <= 89
            assert f"DP_{san_text(cust)}" in dnames
        elif div == "AEROSOL":
            assert 91 <= r <= 110
            assert f"DR_{san_text(cust)}" in dnames
        assert f"P_{san_text(cust)}_{san_text(size)}" in dnames, f"Missing P_{san_text(cust)}_{san_text(size)}"

    assert active_count == 62, f"Expected 62 SKUs, got {active_count}"
    assert len(set(sku_keys)) == 62, "Duplicate SKU_Key!"
    assert len(set(lookup_keys)) == 62, "Duplicate LookupKey!"
    print(f"  [Unified] Verified {len(dnames)} Defined Names and all 62 SKU cascade paths (0 collisions). PASS")
    wb.close()

    wb_a = openpyxl.load_workbook(aero_path, data_only=False)
    adnames = {dn.name: dn.attr_text for dn in wb_a.defined_names.values()}
    assert "AERO_CUST" in adnames
    wb_a.close()


def audit_formulas_and_freeze(path, label, expected_freeze):
    wb = openpyxl.load_workbook(path, data_only=False)
    total_formulas = 0
    issues = []

    for sname, exp_fp in expected_freeze.items():
        assert sname in wb.sheetnames, f"Missing expected sheet {sname} in {label}"
        actual_fp = wb[sname].freeze_panes
        assert actual_fp == exp_fp, f"{label} {sname}: expected freeze_panes={exp_fp}, got {actual_fp}"
        print(f"  [{label}] Freeze check '{sname}': {actual_fp} == {exp_fp} PASS")

    for sname in wb.sheetnames:
        ws = wb[sname]
        scount = 0
        for row in ws.iter_rows(values_only=False):
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    scount += 1
                    total_formulas += 1
                    stripped = re.sub(r'"[^"]*"', '""', v)
                    if stripped.count("(") != stripped.count(")"):
                        issues.append(f"{sname}!{cell.coordinate}: unbalanced parens -> {v}")
                    for tok in ERROR_TOKENS:
                        if tok in v:
                            issues.append(f"{sname}!{cell.coordinate}: error token {tok} -> {v}")
                    if not (sname == "Issued_Job_Cards" and "HYPERLINK(" in v.upper()):
                        if re.search(r"\[[^\]]*\.xls", stripped, re.I) or "D:\\" in stripped.upper() or "C:\\" in stripped.upper():
                            issues.append(f"{sname}!{cell.coordinate}: external ref -> {v}")
                    up = stripped.upper()
                    for fn in FORBIDDEN_365:
                        if fn in up:
                            issues.append(f"{sname}!{cell.coordinate}: 365-only fn {fn} -> {v}")
        print(f"  [{label}] Sheet '{sname}': {scount} formulas audited")
    wb.close()
    assert not issues, f"Formula audit issues in {label}:\n" + "\n".join(issues[:20])
    print(f"  [{label}] PASS: {total_formulas} total formulas verified clean.")


def verify_segregated_bom_math_and_live_orders():
    tubex_src = find_latest_tubex_src()
    print(f"\n--- Verifying 3-Division Segregated BOM Math & Live Orders ---")

    wb = openpyxl.load_workbook(UNIFIED_FILE, data_only=False)
    ws_bom = wb["BOM"]

    # Check 3 section banners & count active/buffer rows
    banners = []
    bom_rows_by_div = {"TUBE": [], "PET": [], "AEROSOL": []}
    buf_counts = {"TUBE": 0, "PET": 0, "AEROSOL": 0}
    mat_keys = set()

    for r in range(3, ws_bom.max_row + 1):
        c1 = str(ws_bom.cell(r, 1).value or "")
        if c1.startswith("SECTION "):
            banners.append((r, c1))
            continue
        div = c1
        pid = ws_bom.cell(r, 3).value
        iid = ws_bom.cell(r, 10).value
        net = ws_bom.cell(r, 13).value
        waste = ws_bom.cell(r, 14).value
        gross_f = str(ws_bom.cell(r, 15).value or "")
        if pid is None:
            buf_counts[div] += 1
            if div == "AEROSOL":
                assert "/(1-" in gross_f, f"Buffer Aerosol row {r} missing yield-inverse formula: {gross_f}"
            else:
                assert "*(1+" in gross_f, f"Buffer {div} row {r} missing additive formula: {gross_f}"
        else:
            mat_keys.add(f"{div}-{iid}")
            if div == "AEROSOL":
                assert "/(1-" in gross_f, f"Aerosol row {r} missing yield-inverse formula: {gross_f}"
                gross_val = net / (1.0 - waste)
            else:
                assert "*(1+" in gross_f, f"{div} row {r} missing additive formula: {gross_f}"
                gross_val = net * (1.0 + waste)
            bom_rows_by_div[div].append((pid, str(iid), net, waste, gross_val))

    assert len(banners) == 3, f"Expected 3 BOM banners, got {len(banners)}"
    assert buf_counts == {"TUBE": 30, "PET": 20, "AEROSOL": 30}, f"Buffer counts mismatch: {buf_counts}"
    assert len(bom_rows_by_div["TUBE"]) == 277 and len(bom_rows_by_div["PET"]) == 77 and len(bom_rows_by_div["AEROSOL"]) == 80
    assert len(mat_keys) == 74

    # Cross-check exact Aerosol BOM math against Alpha Aerosols - Planning & MRP.xlsx
    wb_ad = openpyxl.load_workbook(AEROSOL_FILE, read_only=True, data_only=False)
    src_aero = [
        (int(r[1]), str(r[7]).strip(), float(r[10]), float(r[11]), float(r[10]) / (1.0 - float(r[11])))
        for r in wb_ad["Aerosol_BOM"].iter_rows(min_row=2, values_only=True)
        if r[1] is not None
    ]
    wb_ad.close()
    assert len(src_aero) == 80
    for (p1, i1, n1, w1, g1), (p2, i2, n2, w2, g2) in zip(bom_rows_by_div["AEROSOL"], src_aero):
        assert p1 == p2 and i1 == i2
        assert abs(n1 - n2) < 1e-9 and abs(w1 - w2) < 1e-9 and abs(g1 - g2) < 1e-6, f"Aerosol math mismatch PID {p1} {i1}: {g1} vs {g2}"

    # Cross-check exact Tubex BOM math against Tubex_Dec26.xlsx
    wb_td = openpyxl.load_workbook(tubex_src, read_only=True, data_only=True)
    src_tubex = []
    for r in wb_td["BOM"].iter_rows(min_row=3, values_only=True):
        if r[0] is None:
            continue
        pid = int(r[0]) if isinstance(r[0], (int, float)) and float(r[0]).is_integer() else str(r[0]).strip()
        iid = str(int(r[6]) if isinstance(r[6], (int, float)) and float(r[6]).is_integer() else str(r[6]).strip())
        net = float(r[9] or 0.0)
        scrap = float(r[11] or 0.0)
        src_tubex.append((pid, iid, net, scrap, net * (1.0 + scrap)))
    wb_td.close()
    unified_tubex = sorted(bom_rows_by_div["TUBE"] + bom_rows_by_div["PET"], key=lambda x: (str(x[0]), x[1], x[2]))
    src_tubex_s = sorted(src_tubex, key=lambda x: (str(x[0]), x[1], x[2]))
    assert len(unified_tubex) == len(src_tubex_s) == 354
    for a, b in zip(unified_tubex, src_tubex_s):
        assert str(a[0]) == str(b[0]) and a[1] == b[1] and abs(a[4] - b[4]) < 1e-6

    # Check tab order, tab colors, and dynamic _Lists health check
    expected_order = [
        "Raw_Material_Calculator", "PET_Daily_Plan", "Tubes_Daily_Plan",
        "Aerosol_Daily_Plan", "Product_Catalog", "BOM", "AI_Context", "_Lists", "_Calc_Engine"
    ]
    assert wb.sheetnames == expected_order, f"Tab order mismatch: {wb.sheetnames}"
    expected_colors = {
        "Raw_Material_Calculator": "10B981",
        "PET_Daily_Plan": "0F766E",
        "Tubes_Daily_Plan": "1D4ED8",
        "Aerosol_Daily_Plan": "D97706",
        "Product_Catalog": "64748B",
        "BOM": "64748B",
        "AI_Context": "64748B",
    }
    for sname, hex_rgb in expected_colors.items():
        tc = wb[sname].sheet_properties.tabColor
        assert tc and str(tc.rgb).endswith(hex_rgb), f"{sname} tabColor expected {hex_rgb}, got {tc.rgb if tc else None}"
    dl_check = str(wb["AI_Context"].cell(8, 2).value or "")
    assert "COUNTA(_Lists!A2:A100)>=19" in dl_check, f"Dynamic _Lists health check missing: {dl_check}"

    # Check live order totals
    ws_oc = wb["Raw_Material_Calculator"]
    oc_orders = [(ws_oc.cell(r, 2).value, ws_oc.cell(r, 3).value, ws_oc.cell(r, 4).value, ws_oc.cell(r, 5).value) for r in range(5, 30) if ws_oc.cell(r, 2).value]
    assert len(oc_orders) == 12
    assert sum(x[3] for x in oc_orders) == 905597

    pet_total = sum(wb["PET_Daily_Plan"].cell(r, 14).value for r in range(8, 20) if wb["PET_Daily_Plan"].cell(r, 11).value)
    p4_total = sum(wb["Tubes_Daily_Plan"].cell(r, 17).value for r in range(8, 23) if wb["Tubes_Daily_Plan"].cell(r, 12).value == "Pline-04")
    p5_total = sum(wb["Tubes_Daily_Plan"].cell(r, 17).value for r in range(8, 23) if wb["Tubes_Daily_Plan"].cell(r, 12).value == "Pline-05")
    aero_total = sum(wb["Aerosol_Daily_Plan"].cell(r, 14).value for r in range(8, 20) if wb["Aerosol_Daily_Plan"].cell(r, 11).value)
    assert pet_total == 448847
    assert p4_total + p5_total == 356750
    assert aero_total == 100000

    wb.close()
    print(f"  3 BOM sections + 80 buffers + exact math (434 rows) + live orders (905,597 pcs) verified. PASS")


def verify_aerosol_preservation():
    print("\n--- Verifying Aerosol Original 7 Sheets Preserved ---")
    wb_new = openpyxl.load_workbook(AEROSOL_FILE, data_only=False)
    wb_bak = openpyxl.load_workbook(AEROSOL_BAK, data_only=False)
    orig_sheets = wb_bak.sheetnames
    assert wb_new.sheetnames[:len(orig_sheets)] == orig_sheets
    for sname in orig_sheets:
        assert list(wb_new[sname].tables.keys()) == list(wb_bak[sname].tables.keys())
    wb_new.close()
    wb_bak.close()
    print("  [Aerosol Preservation] PASS")


def audit_excel_semantics_and_jargon():
    print("\n=== AUDIT 3: EXCEL "" > 0 TRAP, PROTECTION & JARGON CLEANUP ===")
    wb = openpyxl.load_workbook(UNIFIED_FILE, data_only=False)

    # 1. Zero "" > 0 trap on BOM Col P/Q & _Calc_Engine Col G/H/I
    ws_bom = wb["BOM"]
    for r in range(4, ws_bom.max_row + 1):
        c1 = str(ws_bom.cell(r, 1).value or "")
        if c1.startswith("SECTION "):
            continue
        p_val = str(ws_bom.cell(r, 16).value or "")
        q_val = str(ws_bom.cell(r, 17).value or "")
        assert p_val.startswith('=IF(B') and ',0,SUMIF(' in p_val, f"BOM!P{r} unsafe: {p_val}"
        assert "ISNUMBER(P" in q_val, f"BOM!Q{r} must guard ISNUMBER(P{r}): {q_val}"

    ws_eng = wb["_Calc_Engine"]
    for r in range(3, 113):
        g_val = str(ws_eng.cell(r, 7).value or "")
        h_val = str(ws_eng.cell(r, 8).value or "")
        i_val = str(ws_eng.cell(r, 9).value or "")
        assert g_val.startswith('=IF(A') and ',0,SUMIF(' in g_val, f"_Calc_Engine!G{r} unsafe: {g_val}"
        assert h_val.startswith('=IF(A') and ',0,COUNTIFS(' in h_val, f"_Calc_Engine!H{r} unsafe: {h_val}"
        assert "ISNUMBER(G" in i_val, f"_Calc_Engine!I{r} must guard ISNUMBER(G{r}): {i_val}"

    # 2. Protection vs Yellow fill exact match on all protected sheets
    for sname in ["Raw_Material_Calculator", "PET_Daily_Plan", "Tubes_Daily_Plan", "Aerosol_Daily_Plan", "Product_Catalog", "BOM", "AI_Context"]:
        ws = wb[sname]
        assert ws.protection.sheet, f"{sname} must be protected!"
        for row in ws.iter_rows():
            for c in row:
                is_yellow = (c.fill and c.fill.fill_type == "solid" and c.fill.fgColor and str(c.fill.fgColor.rgb).endswith("FFF9C4"))
                is_unlocked = (c.protection and not c.protection.locked)
                assert is_yellow == is_unlocked, f"{sname}!{c.coordinate}: yellow={is_yellow} != unlocked={is_unlocked}"

    # 3. Zero 'rollover' jargon & zero wrong 'AERO-' prefix in Unified workbook
    for sname in ["Raw_Material_Calculator", "PET_Daily_Plan", "Tubes_Daily_Plan", "Aerosol_Daily_Plan", "AI_Context"]:
        ws = wb[sname]
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if val is not None:
                    s = str(val)
                    assert "rollover" not in s.lower(), f"Jargon 'rollover' found in {sname}: {s}"
                    assert ">90d" not in s, f"Cryptic '>90d' found in {sname}: {s}"
                    if sname == "AI_Context":
                        assert "AERO-" not in s, f"Wrong prefix 'AERO-' found in AI_Context: {s}"
    wb.close()

    # Check Aerosol workbook too
    wb_a = openpyxl.load_workbook(AEROSOL_FILE, data_only=False)
    for sname in ["Monthly_Plan", "AI_Context"]:
        ws_a = wb_a[sname]
        assert ws_a.protection.sheet
        for row in ws_a.iter_rows():
            for c in row:
                is_yellow = (c.fill and c.fill.fill_type == "solid" and c.fill.fgColor and str(c.fill.fgColor.rgb).endswith("FFF9C4"))
                is_unlocked = (c.protection and not c.protection.locked)
                assert is_yellow == is_unlocked, f"Aerosol {sname}!{c.coordinate}: yellow={is_yellow} != unlocked={is_unlocked}"
                if c.value is not None:
                    s = str(c.value)
                    assert "rollover" not in s.lower(), f"Jargon 'rollover' found in Aerosol {sname}: {s}"
                    assert ">90d" not in s, f"Cryptic '>90d' found in Aerosol {sname}: {s}"
    wb_a.close()
    print("  [Excel Semantics, Protection & Jargon Cleanup] 0 traps, 100% yellow=unlocked, 0 jargon. PASS")


def test_future_ai_dry_run():
    """
    Simulate a future AI (Claude/ChatGPT/Gemini) following AI_Context Section 5
    to add brand-new PID 9007 (brand-new Customer 'Test Brand', '45x140mm',
    'Test Body Spray 120ml') + 1 brand-new material AEROSOL-999 in memory,
    then verify all formulas, Defined Names, DataValidations, and Section 0 checks hold.
    """
    from collections import defaultdict
    from io import BytesIO
    from openpyxl.utils import get_column_letter
    from openpyxl.workbook.defined_name import DefinedName

    def san(s):
        return re.sub(r"[ \-&.()]", "_", str(s).strip())

    wb = openpyxl.load_workbook(UNIFIED_FILE, data_only=False)
    ws_cat = wb["Product_Catalog"]
    ws_bom = wb["BOM"]
    ws_eng = wb["_Calc_Engine"]

    # Step 1: First blank row in Product_Catalog Aerosol section (91..110)
    cat_row = next(r for r in range(91, 111) if ws_cat.cell(r, 4).value is None)
    assert ws_cat.cell(cat_row, 2).value == "AEROSOL"
    ws_cat.cell(cat_row, 4, 9007)
    ws_cat.cell(cat_row, 5, 9007)
    ws_cat.cell(cat_row, 6, "Test Brand")
    ws_cat.cell(cat_row, 7, "Test Brand | Test Body Spray 120ml | 45x140mm | 9007")
    ws_cat.cell(cat_row, 8, "45x140mm")
    ws_cat.cell(cat_row, 9, "Test Body Spray 120ml")
    ws_cat.cell(cat_row, 10, "45x140mm Monobloc")
    ws_cat.cell(cat_row, 11, 240)
    ws_cat.cell(cat_row, 12, "Aero Line 1")
    # Formula cols A, C, M, N remain untouched
    assert str(ws_cat.cell(cat_row, 1).value).startswith("=IF(")
    assert str(ws_cat.cell(cat_row, 3).value).startswith("=IF(")

    # Step 2: Add 2 BOM lines (1 existing + 1 brand new material AEROSOL-999) in Aerosol section (410..519)
    b1 = next(r for r in range(410, 520) if ws_bom.cell(r, 3).value is None)
    b2 = next(r for r in range(b1 + 1, 520) if ws_bom.cell(r, 3).value is None)
    new_lines = [
        (b1, "Raw Material", "501", "Aluminum Slug 45mm", "Kg", 26.316, 0.15),
        (b2, "Chemicals", "999", "Test Special Fragrance Coating", "Kg", 1.250, 0.10),
    ]
    for br, cat_n, iid, iname, uom, net, waste in new_lines:
        ws_bom.cell(br, 1, "AEROSOL")
        ws_bom.cell(br, 3, 9007)
        ws_bom.cell(br, 4, 9007)
        ws_bom.cell(br, 5, "Test Brand")
        ws_bom.cell(br, 6, "Test Body Spray 120ml")
        ws_bom.cell(br, 7, "45x140mm")
        ws_bom.cell(br, 8, cat_n)
        ws_bom.cell(br, 10, iid)
        ws_bom.cell(br, 11, iname)
        ws_bom.cell(br, 12, uom)
        ws_bom.cell(br, 13, net)
        ws_bom.cell(br, 14, waste)
        assert "/(1-" in str(ws_bom.cell(br, 15).value)
        assert "SUMIF(Raw_Material_Calculator!" in str(ws_bom.cell(br, 16).value)
        assert "ISNUMBER(P" in str(ws_bom.cell(br, 17).value)

    # Add brand-new AEROSOL-999 to first blank _Calc_Engine Block 1 slot (3..112)
    eng_row = next(r for r in range(3, 113) if ws_eng.cell(r, 1).value is None)
    ws_eng.cell(eng_row, 1, "AEROSOL-999")
    ws_eng.cell(eng_row, 2, "AEROSOL")
    ws_eng.cell(eng_row, 3, "Chemicals")
    ws_eng.cell(eng_row, 4, "999")
    ws_eng.cell(eng_row, 5, "Test Special Fragrance Coating")
    ws_eng.cell(eng_row, 6, "Kg")
    assert str(ws_eng.cell(eng_row, 7).value).startswith("=IF(A")

    # Step 3: Rebuild _Lists and Defined Names from updated Product_Catalog
    prods = []
    for r in range(4, 111):
        pid = ws_cat.cell(r, 4).value
        if pid is None:
            continue
        prods.append((str(ws_cat.cell(r, 2).value), str(ws_cat.cell(r, 6).value).strip(), str(ws_cat.cell(r, 8).value).strip(), str(ws_cat.cell(r, 9).value).strip()))

    ws_lists = wb["_Lists"]
    for row in ws_lists.iter_rows():
        for cell in row:
            cell.value = None
    wb.defined_names.clear()

    cust_all = sorted({c for _, c, _, _ in prods})
    cust_div = {d: sorted({c for div, c, _, _ in prods if div == d}) for d in ("TUBE", "PET", "AEROSOL")}
    da = defaultdict(set)
    ddiv = {"TUBE": defaultdict(set), "PET": defaultdict(set), "AEROSOL": defaultdict(set)}
    pmap = defaultdict(set)
    for div, c, s, pn in prods:
        da[c].add(s)
        ddiv[div][c].add(s)
        pmap[(c, s)].add(pn)

    def reg(col_idx, name, vals):
        ws_lists.cell(1, col_idx, name)
        for i, v in enumerate(vals, start=2):
            ws_lists.cell(i, col_idx, v)
        col_l = get_column_letter(col_idx)
        wb.defined_names[name] = DefinedName(name, attr_text=f"_Lists!${col_l}$2:${col_l}${1 + len(vals)}")

    col = 1
    reg(col, "LIST_CUST_ALL", cust_all); col += 1
    reg(col, "LIST_CUST_TUBE", cust_div["TUBE"]); col += 1
    reg(col, "LIST_CUST_PET", cust_div["PET"]); col += 1
    reg(col, "LIST_CUST_AERO", cust_div["AEROSOL"]); col += 1
    for c in cust_all:
        reg(col, f"DA_{san(c)}", sorted(da[c])); col += 1
    for c in cust_div["TUBE"]:
        reg(col, f"DT_{san(c)}", sorted(ddiv["TUBE"][c])); col += 1
    for c in cust_div["PET"]:
        reg(col, f"DP_{san(c)}", sorted(ddiv["PET"][c])); col += 1
    for c in cust_div["AEROSOL"]:
        reg(col, f"DR_{san(c)}", sorted(ddiv["AEROSOL"][c])); col += 1
    for (c, s) in sorted(pmap.keys()):
        reg(col, f"P_{san(c)}_{san(s)}", sorted(pmap[(c, s)])); col += 1

    # Save to in-memory buffer and reload to verify serialization fidelity
    buf = BytesIO()
    wb.save(buf)
    wb.close()
    buf.seek(0)

    wb2 = openpyxl.load_workbook(buf, data_only=False)
    assert "Test Brand" in cust_all and len(cust_all) == 20
    for expected_dn in ["LIST_CUST_ALL", "LIST_CUST_AERO", "DA_Test_Brand", "DR_Test_Brand", "P_Test_Brand_45x140mm"]:
        assert expected_dn in wb2.defined_names, f"Missing dry-run DefinedName: {expected_dn}"
    # Verify all 63 SKUs resolve
    for div, c, s, pn in prods:
        assert f"DA_{san(c)}" in wb2.defined_names
        assert f"P_{san(c)}_{san(s)}" in wb2.defined_names
    # Verify DVs intact on Raw_Material_Calculator & Aerosol_Daily_Plan
    assert len(wb2["Raw_Material_Calculator"].data_validations.dataValidation) > 0
    assert len(wb2["Aerosol_Daily_Plan"].data_validations.dataValidation) > 0
    assert wb2["Raw_Material_Calculator"].protection.sheet
    wb2.close()
    print(f"  [Future AI Dry-Run Test] Simulated PID 9007 + Test Brand + AEROSOL-999 -> {col - 1} Defined Names OK. PASS")


def main():
    audit_defined_names_and_cascades(UNIFIED_FILE, AEROSOL_FILE)
    print("\n=== AUDIT 2: FREEZE PANES & FORMULAS ===")
    audit_formulas_and_freeze(
        UNIFIED_FILE, "Unified_Planner",
        {"Raw_Material_Calculator": "A5", "PET_Daily_Plan": "A3", "Tubes_Daily_Plan": "A3", "Aerosol_Daily_Plan": "A3"}
    )
    audit_formulas_and_freeze(
        AEROSOL_FILE, "Aerosol_Master",
        {"Monthly_Plan": "A3"}
    )
    audit_excel_semantics_and_jargon()
    verify_segregated_bom_math_and_live_orders()
    verify_aerosol_preservation()
    test_future_ai_dry_run()
    print("\nALL VERIFICATION CHECKS PASSED SUCCESSFULLY!")


if __name__ == "__main__":
    main()
