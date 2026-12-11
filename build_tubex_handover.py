"""
build_tubex_handover.py
=======================
Builds D:\\Alpha\\Tubex_Handover_Planner.xlsx — the Unified 3-Division Plant
Handover Planner combining:
  1. Aluminum Tubes (from latest D:\\Alpha\\Tubex_*.xlsx, e.g. Tubex_Dec26.xlsx)
  2. PET Bottles (from latest D:\\Alpha\\Tubex_*.xlsx)
  3. Monobloc Aerosol Cans (from D:\\Aerosol\\Alpha Aerosols - Planning & MRP.xlsx)

Key Architecture:
- Segregated Product_Catalog (Tubes 4..58 | PET 60..89 | Aerosol 91..110) with
  pre-wired blank buffer rows so future AI can add SKUs effortlessly.
- Segregated BOM (3 clearly separated sections inside one BOM sheet):
  Tubes & PET use Additive Scrap: Gross = Net * (1 + Scrap%)
  Aerosol uses Yield-Inverse Physics: Gross = Net / (1 - Waste%)
- 3-Level Cascading Dropdowns (Customer -> Dia/ML/Size -> Product Name) powered by
  hidden _Lists + Workbook Defined Names + INDIRECT(SUBSTITUTE(...)).
- Daily Plans starting immediately at Row 3 (freeze_panes=A3) for PET, Tubes (2 lines),
  and Aerosol, plus unified Raw_Material_Calculator (freeze_panes=A5).
- Self-updating AI_Context with Live System Health Checks + Future-AI Contract +
  Section Row Map & Change Log.
"""

import datetime
import glob
import os
import re
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

OUT_FILE = r"D:\Alpha\Tubex_Handover_Planner.xlsx"
AEROSOL_SRC = r"D:\Aerosol\Alpha Aerosols - Planning & MRP.xlsx"

PRESS_MAP = {
    12.5: "Press-01",
    16: "Press-02",
    19: "Press-03",
    20.5: "Press-04",
    25: "Press-05",
    28: "Press-06",
    30: "Press-07",
    32: "Press-08",
    35: "Press-08",
}

CAT_ORDER = [
    "SLUG", "ALUMINUM SLUGS", "LUBRICANT", "CLEANER", "PET RESIN", "MASTER BATCH",
    "LACQUER", "LACQUER THINNER", "BASE COAT", "COATING THINNER", "VARNISH",
    "INK", "PRINTING INK", "THINNER", "LATEX", "ZINC POWDER", "CAP",
    "CARTON", "MASTER CARTON", "POLY BAG", "TAPE", "PLASTIC DOORI", "PACKING"
]

OPEN_BOM_ISSUE_SKUS = {"TUBE-6624", "TUBE-9002", "TUBE-9004"}

CUST_CLEAN_MAP = {
    "Adore": "Adore",
    "Al-Rehman Group": "Al-Rehman Group",
    "Alpha Labs PVT LTD": "Alpha Labs",
    "Bahadur": "Bahadur",
    "Brookes Pharma Private Limited": "Brookes Pharma",
    "DTM": "DTM",
    "Golden Pearl Cosmetics (PVT) LTD": "Golden Pearl",
    "Hola Hair": "Hola Hair",
    "Horizon Chem": "Horizon Chem",
    "Mablay Beauty PVT LTD.": "Mablay Beauty",
    "Mateen Sons": "Mateen Sons",
    "Mega Grey": "Mega Grey",
    "Professional Beauty Solution (PVT) LTD.Pakistan": "Professional Beauty Solution",
    "Professional Beauty Solution (Pvt) Ltd": "Professional Beauty Solution",
    "Samsol International Private Limited": "Samsol International",
    "Seatle (Private) Limited": "Seatle",
    "Sarwana & Sohzsihm": "Sarwana & Sohzsihm",
    "Dari Mooch": "Dari Mooch",
    "Fine Daily (Pvt) Ltd": "Fine Daily",
    "The Looks (Pvt) Ltd": "The Looks",
}

# Styling Palette
FONT_FAMILY = "Calibri"
NAVY_DARK = "1B2A4A"
STEEL_MED = "2C3E66"
STEEL_LIGHT = "DCE6F1"
ZEBRA_LIGHT = "F8FAFC"
YELLOW_INPUT = "FFF9C4"
AMBER_BORDER = "D97706"
GREY_OFF = "E5E7EB"
AMBER_CO = "FEF3C7"
RED_WARN_BG = "FEE2E2"
RED_WARN_FG = "991B1B"
GREEN_OK_BG = "DCFCE7"
GREEN_OK_FG = "166534"
TEAL_BANNER = "0F766E"
AMBER_BANNER = "92400E"

THIN_GREY = Side(style="thin", color="CBD5E1")
THIN_AMBER = Side(style="thin", color=AMBER_BORDER)
MED_NAVY = Side(style="medium", color=NAVY_DARK)

BORDER_DATA = Border(left=THIN_GREY, right=THIN_GREY, top=THIN_GREY, bottom=THIN_GREY)
BORDER_INPUT = Border(left=THIN_AMBER, right=THIN_AMBER, top=THIN_AMBER, bottom=THIN_AMBER)
BORDER_TOTAL = Border(top=MED_NAVY, bottom=MED_NAVY, left=THIN_GREY, right=THIN_GREY)

FILL_TITLE = PatternFill("solid", fgColor=NAVY_DARK)
FILL_SUBHEADER = PatternFill("solid", fgColor=STEEL_MED)
FILL_SEC_BANNER = PatternFill("solid", fgColor=TEAL_BANNER)
FILL_AERO_BANNER = PatternFill("solid", fgColor=AMBER_BANNER)
FILL_KPI_BG = PatternFill("solid", fgColor=STEEL_LIGHT)
FILL_ZEBRA = PatternFill("solid", fgColor=ZEBRA_LIGHT)
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
FILL_INPUT = PatternFill("solid", fgColor=YELLOW_INPUT)
FILL_TOTAL = PatternFill("solid", fgColor="E2E8F0")
FILL_OK = PatternFill("solid", fgColor=GREEN_OK_BG)
FILL_WARN = PatternFill("solid", fgColor=RED_WARN_BG)

FONT_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="E2E8F0")
FONT_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_SEC = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_DATA = Font(name=FONT_FAMILY, size=10, color="0F172A")
FONT_DATA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="0F172A")
FONT_INPUT = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
FONT_KPI_LBL = Font(name=FONT_FAMILY, size=9, bold=True, color=NAVY_DARK)

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)
ALIGN_TOP_LEFT = Alignment(horizontal="left", vertical="top", wrap_text=True)

# Exact 6-char sanitizer matching Excel SUBSTITUTE chain
EXCEL_SAN_CHAIN = lambda cell: (
    f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE('
    f'{cell}," ","_"),"-","_"),"&","_"),".","_"),"(","_"),")","_")'
)


def san_text(s):
    res = str(s).strip()
    for ch in [" ", "-", "&", ".", "(", ")"]:
        res = res.replace(ch, "_")
    return res


def discover_latest_tubex_source():
    candidates = [
        p for p in glob.glob(r"D:\Alpha\Tubex_*.xlsx")
        if "Handover" not in os.path.basename(p) and not os.path.basename(p).startswith("~$")
    ]
    assert candidates, "No Tubex_*.xlsx master workbook found in D:\\Alpha"
    candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return candidates[0]


def clean_customer(name):
    raw = str(name or "").strip()
    if raw in CUST_CLEAN_MAP:
        return CUST_CLEAN_MAP[raw]
    s = raw
    for pat in [
        "Private Limited", "PVT LTD.", "PVT LTD", "(Pvt) Ltd", "(PVT) LTD",
        "(Private) Limited", "Cosmetics", "Private", "Limited", ".Pakistan"
    ]:
        s = s.replace(pat, "")
    return re.sub(r"\s+", " ", s).strip(" .,-")


def parse_num(val):
    if val is None:
        return 9999.0
    if isinstance(val, (int, float)):
        return float(val)
    m = re.search(r"(\d+(?:\.\d+)?)", str(val))
    return float(m.group(1)) if m else 9999.0


def normalize_dia_disp(dia, ptype):
    if ptype == "AEROSOL":
        return "45x140mm"
    s = re.sub(r"\s+", " ", str(dia or "").strip())
    num = parse_num(s)
    nstr = str(int(num)) if float(num).is_integer() else str(num)
    return f"{nstr} ml" if ptype == "PET" else f"{nstr}mm"


def clean_display_name(pname, cust, ptype):
    p = re.sub(r"\s+", " ", str(pname or "").strip())
    if ptype == "PET":
        p = p.replace("PET BOTTLE ", "").replace("TRANSPARENT", "TRP").replace("SMALL ", "").replace("LARGE ", "")
        p = re.sub(r"\s+", " ", p).strip()
        sc = cust.split()[0] if cust else ""
        if sc and sc.lower() not in p.lower():
            p = f"{sc} {p}"
    return p[:38] if len(p) > 38 else p


def map_press(ptype, dia):
    if ptype == "PET":
        return "PF Machine"
    if ptype == "AEROSOL":
        return "Monobloc Line"
    d = parse_num(dia)
    if d in PRESS_MAP:
        return PRESS_MAP[d]
    if abs(d - 12.5) < 0.1:
        return "Press-01"
    return "Press-05"


def load_all_sources():
    tubex_src = discover_latest_tubex_source()
    print(f"Using Tubex source:   {tubex_src}")
    print(f"Using Aerosol source: {AEROSOL_SRC}")

    # 1. Load Tubex (Tubes + PET)
    wb_t = openpyxl.load_workbook(tubex_src, read_only=True, data_only=True)
    ws_pc = wb_t["Product_Catalog"]
    ws_bom = wb_t["BOM"]

    tubex_pid_div = {}
    products = []
    for r in ws_pc.iter_rows(min_row=3, values_only=True):
        if r[0] is None:
            continue
        pid = int(r[0]) if isinstance(r[0], (int, float)) and float(r[0]).is_integer() else str(r[0]).strip()
        bom_id = r[1]
        cust = clean_customer(r[2])
        pname = re.sub(r"\s+", " ", str(r[3] or "").strip())
        dia = r[4]
        length = r[5]
        latex = str(r[6] or "No").strip()
        pcs_ctn = r[7] if r[7] is not None else 0

        is_pet = (
            "ml" in str(dia).lower()
            or "pet" in pname.lower()
            or (isinstance(pid, int) and 8000 <= pid < 9000)
        )
        ptype = "PET" if is_pet else "TUBE"
        tubex_pid_div[str(pid)] = ptype
        dia_disp = normalize_dia_disp(dia, ptype)
        sku_key = f"{ptype}-{pid}"

        products.append({
            "lookup_key": f"{cust}|{dia_disp}|{pname}",
            "division": ptype,
            "sku_key": sku_key,
            "pid": pid,
            "bom_id": bom_id,
            "customer": cust,
            "disp_name": clean_display_name(pname, cust, ptype),
            "size": dia_disp,
            "dia_num": parse_num(dia),
            "pname": pname,
            "specs": f"Len {length or 0}mm | Latex: {latex}",
            "pcs_ctn": pcs_ctn,
            "machine": map_press(ptype, dia),
        })

    tube_boms = []
    pet_boms = []
    for r in ws_bom.iter_rows(min_row=3, values_only=True):
        if r[0] is None:
            continue
        pid = int(r[0]) if isinstance(r[0], (int, float)) and float(r[0]).is_integer() else str(r[0]).strip()
        div = tubex_pid_div.get(str(pid), "TUBE")
        bom_id = r[1]
        cust = clean_customer(r[2])
        pname = re.sub(r"\s+", " ", str(r[3] or "").strip())
        size = normalize_dia_disp(r[4], div)
        cat = str(r[5] or "").strip().upper()
        item_id = int(r[6]) if isinstance(r[6], (int, float)) and float(r[6]).is_integer() else str(r[6]).strip()
        item_name = str(r[7] or "").strip()
        uom = str(r[8] or "").strip()
        net = float(r[9] or 0.0)
        scrap = float(r[11] or 0.0)
        note = str(r[12] or "").strip() if len(r) > 12 and r[12] is not None else ""
        rec = {
            "division": div,
            "sku_key": f"{div}-{pid}",
            "pid": pid,
            "bom_id": bom_id,
            "customer": cust,
            "pname": pname,
            "size": size,
            "cat": cat,
            "mat_key": f"{div}-{item_id}",
            "item_id": item_id,
            "item_name": item_name,
            "uom": uom,
            "net": net,
            "waste": scrap,
            "note": note or "Additive scrap: Gross = Net * (1 + Scrap%)",
        }
        if div == "PET":
            pet_boms.append(rec)
        else:
            tube_boms.append(rec)
    wb_t.close()

    # 2. Load Aerosol
    wb_a = openpyxl.load_workbook(AEROSOL_SRC, read_only=True, data_only=True)
    ws_ap = wb_a["Products_DB"]
    ws_ab = wb_a["Aerosol_BOM"]

    for r in ws_ap.iter_rows(min_row=2, values_only=True):
        if not r[0]:
            continue
        pname = re.sub(r"\s+", " ", str(r[0]).strip())
        pid = int(r[1]) if isinstance(r[1], (int, float)) and float(r[1]).is_integer() else str(r[1]).strip()
        cust = clean_customer(r[2])
        can_type = str(r[3] or "Round / Necked-in").strip()
        wall = str(r[7] or "0.40mm").strip() if len(r) > 7 else "0.40mm"
        products.append({
            "lookup_key": f"{cust}|45x140mm|{pname}",
            "division": "AEROSOL",
            "sku_key": f"AEROSOL-{pid}",
            "pid": pid,
            "bom_id": 100 + (int(pid) - 9000) if isinstance(pid, int) else pid,
            "customer": cust,
            "disp_name": pname[:38],
            "size": "45x140mm",
            "dia_num": 45.0,
            "pname": pname,
            "specs": f"{can_type} | Wall {wall}",
            "pcs_ctn": 450,
            "machine": "Monobloc Line",
        })

    aero_boms = []
    for r in ws_ab.iter_rows(min_row=2, values_only=True):
        if r[1] is None:
            continue
        pid = int(r[1]) if isinstance(r[1], (int, float)) and float(r[1]).is_integer() else str(r[1]).strip()
        bom_id = r[2]
        cust = clean_customer(r[3])
        pname = re.sub(r"\s+", " ", str(r[4] or "").strip())
        cat = str(r[6] or "").strip().upper()
        item_id = str(r[7] or "").strip()
        item_name = str(r[8] or "").strip()
        uom = str(r[9] or "").strip()
        net = float(r[10] or 0.0)
        waste = float(r[11] or 0.0)
        remarks = str(r[13] or "").strip()
        calc_note = str(r[14] or "").strip()
        full_note = f"{remarks} | {calc_note}".strip(" |") if (remarks or calc_note) else "Yield-inverse: Gross = Net / (1 - Waste%)"
        aero_boms.append({
            "division": "AEROSOL",
            "sku_key": f"AEROSOL-{pid}",
            "pid": pid,
            "bom_id": bom_id,
            "customer": cust,
            "pname": pname,
            "size": "45x140mm",
            "cat": cat,
            "mat_key": f"AEROSOL-{item_id}",
            "item_id": item_id,
            "item_name": item_name,
            "uom": uom,
            "net": net,
            "waste": waste,
            "note": full_note,
        })
    wb_a.close()

    tubes = sorted([p for p in products if p["division"] == "TUBE"], key=lambda x: (x["dia_num"], x["customer"], x["pname"]))
    pets = sorted([p for p in products if p["division"] == "PET"], key=lambda x: (x["dia_num"], x["customer"], x["pname"]))
    aerosols = sorted([p for p in products if p["division"] == "AEROSOL"], key=lambda x: (x["pid"], x["customer"], x["pname"]))

    all_prods = tubes + pets + aerosols
    keys = [p["lookup_key"] for p in all_prods]
    sku_keys = [p["sku_key"] for p in all_prods]
    assert len(keys) == len(set(keys)), "Duplicate LookupKey detected!"
    assert len(sku_keys) == len(set(sku_keys)), "Duplicate SKU_Key detected!"

    # Build unique material list ordered Division (TUBE -> PET -> AEROSOL), Category, Item Name
    div_rank = {"TUBE": 1, "PET": 2, "AEROSOL": 3}
    cat_rank = lambda c: CAT_ORDER.index(c) if c in CAT_ORDER else 99
    unique_mats = {}
    for b in tube_boms + pet_boms + aero_boms:
        mk = b["mat_key"]
        if mk not in unique_mats:
            unique_mats[mk] = (mk, b["division"], b["cat"], b["item_id"], b["item_name"], b["uom"])
        else:
            # Prefer shorter/clean canonical Item Name if station-specific remark differs (e.g. 601/607)
            if len(b["item_name"]) < len(unique_mats[mk][4]):
                unique_mats[mk] = (mk, b["division"], b["cat"], b["item_id"], b["item_name"], b["uom"])

    sorted_mats = sorted(unique_mats.values(), key=lambda x: (div_rank[x[1]], cat_rank(x[2]), x[4]))
    return tubes, pets, aerosols, tube_boms, pet_boms, aero_boms, sorted_mats


def style_single_banner(ws, max_col, title):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    c1 = ws.cell(1, 1, title)
    c1.font = FONT_TITLE
    c1.fill = FILL_TITLE
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26


def style_section_row(ws, row_idx, max_col, title, fill=FILL_SEC_BANNER):
    ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=max_col)
    c = ws.cell(row_idx, 1, title)
    c.font = FONT_SEC
    c.fill = fill
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row_idx].height = 22


def style_input(cell, num_format=None, align=ALIGN_CENTER):
    cell.fill = FILL_INPUT
    cell.font = FONT_INPUT
    cell.border = BORDER_INPUT
    cell.alignment = align
    cell.protection = openpyxl.styles.Protection(locked=False)
    if num_format:
        cell.number_format = num_format


def style_auto(cell, fill=FILL_WHITE, font=FONT_DATA, num_format=None, align=ALIGN_LEFT, border=BORDER_DATA):
    cell.fill = fill
    cell.font = font
    cell.border = border
    cell.alignment = align
    cell.protection = openpyxl.styles.Protection(locked=True)
    if num_format:
        cell.number_format = num_format


def protect_sheet(ws):
    ws.protection.sheet = True
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    ws.protection.sort = False
    ws.protection.autoFilter = False


def register_defined_name(wb, name, sheet_title, col_idx, row_start, row_end):
    assert re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", name), f"Invalid Defined Name: {name}"
    assert not re.match(r"^[A-Za-z]{1,3}[0-9]+$", name), f"Defined Name looks like cell ref: {name}"
    col_ltr = get_column_letter(col_idx)
    ref = f"'{sheet_title}'!${col_ltr}${row_start}:${col_ltr}${row_end}"
    wb.defined_names.add(DefinedName(name, attr_text=ref))


def build_lists_and_names(wb, all_prods):
    ws = wb.create_sheet("_Lists")
    ws.sheet_state = "hidden"

    cust_all = sorted({p["customer"] for p in all_prods})
    cust_tube = sorted({p["customer"] for p in all_prods if p["division"] == "TUBE"})
    cust_pet = sorted({p["customer"] for p in all_prods if p["division"] == "PET"})
    cust_aero = sorted({p["customer"] for p in all_prods if p["division"] == "AEROSOL"})

    da_map = defaultdict(set)
    dt_map = defaultdict(set)
    dp_map = defaultdict(set)
    dr_map = defaultdict(set)
    prod_map = defaultdict(list)

    for p in all_prods:
        c, s = p["customer"], p["size"]
        da_map[c].add((p["dia_num"], s))
        if p["division"] == "TUBE":
            dt_map[c].add((p["dia_num"], s))
        elif p["division"] == "PET":
            dp_map[c].add((p["dia_num"], s))
        else:
            dr_map[c].add((p["dia_num"], s))
        prod_map[(c, s)].append(p["pname"])

    def write_col(col_idx, header, values, def_name):
        ws.cell(1, col_idx, header).font = FONT_DATA_BOLD
        for i, v in enumerate(values, start=2):
            ws.cell(i, col_idx, v)
        register_defined_name(wb, def_name, "_Lists", col_idx, 2, 1 + len(values))

    col = 1
    write_col(col, "LIST_CUST_ALL", cust_all, "LIST_CUST_ALL"); col += 1
    write_col(col, "LIST_CUST_TUBE", cust_tube, "LIST_CUST_TUBE"); col += 1
    write_col(col, "LIST_CUST_PET", cust_pet, "LIST_CUST_PET"); col += 1
    write_col(col, "LIST_CUST_AERO", cust_aero, "LIST_CUST_AERO"); col += 1

    for c in cust_all:
        write_col(col, f"DA_{san_text(c)}", [x[1] for x in sorted(da_map[c])], f"DA_{san_text(c)}"); col += 1
    for c in cust_tube:
        write_col(col, f"DT_{san_text(c)}", [x[1] for x in sorted(dt_map[c])], f"DT_{san_text(c)}"); col += 1
    for c in cust_pet:
        write_col(col, f"DP_{san_text(c)}", [x[1] for x in sorted(dp_map[c])], f"DP_{san_text(c)}"); col += 1
    for c in cust_aero:
        write_col(col, f"DR_{san_text(c)}", [x[1] for x in sorted(dr_map[c])], f"DR_{san_text(c)}"); col += 1

    for (c, s) in sorted(prod_map.keys(), key=lambda k: (k[0], parse_num(k[1]), k[1])):
        dname = f"P_{san_text(c)}_{san_text(s)}"
        write_col(col, dname, sorted(prod_map[(c, s)]), dname); col += 1

    print(f"Created _Lists with {col - 1} cascading Defined Names (All={len(cust_all)}, Tube={len(cust_tube)}, PET={len(cust_pet)}, Aero={len(cust_aero)}).")
    return len(cust_all)


def add_cascading_dv(ws, row_range, cust_col, size_col, prod_col, cust_list_name, size_prefix):
    dv_c = DataValidation(type="list", formula1=f"={cust_list_name}", allow_blank=True)
    ws.add_data_validation(dv_c)
    dv_c.add(f"{cust_col}{row_range.start}:{cust_col}{row_range.stop - 1}")

    for r in row_range:
        f_size = f'=INDIRECT("{size_prefix}_"&{EXCEL_SAN_CHAIN(f"{cust_col}{r}")})'
        dv_s = DataValidation(type="list", formula1=f_size, allow_blank=True, errorStyle="warning")
        dv_s.errorTitle = "Pick Size"
        dv_s.error = "Please re-select Dia/ML/Size for the chosen Customer."
        ws.add_data_validation(dv_s)
        dv_s.add(f"{size_col}{r}")

        f_prod = f'=INDIRECT("P_"&{EXCEL_SAN_CHAIN(f"{cust_col}{r}")}&"_"&{EXCEL_SAN_CHAIN(f"{size_col}{r}")})'
        dv_p = DataValidation(type="list", formula1=f_prod, allow_blank=True, errorStyle="warning")
        dv_p.errorTitle = "Pick Product"
        dv_p.error = "Please re-select Product for the chosen Customer and Size."
        ws.add_data_validation(dv_p)
        dv_p.add(f"{prod_col}{r}")


def build_product_catalog(wb, tubes, pets, aerosols, bom_end_row):
    ws = wb.create_sheet("Product_Catalog")
    ws.views.sheetView[0].showGridLines = True
    style_single_banner(ws, 14, "MASTER PRODUCT CATALOG — 3 DIVISIONS (TUBES 4..58 | PET 60..89 | AEROSOL 91..110)")
    ws.row_dimensions[2].height = 24

    headers = [
        "Lookup Key (Cust|Size|Product)", "Division", "SKU Key", "Product ID", "BOM ID",
        "Customer", "Display Name", "Dia / ML / Size", "Product Name (Exact)", "Specs / Latex",
        "Pcs/Carton", "Machine / Press", "BOM Lines", "BOM Status"
    ]
    for col, h in enumerate(headers, 1):
        c = ws.cell(2, col, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    def write_catalog_block(banner_row, start_row, end_row, title, fill_b, div_name, items):
        style_section_row(ws, banner_row, 14, title, fill=fill_b)
        for idx, r in enumerate(range(start_row, end_row + 1)):
            fill = FILL_ZEBRA if r % 2 == 1 else FILL_WHITE
            ws.row_dimensions[r].height = 20
            p = items[idx] if idx < len(items) else None
            vals = [
                f'=IF(OR(F{r}="",H{r}="",I{r}=""),"",F{r}&"|"&H{r}&"|"&I{r})',
                div_name if p else div_name,
                f'=IF(D{r}="","",B{r}&"-"&D{r})',
                p["pid"] if p else None,
                p["bom_id"] if p else None,
                p["customer"] if p else None,
                p["disp_name"] if p else None,
                p["size"] if p else None,
                p["pname"] if p else None,
                p["specs"] if p else None,
                p["pcs_ctn"] if p else None,
                p["machine"] if p else None,
                f'=IF(C{r}="","",COUNTIF(BOM!$B$4:$B${bom_end_row}, C{r}))',
                f'=IF(C{r}="","",IF(OR(M{r}=0,C{r}="TUBE-6624",C{r}="TUBE-9002",C{r}="TUBE-9004"),"⚠️ Incomplete BOM","OK"))',
            ]
            for col, v in enumerate(vals, 1):
                c = ws.cell(r, col, v)
                align = ALIGN_CENTER if col in (2, 3, 4, 5, 8, 11, 12, 13, 14) else ALIGN_LEFT
                c_fill = fill
                c_font = FONT_DATA
                if p and col == 14:
                    if p["sku_key"] in OPEN_BOM_ISSUE_SKUS or p["pid"] == 9002 and div_name == "TUBE":
                        c_fill, c_font = FILL_WARN, Font(name=FONT_FAMILY, size=10, bold=True, color=RED_WARN_FG)
                    else:
                        c_fill, c_font = FILL_OK, Font(name=FONT_FAMILY, size=10, bold=True, color=GREEN_OK_FG)
                style_auto(c, fill=c_fill, font=c_font, align=align)
                if col in (11, 13) and isinstance(v, (int, float)):
                    c.number_format = "#,##0"

    write_catalog_block(3, 4, 58, f"SECTION 1: ALUMINUM TUBES ({len(tubes)} Active + {55-len(tubes)} Open Buffer Rows — Rows 4..58)", FILL_SUBHEADER, "TUBE", tubes)
    write_catalog_block(59, 60, 89, f"SECTION 2: PET BOTTLES ({len(pets)} Active + {30-len(pets)} Open Buffer Rows — Rows 60..89)", FILL_SEC_BANNER, "PET", pets)
    write_catalog_block(90, 91, 110, f"SECTION 3: MONOBLOC AEROSOL CANS ({len(aerosols)} Active + {20-len(aerosols)} Open Buffer Rows — Rows 91..110)", FILL_AERO_BANNER, "AEROSOL", aerosols)

    ws.conditional_formatting.add("N4:N110", FormulaRule(formula=['ISNUMBER(SEARCH("Incomplete",N4))'], fill=FILL_WARN, font=Font(name=FONT_FAMILY, bold=True, color=RED_WARN_FG)))

    widths = [44, 10, 12, 10, 9, 22, 30, 11, 36, 24, 11, 15, 10, 18]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"
    protect_sheet(ws)
    return ws


def build_bom_sheet(wb, tube_boms, pet_boms, aero_boms):
    ws = wb.create_sheet("BOM")
    ws.views.sheetView[0].showGridLines = True
    style_single_banner(ws, 18, "UNIFIED BILL OF MATERIALS — 3 SEGREGATED SECTIONS (TUBES | PET | AEROSOL)")
    ws.row_dimensions[2].height = 26

    headers = [
        "Division", "SKU Key", "Product ID", "BOM ID", "Customer", "Product Name", "Size",
        "Material Category", "Mat Key", "Item ID", "Item Name", "UOM",
        "Net / 1000", "Waste / Scrap %", "Gross / 1000\n(Auto Formula)",
        "Active Order Qty", "Line Required Qty", "Engineering / Calculation Note"
    ]
    for col, h in enumerate(headers, 1):
        c = ws.cell(2, col, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    sec_info = {}
    r = 3

    def write_bom_section(div_name, title, fill_b, rows, buf_count, is_yield_inverse):
        nonlocal r
        banner_r = r
        style_section_row(ws, banner_r, 18, title, fill=fill_b)
        r += 1
        start_r = r
        total_slots = len(rows) + buf_count
        for idx in range(total_slots):
            fill = FILL_ZEBRA if r % 2 == 1 else FILL_WHITE
            ws.row_dimensions[r].height = 19
            b = rows[idx] if idx < len(rows) else None
            gross_f = f'=IF(M{r}="","",IF(N{r}>=1,0,M{r}/(1-N{r})))' if is_yield_inverse else f'=IF(M{r}="","",M{r}*(1+N{r}))'
            vals = [
                div_name,
                f'=IF(C{r}="","",A{r}&"-"&C{r})',
                b["pid"] if b else None,
                b["bom_id"] if b else None,
                b["customer"] if b else None,
                b["pname"] if b else None,
                b["size"] if b else None,
                b["cat"] if b else None,
                f'=IF(J{r}="","",A{r}&"-"&J{r})',
                b["item_id"] if b else None,
                b["item_name"] if b else None,
                b["uom"] if b else None,
                b["net"] if b else None,
                b["waste"] if b else None,
                gross_f,
                f'=IF(B{r}="",0,SUMIF(Raw_Material_Calculator!$P$5:$P$29, B{r}, Raw_Material_Calculator!$E$5:$E$29))',
                f'=IF(AND(ISNUMBER(P{r}),ISNUMBER(O{r}),P{r}>0),(P{r}/1000)*O{r},0)',
                b["note"] if b else None,
            ]
            for col, v in enumerate(vals, 1):
                c = ws.cell(r, col, v)
                al = ALIGN_RIGHT if col in (13, 14, 15, 16, 17) else (ALIGN_CENTER if col in (1, 2, 3, 4, 7, 9, 10, 12) else ALIGN_LEFT)
                nf = "#,##0.0000" if col in (13, 15) else ("0.0%" if col == 14 else ('#,##0;-#,##0;"-"' if col == 16 else ('#,##0.00;-#,##0.00;"-"' if col == 17 else None)))
                style_auto(c, fill=fill, align=al, num_format=nf)
            r += 1
        end_r = r - 1
        sec_info[div_name] = {
            "banner": banner_r, "start": start_r, "end": end_r,
            "active": len(rows), "buffer": buf_count,
            "formula": "Yield-Inverse: Net/(1-Waste%)" if is_yield_inverse else "Additive: Net*(1+Scrap%)"
        }

    write_bom_section(
        "TUBE",
        f"SECTION 1: ALUMINUM TUBES BOM ({len(tube_boms)} Active + 30 Open Buffer Rows) — Additive Scrap: Gross = Net × (1 + Scrap%)",
        FILL_SUBHEADER, tube_boms, 30, False
    )
    write_bom_section(
        "PET",
        f"SECTION 2: PET BOTTLES BOM ({len(pet_boms)} Active + 20 Open Buffer Rows) — Additive Scrap: Gross = Net × (1 + Scrap%)",
        FILL_SEC_BANNER, pet_boms, 20, False
    )
    write_bom_section(
        "AEROSOL",
        f"SECTION 3: MONOBLOC AEROSOL CANS BOM ({len(aero_boms)} Active + 30 Open Buffer Rows) — Yield-Inverse Physics: Gross = Net ÷ (1 - Waste%)",
        FILL_AERO_BANNER, aero_boms, 30, True
    )

    widths = [10, 12, 10, 8, 22, 32, 10, 15, 15, 11, 34, 7, 12, 12, 14, 14, 15, 42]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"
    protect_sheet(ws)
    return sec_info, r - 1


def build_calc_engine(wb, sorted_mats, bom_end_row):
    ws = wb.create_sheet("_Calc_Engine")
    ws.sheet_state = "hidden"

    # Block 1: 110 Material slots (Rows 3..112)
    ws.cell(1, 1, "BLOCK 1: UNIFIED 3-DIVISION ACTIVE BOM MATERIAL AGGREGATOR (110 SLOTS)")
    b1_hdrs = ["Mat_Key", "Division", "Category", "Item ID", "Item Name", "UOM", "Total Required Qty", "Orders Count", "Rank_Needed", "Used By"]
    for c, h in enumerate(b1_hdrs, 1):
        ws.cell(2, c, h).font = FONT_DATA_BOLD

    for i in range(110):
        r = 3 + i
        m = sorted_mats[i] if i < len(sorted_mats) else None
        ws.cell(r, 1, m[0] if m else None)
        ws.cell(r, 2, m[1] if m else None)
        ws.cell(r, 3, m[2] if m else None)
        ws.cell(r, 4, m[3] if m else None)
        ws.cell(r, 5, m[4] if m else None)
        ws.cell(r, 6, m[5] if m else None)
        ws.cell(r, 7, f'=IF(A{r}="",0,SUMIF(BOM!$I$4:$I${bom_end_row}, A{r}, BOM!$Q$4:$Q${bom_end_row}))')
        ws.cell(r, 8, f'=IF(A{r}="",0,COUNTIFS(BOM!$I$4:$I${bom_end_row}, A{r}, BOM!$P$4:$P${bom_end_row}, ">0"))')
        ws.cell(r, 9, f'=IF(A{r}="","",IF(AND(ISNUMBER(G{r}),G{r}>0), COUNTIF($G$3:G{r}, ">0"), ""))')
        ws.cell(
            r, 10,
            f'=IF(OR(A{r}="",H{r}=0),"",INDEX(BOM!$F$4:$F${bom_end_row},'
            f'MATCH(1,INDEX((BOM!$I$4:$I${bom_end_row}=A{r})*(BOM!$P$4:$P${bom_end_row}>0),0),0))'
            f'&IF(H{r}>1," (+"&H{r}-1&" more)",""))'
        )

    def build_queue_block(title, start_r, sheet_name, cat_range, size_col, prod_col, qty_col, rate_col, swap_col, default_rate_cell, line_filter=None):
        ws.cell(start_r - 2, 1, title)
        hdrs = ["Slot", "QueueRow", "DisplayProduct", "OrderQty", "DailyRate", "SwapDays", "Size", "Customer", "", "RawRow", "IsActive", "SortKey", "SeqRank"]
        for c, h in enumerate(hdrs, 1):
            if h:
                ws.cell(start_r - 1, c, h).font = FONT_DATA_BOLD

        slot_count = 15 if line_filter else 12
        q_start = 8
        q_end = q_start + slot_count - 1
        end_r = start_r + slot_count - 1
        cust_col = chr(ord(size_col) - 1)
        pri_col = "M" if line_filter else "J"

        for i in range(slot_count):
            r = start_r + i
            q = q_start + i
            slot = i + 1
            key_expr = f'{sheet_name}!{cust_col}{q}&"|"&{sheet_name}!{size_col}{q}&"|"&{sheet_name}!{prod_col}{q}'
            line_cond = f'{sheet_name}!L{q}="{line_filter}", ' if line_filter else ""
            ws.cell(r, 10, q)
            ws.cell(r, 11, f'=AND({line_cond}ISNUMBER({sheet_name}!{pri_col}{q}), {sheet_name}!{pri_col}{q}>0, COUNTIF(Product_Catalog!{cat_range}, {key_expr})>0, ISNUMBER({sheet_name}!{qty_col}{q}), {sheet_name}!{qty_col}{q}>0)')
            ws.cell(r, 12, f'=IF(K{r}, {sheet_name}!{pri_col}{q} + J{r}/10000, "")')
            ws.cell(r, 13, f'=IF(K{r}, COUNTIFS($L${start_r}:$L${end_r}, "<"&L{r}, $K${start_r}:$K${end_r}, TRUE) + 1, "")')

            idx_key = (
                f'INDEX({sheet_name}!${cust_col}${q_start}:${cust_col}${q_end}, B{r}-7)&"|"&'
                f'INDEX({sheet_name}!${size_col}${q_start}:${size_col}${q_end}, B{r}-7)&"|"&'
                f'INDEX({sheet_name}!${prod_col}${q_start}:${prod_col}${q_end}, B{r}-7)'
            )
            cat_disp = cat_range.replace("$A$", "$G$")
            ws.cell(r, 1, slot)
            ws.cell(r, 2, f"=IFERROR(INDEX($J${start_r}:$J${end_r}, MATCH(A{r}, $M${start_r}:$M${end_r}, 0)), 0)")
            ws.cell(r, 3, f'=IF(B{r}=0, "", IFERROR(INDEX(Product_Catalog!{cat_disp}, MATCH({idx_key}, Product_Catalog!{cat_range}, 0)), ""))')
            ws.cell(r, 4, f"=IF(B{r}=0, 0, INDEX({sheet_name}!${qty_col}${q_start}:${qty_col}${q_end}, B{r}-7))")
            ws.cell(r, 5, f"=IF(B{r}=0, 0, IF(ISNUMBER(INDEX({sheet_name}!${rate_col}${q_start}:${rate_col}${q_end}, B{r}-7)), INDEX({sheet_name}!${rate_col}${q_start}:${rate_col}${q_end}, B{r}-7), {sheet_name}!{default_rate_cell}))")
            ws.cell(r, 6, f"=IF(B{r}=0, 0, IF(ISNUMBER(INDEX({sheet_name}!${swap_col}${q_start}:${swap_col}${q_end}, B{r}-7)), MAX(0, INT(INDEX({sheet_name}!${swap_col}${q_start}:${swap_col}${q_end}, B{r}-7))), 0))")
            ws.cell(r, 7, f'=IF(B{r}=0, "", INDEX({sheet_name}!${size_col}${q_start}:${size_col}${q_end}, B{r}-7))')
            ws.cell(r, 8, f'=IF(B{r}=0, "", INDEX({sheet_name}!${cust_col}${q_start}:${cust_col}${q_end}, B{r}-7))')

    # Block 2: PET (Rows 118..129)
    build_queue_block("BLOCK 2: PET PRIORITY QUEUE (118..129)", 118, "PET_Daily_Plan", "$A$60:$A$89", "L", "M", "N", "O", "P", "$N$3")
    # Block 3: Tubes Pline-04 (Rows 135..149)
    build_queue_block("BLOCK 3: TUBES PLINE-04 QUEUE (135..149)", 135, "Tubes_Daily_Plan", "$A$4:$A$58", "O", "P", "Q", "R", "S", "$P$3", line_filter="Pline-04")
    # Block 4: Tubes Pline-05 (Rows 155..169)
    build_queue_block("BLOCK 4: TUBES PLINE-05 QUEUE (155..169)", 155, "Tubes_Daily_Plan", "$A$4:$A$58", "O", "P", "Q", "R", "S", "$P$3", line_filter="Pline-05")
    # Block 5: Aerosol (Rows 175..186)
    build_queue_block("BLOCK 5: AEROSOL PRIORITY QUEUE (175..186)", 175, "Aerosol_Daily_Plan", "$A$91:$A$110", "L", "M", "N", "O", "P", "$N$3")
    return ws


def find_prod(all_prods, division, pid):
    for p in all_prods:
        if p["division"] == division and str(p["pid"]) == str(pid):
            return p["customer"], p["size"], p["pname"]
    return None, None, None


def build_single_line_daily_plan(wb, sheet_name, title, banner_queue, cust_list, size_prefix, cat_range, eng_start, eng_end, default_rate, size_hdr, swap_label, sample_rows, all_prods):
    ws = wb.create_sheet(sheet_name)
    ws.views.sheetView[0].showGridLines = True
    style_single_banner(ws, 18, title)

    ws.row_dimensions[2].height = 24
    left_hdrs = ["Week", "Date", "Day", size_hdr, "Customer", "Product Name", "Planned Qty", "Day Override\n(Qty or OFF)"]
    for col, h in enumerate(left_hdrs, 1):
        c = ws.cell(2, col, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    ws.merge_cells("J2:R2")
    c_set = ws["J2"]
    c_set.value = "PLAN SETTINGS (EDIT YELLOW CELLS)"
    c_set.font = FONT_SEC
    c_set.fill = FILL_SEC_BANNER
    c_set.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.row_dimensions[3].height = 22
    style_auto(ws.cell(3, 10, "Plan Start Date:"), fill=FILL_KPI_BG, font=FONT_KPI_LBL, align=ALIGN_RIGHT)
    style_input(ws.cell(3, 11, datetime.date(2026, 12, 4)), num_format="yyyy-mm-dd", align=ALIGN_CENTER)
    ws.merge_cells("L3:M3")
    style_auto(ws.cell(3, 12, "Default Daily Qty:"), fill=FILL_KPI_BG, font=FONT_KPI_LBL, align=ALIGN_RIGHT)
    style_auto(ws.cell(3, 13), fill=FILL_KPI_BG, font=FONT_KPI_LBL, align=ALIGN_RIGHT)
    style_input(ws.cell(3, 14, default_rate), num_format="#,##0", align=ALIGN_CENTER)
    ws.merge_cells("O3:P3")
    style_auto(ws.cell(3, 15, "All Done Date:"), fill=FILL_KPI_BG, font=FONT_KPI_LBL, align=ALIGN_RIGHT)
    style_auto(ws.cell(3, 16), fill=FILL_KPI_BG, font=FONT_KPI_LBL, align=ALIGN_RIGHT)
    ws.merge_cells("Q3:R3")
    style_auto(ws.cell(3, 17, '=IF(COUNTIF(R8:R19,"Over 90 Days")>0,"Over 90 Days",IF(COUNT(R8:R19)=0,"",MAX(R8:R19)))'), fill=FILL_WHITE, font=FONT_DATA_BOLD, align=ALIGN_CENTER, num_format="dd-mmm-yyyy")
    style_auto(ws.cell(3, 18), fill=FILL_WHITE)

    ws.merge_cells("J6:R6")
    c_ord = ws["J6"]
    c_ord.value = banner_queue
    c_ord.font = FONT_SEC
    c_ord.fill = FILL_SEC_BANNER
    c_ord.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    q_hdrs = ["Priority #", "1. Customer", f"2. {size_hdr}", "3. Product", "Order Qty", "Daily Qty\n(Optional)", "Swap Day\n(0 or 1)", "Start", "Finish"]
    for idx, h in enumerate(q_hdrs, 10):
        c = ws.cell(7, idx, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    add_cascading_dv(ws, range(8, 20), "K", "L", "M", cust_list, size_prefix)

    for i in range(12):
        q = 8 + i
        eng_r = eng_start + i
        fill = FILL_ZEBRA if q % 2 == 1 else FILL_WHITE
        samp = sample_rows.get(q)

        style_input(ws.cell(q, 10, samp[0] if samp else None), align=ALIGN_CENTER)
        style_input(ws.cell(q, 11, samp[1] if samp else None), align=ALIGN_LEFT)
        style_input(ws.cell(q, 12, samp[2] if samp else None), align=ALIGN_CENTER)
        style_input(ws.cell(q, 13, samp[3] if samp else None), align=ALIGN_LEFT)
        style_input(ws.cell(q, 14, samp[4] if samp else None), num_format="#,##0", align=ALIGN_RIGHT)
        style_input(ws.cell(q, 15, samp[5] if samp else None), num_format="#,##0", align=ALIGN_RIGHT)
        style_input(ws.cell(q, 16, samp[6] if samp else None), num_format="0", align=ALIGN_CENTER)

        key_q = f'K{q}&"|"&L{q}&"|"&M{q}'
        style_auto(
            ws.cell(q, 17, f'=IF(OR(K{q}="",N{q}=""),"",IF(UPPER(TRIM(J{q}))="HOLD","ON HOLD",IF(COUNTIF(Product_Catalog!{cat_range},{key_q})=0,"⚠️ Re-pick",IF(NOT(ISNUMBER(_Calc_Engine!M{eng_r})),"",IFERROR(INDEX($B$3:$B$92,MATCH(_Calc_Engine!M{eng_r},$AD$3:$AD$92,0)),"Over 90 Days")))))'),
            fill=fill, align=ALIGN_CENTER, num_format="dd-mmm"
        )
        style_auto(
            ws.cell(q, 18, f'=IF(OR(K{q}="",N{q}=""),"",IF(UPPER(TRIM(J{q}))="HOLD","ON HOLD",IF(COUNTIF(Product_Catalog!{cat_range},{key_q})=0,"⚠️ Re-pick",IF(NOT(ISNUMBER(_Calc_Engine!M{eng_r})),"",IF(SUMIF($AD$3:$AD$92,_Calc_Engine!M{eng_r},$G$3:$G$92)<N{q},"Over 90 Days",IFERROR(LOOKUP(2,1/($AD$3:$AD$92=_Calc_Engine!M{eng_r}),$B$3:$B$92),""))))))'),
            fill=fill, align=ALIGN_CENTER, num_format="dd-mmm"
        )

    q_tots = {
        10: ("TOTAL", ALIGN_CENTER, None),
        11: ('=COUNTIFS(J8:J19,">0",M8:M19,"<>")&" Active / "&COUNTIF(J8:J19,"HOLD")&" Hold"', ALIGN_LEFT, None),
        14: ('=SUMIFS(N8:N19,J8:J19,">0",M8:M19,"<>")', ALIGN_RIGHT, "#,##0"),
    }
    for col in range(10, 19):
        v, al, nf = q_tots.get(col, ("", ALIGN_CENTER, None))
        style_auto(ws.cell(20, col, v), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=al, num_format=nf, border=BORDER_TOTAL)

    ws.merge_cells("J22:L22")
    c_hol = ws["J22"]
    c_hol.value = "PUBLIC HOLIDAYS (AUTO-SKIPPED)"
    c_hol.font = FONT_SEC
    c_hol.fill = FILL_SEC_BANNER
    c_hol.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for idx, h in enumerate(["Holiday Name", "Date", "Status"], 10):
        c = ws.cell(23, idx, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    holidays_default = [("Quaid-e-Azam Day", datetime.date(2026, 12, 25)), (None, None), (None, None), (None, None), (None, None)]
    for i, (hname, hdate) in enumerate(holidays_default):
        hr = 24 + i
        style_input(ws.cell(hr, 10, hname), align=ALIGN_LEFT)
        style_input(ws.cell(hr, 11, hdate), num_format="yyyy-mm-dd", align=ALIGN_CENTER)
        style_auto(ws.cell(hr, 12, f'=IF(ISNUMBER(K{hr}),"OFF","")'), fill=FILL_ZEBRA, align=ALIGN_CENTER)

    ws.merge_cells("J30:N30")
    c_wk = ws["J30"]
    c_wk.value = "WEEKLY SUMMARY (START MONTH)"
    c_wk.font = FONT_SEC
    c_wk.fill = FILL_SEC_BANNER
    c_wk.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for idx, h in enumerate(["Period", "Run Days", "Off Days", "Planned Qty", "Status"], 10):
        c = ws.cell(31, idx, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    for w_idx in range(1, 6):
        r = 31 + w_idx
        fill = FILL_ZEBRA if r % 2 == 1 else FILL_WHITE
        style_auto(ws.cell(r, 10, f"Week {w_idx}"), fill=fill, font=FONT_DATA_BOLD, align=ALIGN_CENTER)
        style_auto(ws.cell(r, 11, f'=COUNTIFS($A$3:$A$92,J{r},$AE$3:$AE$92,TEXT($K$3,"yyyy-mm"),$Z$3:$Z$92,"RUN")'), fill=fill, align=ALIGN_CENTER)
        style_auto(ws.cell(r, 12, f'=COUNTIFS($A$3:$A$92,J{r},$AE$3:$AE$92,TEXT($K$3,"yyyy-mm"),$X$3:$X$92,TRUE)'), fill=fill, align=ALIGN_CENTER)
        style_auto(ws.cell(r, 13, f'=SUMIFS($G$3:$G$92,$A$3:$A$92,J{r},$AE$3:$AE$92,TEXT($K$3,"yyyy-mm"))'), fill=fill, align=ALIGN_RIGHT, num_format="#,##0")
        style_auto(ws.cell(r, 14, f'=IF(M{r}=0,"Idle / Off","Active")'), fill=fill, align=ALIGN_CENTER)

    style_auto(ws.cell(37, 10, "Later Months"), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_CENTER, border=BORDER_TOTAL)
    style_auto(ws.cell(37, 11, '=COUNTIFS($AE$3:$AE$92,"<>"&TEXT($K$3,"yyyy-mm"),$Z$3:$Z$92,"RUN")'), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_CENTER, border=BORDER_TOTAL)
    style_auto(ws.cell(37, 12, '=COUNTIFS($AE$3:$AE$92,"<>"&TEXT($K$3,"yyyy-mm"),$X$3:$X$92,TRUE)'), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_CENTER, border=BORDER_TOTAL)
    style_auto(ws.cell(37, 13, '=SUMIFS($G$3:$G$92,$AE$3:$AE$92,"<>"&TEXT($K$3,"yyyy-mm"))'), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0", border=BORDER_TOTAL)
    style_auto(ws.cell(37, 14, '=IF(M37>0,"Continues After Start Month","Finishes in Start Month")'), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_CENTER, border=BORDER_TOTAL)

    # Compact On-Sheet Quick Guide (J39:R45)
    ws.merge_cells("J39:R39")
    c_qg = ws["J39"]
    c_qg.value = "QUICK GUIDE (NO PLANNING EXPERIENCE NEEDED)"
    c_qg.font = FONT_SEC
    c_qg.fill = FILL_SUBHEADER
    c_qg.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    qg_rows = [
        ("1. Yellow = Edit Only", "White and grey cells are locked automatic formulas — nothing can break."),
        ("2. Add an Order", "Pick 1. Customer -> 2. Size/ML -> 3. Product -> type Order Qty."),
        ("3. Rush or Pause", "Change Priority # to 1 to run earlier, or type HOLD to pause an order."),
        ("4. Swap & Daily Qty", "Put Swap Day = 0 if changed on Sunday, 1 if it takes a workday. Edit Daily Qty anytime."),
        ("5. Breakdown / Holiday", "Type 0 or OFF in Day Override (Col H) for a breakdown, or add holiday dates above."),
        ("6. New Month / New SKU", "Change Plan Start Date (K3) to start fresh. Need a new SKU? Send file + voice note to AI."),
    ]
    for idx, (qk, qv) in enumerate(qg_rows, 40):
        ws.row_dimensions[idx].height = 24
        ws.merge_cells(start_row=idx, start_column=12, end_row=idx, end_column=18)
        ws.merge_cells(start_row=idx, start_column=10, end_row=idx, end_column=11)
        style_auto(ws.cell(idx, 10, qk), fill=FILL_KPI_BG, font=FONT_DATA_BOLD, align=ALIGN_LEFT)
        style_auto(ws.cell(idx, 11), fill=FILL_KPI_BG)
        style_auto(ws.cell(idx, 12, qv), fill=FILL_WHITE, font=FONT_DATA, align=ALIGN_LEFT)
        for col in range(13, 19):
            style_auto(ws.cell(idx, col), fill=FILL_WHITE)

    # Hidden State Machine in Cols U..AE (21..31) for Rows 3..92
    sm_hdrs = ["Start_Slot", "Start_CO", "Start_Rem", "IsOff", "OffReason", "Mode", "DayCap", "End_CO", "End_Rem", "RunSlot", "YearMonth"]
    for idx, h in enumerate(sm_hdrs, 21):
        ws.cell(2, idx, h)
        ws.column_dimensions[get_column_letter(idx)].hidden = True

    for d_idx in range(90):
        r = 3 + d_idx
        fill = FILL_ZEBRA if r % 2 == 1 else FILL_WHITE
        ws.row_dimensions[r].height = 20

        if d_idx == 0:
            ws.cell(r, 21, f"=IF(_Calc_Engine!$D${eng_start}>0, 1, 0)")
            ws.cell(r, 22, f"=IF(U{r}=0, 0, _Calc_Engine!$F${eng_start})")
            ws.cell(r, 23, f"=IF(U{r}=0, 0, _Calc_Engine!$D${eng_start})")
        else:
            pr = r - 1
            ws.cell(r, 21, f"=IF(U{pr}=0, 0, IF(AC{pr}<=0, IF(IFERROR(INDEX(_Calc_Engine!$D${eng_start}:$D${eng_end}, U{pr}+1), 0)>0, U{pr}+1, 0), U{pr}))")
            ws.cell(r, 22, f"=IF(U{r}=0, 0, IF(AC{pr}<=0, IFERROR(INDEX(_Calc_Engine!$F${eng_start}:$F${eng_end}, U{r}), 0), AB{pr}))")
            ws.cell(r, 23, f"=IF(U{r}=0, 0, IF(AC{pr}<=0, IFERROR(INDEX(_Calc_Engine!$D${eng_start}:$D${eng_end}, U{r}), 0), AC{pr}))")

        ws.cell(r, 24, f'=OR(UPPER(TRIM(H{r}))="OFF", AND(ISNUMBER(H{r}), H{r}=0), COUNTIF($K$24:$K$28, B{r})>0, WEEKDAY(B{r},2)=7)')
        ws.cell(r, 25, f'=IF(COUNTIF($K$24:$K$28,B{r})>0, IFERROR(INDEX($J$24:$J$28,MATCH(B{r},$K$24:$K$28,0)),"Public Holiday"), IF(WEEKDAY(B{r},2)=7,"Sunday - Weekly Off", IF(OR(UPPER(TRIM(H{r}))="OFF",AND(ISNUMBER(H{r}),H{r}=0)),"Manual Off / Breakdown","")))')
        ws.cell(r, 26, f'=IF(U{r}=0, "IDLE", IF(X{r}, "OFF", IF(V{r}>0, "CHANGEOVER", "RUN")))')
        ws.cell(r, 27, f'=IF(Z{r}<>"RUN", 0, IF(ISNUMBER(H{r}), H{r}, IFERROR(INDEX(_Calc_Engine!$E${eng_start}:$E${eng_end}, U{r}), $N$3)))')
        ws.cell(r, 28, f'=IF(Z{r}="CHANGEOVER", MAX(0, V{r}-1), V{r})')
        ws.cell(r, 29, f'=IF(Z{r}="RUN", MAX(0, W{r}-G{r}), W{r})')
        ws.cell(r, 30, f'=IF(Z{r}="RUN", U{r}, 0)')
        ws.cell(r, 31, f'=TEXT(B{r},"yyyy-mm")')

        style_auto(ws.cell(r, 1, f'="Week "&MIN(5,INT((DAY(B{r})-1)/7)+1)'), fill=fill, align=ALIGN_CENTER)
        style_auto(ws.cell(r, 2, "=$K$3" if d_idx == 0 else f"=B{r-1}+1"), fill=fill, align=ALIGN_CENTER, num_format="dd-mmm-yyyy")
        style_auto(ws.cell(r, 3, f'=TEXT(B{r},"ddd")'), fill=fill, align=ALIGN_CENTER)
        style_auto(ws.cell(r, 4, f'=IF(Z{r}="RUN", IFERROR(INDEX(_Calc_Engine!$G${eng_start}:$G${eng_end}, U{r}),""), "-")'), fill=fill, align=ALIGN_CENTER)
        style_auto(ws.cell(r, 5, f'=IF(Z{r}="OFF",IF(COUNTIF($K$24:$K$28,B{r})>0,"HOLIDAY","WEEKLY OFF"),IF(Z{r}="CHANGEOVER","CHANGEOVER",IF(Z{r}="RUN",IFERROR(INDEX(_Calc_Engine!$H${eng_start}:$H${eng_end},U{r}),""),"IDLE")))'), fill=fill, align=ALIGN_LEFT)
        style_auto(ws.cell(r, 6, f'=IF(Z{r}="OFF", Y{r}, IF(Z{r}="CHANGEOVER", "{swap_label} -> "&IFERROR(INDEX(_Calc_Engine!$C${eng_start}:$C${eng_end},U{r}),""), IF(Z{r}="RUN", IFERROR(INDEX(_Calc_Engine!$C${eng_start}:$C${eng_end},U{r}),""), "No Orders Queued")))'), fill=fill, align=ALIGN_LEFT)
        style_auto(ws.cell(r, 7, f'=IF(Z{r}<>"RUN", 0, MIN(W{r}, AA{r}))'), fill=fill, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0")
        style_input(ws.cell(r, 8, None), num_format="#,##0", align=ALIGN_RIGHT)

    ws.row_dimensions[93].height = 22
    for col in range(1, 9):
        val = "90-DAY TOTAL" if col == 6 else ("=SUM(G3:G92)" if col == 7 else "")
        al = ALIGN_RIGHT if col in (6, 7) else ALIGN_CENTER
        nf = "#,##0" if col == 7 else None
        style_auto(ws.cell(93, col, val), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=al, num_format=nf, border=BORDER_TOTAL)

    ws.conditional_formatting.add("A3:H92", FormulaRule(formula=['$Z3="OFF"'], fill=PatternFill("solid", fgColor=GREY_OFF), font=Font(name=FONT_FAMILY, color="4B5563")))
    ws.conditional_formatting.add("A3:H92", FormulaRule(formula=['$Z3="CHANGEOVER"'], fill=PatternFill("solid", fgColor=AMBER_CO), font=Font(name=FONT_FAMILY, bold=True, color="92400E")))
    ws.conditional_formatting.add("Q8:R19", FormulaRule(formula=['OR(Q8="Over 90 Days",Q8="⚠️ Re-pick")'], fill=FILL_WARN, font=Font(name=FONT_FAMILY, bold=True, color=RED_WARN_FG)))

    widths = [9, 13, 6, 10, 18, 32, 12, 13, 3, 12, 20, 11, 32, 12, 11, 10, 10, 11]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    protect_sheet(ws)
    return ws


def build_tubes_daily_plan(wb, all_prods):
    ws = wb.create_sheet("Tubes_Daily_Plan")
    ws.views.sheetView[0].showGridLines = True
    style_single_banner(ws, 21, "TUBES DAILY PRODUCTION PLAN (Pline-04 & Pline-05) — 1. CUSTOMER -> 2. DIA -> 3. PRODUCT ON THE RIGHT")

    ws.row_dimensions[2].height = 24
    left_hdrs = [
        "Week", "Date", "Day",
        "Pline-04 Product", "Pline-04 Qty", "P4 Override",
        "Pline-05 Product", "Pline-05 Qty", "P5 Override", "Total Daily"
    ]
    for col, h in enumerate(left_hdrs, 1):
        c = ws.cell(2, col, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    ws.merge_cells("L2:U2")
    c_set = ws["L2"]
    c_set.value = "PLAN SETTINGS (EDIT YELLOW CELLS)"
    c_set.font = FONT_SEC
    c_set.fill = FILL_SEC_BANNER
    c_set.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.row_dimensions[3].height = 22
    style_auto(ws.cell(3, 12, "Start Date:"), fill=FILL_KPI_BG, font=FONT_KPI_LBL, align=ALIGN_RIGHT)
    style_input(ws.cell(3, 13, datetime.date(2026, 12, 4)), num_format="yyyy-mm-dd", align=ALIGN_CENTER)
    ws.merge_cells("N3:O3")
    style_auto(ws.cell(3, 14, "Default Qty / Line:"), fill=FILL_KPI_BG, font=FONT_KPI_LBL, align=ALIGN_RIGHT)
    style_auto(ws.cell(3, 15), fill=FILL_KPI_BG, font=FONT_KPI_LBL, align=ALIGN_RIGHT)
    style_input(ws.cell(3, 16, 22000), num_format="#,##0", align=ALIGN_CENTER)
    ws.merge_cells("Q3:S3")
    style_auto(ws.cell(3, 17, "Total Queued (Active):"), fill=FILL_KPI_BG, font=FONT_KPI_LBL, align=ALIGN_RIGHT)
    style_auto(ws.cell(3, 18), fill=FILL_KPI_BG)
    style_auto(ws.cell(3, 19), fill=FILL_KPI_BG)
    ws.merge_cells("T3:U3")
    style_auto(ws.cell(3, 20, '=SUMIFS(Q8:Q22,L8:L22,"<>HOLD",M8:M22,">0",P8:P22,"<>")'), fill=FILL_WHITE, font=FONT_DATA_BOLD, align=ALIGN_CENTER, num_format="#,##0")
    style_auto(ws.cell(3, 21), fill=FILL_WHITE)

    ws.merge_cells("L6:U6")
    c_ord = ws["L6"]
    c_ord.value = "ORDERS TO RUN (Pick Line, Priority #, then Customer -> Dia -> Product)"
    c_ord.font = FONT_SEC
    c_ord.fill = FILL_SEC_BANNER
    c_ord.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    q_hdrs = ["Line", "Pri #", "1. Customer", "2. Dia", "3. Tube Product", "Order Qty", "Daily Qty\n(Optional)", "Swap Day\n(0 or 1)", "Start", "Finish"]
    for idx, h in enumerate(q_hdrs, 12):
        c = ws.cell(7, idx, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    dv_line = DataValidation(type="list", formula1='"Pline-04,Pline-05,HOLD"', allow_blank=True)
    ws.add_data_validation(dv_line)
    dv_line.add("L8:L22")

    add_cascading_dv(ws, range(8, 23), "N", "O", "P", "LIST_CUST_TUBE", "DT")

    tube_samples = {
        8: ("Pline-04", 1, *find_prod(all_prods, "TUBE", 6206), 168018, None, 0),
        9: ("Pline-05", 1, *find_prod(all_prods, "TUBE", 5814), 120000, None, 0),
        10: ("Pline-05", 2, *find_prod(all_prods, "TUBE", 6515), 40032, None, 1),
        11: ("Pline-05", 3, *find_prod(all_prods, "TUBE", 6228), 22000, None, 1),
        12: ("Pline-05", 4, *find_prod(all_prods, "TUBE", 6530), 6700, None, 1),
    }

    for i in range(15):
        q = 8 + i
        r4 = 135 + i
        r5 = 155 + i
        fill = FILL_ZEBRA if q % 2 == 1 else FILL_WHITE
        samp = tube_samples.get(q)

        style_input(ws.cell(q, 12, samp[0] if samp else None), align=ALIGN_CENTER)
        style_input(ws.cell(q, 13, samp[1] if samp else None), align=ALIGN_CENTER)
        style_input(ws.cell(q, 14, samp[2] if samp else None), align=ALIGN_LEFT)
        style_input(ws.cell(q, 15, samp[3] if samp else None), align=ALIGN_CENTER)
        style_input(ws.cell(q, 16, samp[4] if samp else None), align=ALIGN_LEFT)
        style_input(ws.cell(q, 17, samp[5] if samp else None), num_format="#,##0", align=ALIGN_RIGHT)
        style_input(ws.cell(q, 18, samp[6] if samp else None), num_format="#,##0", align=ALIGN_RIGHT)
        style_input(ws.cell(q, 19, samp[7] if samp else None), num_format="0", align=ALIGN_CENTER)

        key_q = f'N{q}&"|"&O{q}&"|"&P{q}'
        style_auto(
            ws.cell(
                q, 20,
                f'=IF(OR(N{q}="",Q{q}=""),"",IF(UPPER(TRIM(L{q}))="HOLD","ON HOLD",'
                f'IF(COUNTIF(Product_Catalog!$A$4:$A$58,{key_q})=0,"⚠️ Re-pick",'
                f'IF(L{q}="Pline-04",IF(NOT(ISNUMBER(_Calc_Engine!M{r4})),"",IFERROR(INDEX($B$3:$B$92,MATCH(_Calc_Engine!M{r4},$AG$3:$AG$92,0)),"Over 90 Days")),'
                f'IF(L{q}="Pline-05",IF(NOT(ISNUMBER(_Calc_Engine!M{r5})),"",IFERROR(INDEX($B$3:$B$92,MATCH(_Calc_Engine!M{r5},$AR$3:$AR$92,0)),"Over 90 Days")),"")))))'
            ),
            fill=fill, align=ALIGN_CENTER, num_format="dd-mmm"
        )
        style_auto(
            ws.cell(
                q, 21,
                f'=IF(OR(N{q}="",Q{q}=""),"",IF(UPPER(TRIM(L{q}))="HOLD","ON HOLD",'
                f'IF(COUNTIF(Product_Catalog!$A$4:$A$58,{key_q})=0,"⚠️ Re-pick",'
                f'IF(L{q}="Pline-04",IF(NOT(ISNUMBER(_Calc_Engine!M{r4})),"",IF(SUMIF($AG$3:$AG$92,_Calc_Engine!M{r4},$E$3:$E$92)<Q{q},"Over 90 Days",IFERROR(LOOKUP(2,1/($AG$3:$AG$92=_Calc_Engine!M{r4}),$B$3:$B$92),""))),'
                f'IF(L{q}="Pline-05",IF(NOT(ISNUMBER(_Calc_Engine!M{r5})),"",IF(SUMIF($AR$3:$AR$92,_Calc_Engine!M{r5},$H$3:$H$92)<Q{q},"Over 90 Days",IFERROR(LOOKUP(2,1/($AR$3:$AR$92=_Calc_Engine!M{r5}),$B$3:$B$92),""))),"")))))'
            ),
            fill=fill, align=ALIGN_CENTER, num_format="dd-mmm"
        )

    t23 = {
        12: ("TOTAL", ALIGN_CENTER, None),
        14: ('=COUNTIFS(L8:L22,"Pline-04",M8:M22,">0")+COUNTIFS(L8:L22,"Pline-05",M8:M22,">0")&" Active / "&COUNTIF(L8:L22,"HOLD")&" Hold"', ALIGN_LEFT, None),
        17: ('=SUMIFS(Q8:Q22,L8:L22,"<>HOLD",M8:M22,">0",P8:P22,"<>")', ALIGN_RIGHT, "#,##0"),
    }
    for col in range(12, 22):
        v, al, nf = t23.get(col, ("", ALIGN_CENTER, None))
        style_auto(ws.cell(23, col, v), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=al, num_format=nf, border=BORDER_TOTAL)

    ws.merge_cells("L25:N25")
    c_hol = ws["L25"]
    c_hol.value = "PUBLIC HOLIDAYS (AUTO-SKIPPED)"
    c_hol.font = FONT_SEC
    c_hol.fill = FILL_SEC_BANNER
    c_hol.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for idx, h in enumerate(["Holiday Name", "Date", "Status"], 12):
        c = ws.cell(26, idx, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    holidays_default = [("Quaid-e-Azam Day", datetime.date(2026, 12, 25)), (None, None), (None, None), (None, None), (None, None)]
    for i, (hname, hdate) in enumerate(holidays_default):
        hr = 27 + i
        style_input(ws.cell(hr, 12, hname), align=ALIGN_LEFT)
        style_input(ws.cell(hr, 13, hdate), num_format="yyyy-mm-dd", align=ALIGN_CENTER)
        style_auto(ws.cell(hr, 14, f'=IF(ISNUMBER(M{hr}),"OFF","")'), fill=FILL_ZEBRA, align=ALIGN_CENTER)

    ws.merge_cells("L33:P33")
    c_wk = ws["L33"]
    c_wk.value = "WEEKLY SUMMARY (START MONTH)"
    c_wk.font = FONT_SEC
    c_wk.fill = FILL_SEC_BANNER
    c_wk.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for idx, h in enumerate(["Period", "Pline-04 Qty", "Pline-05 Qty", "Total Tubes", "Status"], 12):
        c = ws.cell(34, idx, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    for w_idx in range(1, 6):
        r = 34 + w_idx
        fill = FILL_ZEBRA if r % 2 == 1 else FILL_WHITE
        style_auto(ws.cell(r, 12, f"Week {w_idx}"), fill=fill, font=FONT_DATA_BOLD, align=ALIGN_CENTER)
        style_auto(ws.cell(r, 13, f'=SUMIFS($E$3:$E$92,$A$3:$A$92,L{r},$AT$3:$AT$92,TEXT($M$3,"yyyy-mm"))'), fill=fill, align=ALIGN_RIGHT, num_format="#,##0")
        style_auto(ws.cell(r, 14, f'=SUMIFS($H$3:$H$92,$A$3:$A$92,L{r},$AT$3:$AT$92,TEXT($M$3,"yyyy-mm"))'), fill=fill, align=ALIGN_RIGHT, num_format="#,##0")
        style_auto(ws.cell(r, 15, f"=M{r}+N{r}"), fill=fill, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0")
        style_auto(ws.cell(r, 16, f'=IF(O{r}=0,"Idle / Off","Active")'), fill=fill, align=ALIGN_CENTER)

    style_auto(ws.cell(40, 12, "Later Months"), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_CENTER, border=BORDER_TOTAL)
    style_auto(ws.cell(40, 13, '=SUMIFS($E$3:$E$92,$AT$3:$AT$92,"<>"&TEXT($M$3,"yyyy-mm"))'), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0", border=BORDER_TOTAL)
    style_auto(ws.cell(40, 14, '=SUMIFS($H$3:$H$92,$AT$3:$AT$92,"<>"&TEXT($M$3,"yyyy-mm"))'), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0", border=BORDER_TOTAL)
    style_auto(ws.cell(40, 15, "=M40+N40"), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0", border=BORDER_TOTAL)
    style_auto(ws.cell(40, 16, '=IF(O40>0,"Continues After Start Month","Finishes in Start Month")'), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=ALIGN_CENTER, border=BORDER_TOTAL)

    # Compact On-Sheet Quick Guide (L42:U48)
    ws.merge_cells("L42:U42")
    c_qg = ws["L42"]
    c_qg.value = "QUICK GUIDE (NO PLANNING EXPERIENCE NEEDED)"
    c_qg.font = FONT_SEC
    c_qg.fill = FILL_SUBHEADER
    c_qg.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    qg_rows = [
        ("1. Yellow = Edit Only", "White and grey cells are locked automatic formulas — nothing can break."),
        ("2. Assign & Pick", "Pick Line (Pline-04 / Pline-05), Priority #, Customer -> Dia -> Product -> Order Qty."),
        ("3. Switch or Pause", "Move an order between Pline-04 & Pline-05 anytime, or set Line = HOLD to pause."),
        ("4. Swap & Daily Qty", "Put Swap Day = 0 if changed on Sunday, 1 if it takes a workday. Edit Daily Qty anytime."),
        ("5. Breakdown / Holiday", "Type 0 or OFF in P4/P5 Override for a single-line breakdown, or add holiday dates above."),
        ("6. New Month / New SKU", "Change Start Date (M3) to start fresh. Need a new SKU? Send file + voice note to AI."),
    ]
    for idx, (qk, qv) in enumerate(qg_rows, 43):
        ws.row_dimensions[idx].height = 24
        ws.merge_cells(start_row=idx, start_column=12, end_row=idx, end_column=14)
        ws.merge_cells(start_row=idx, start_column=15, end_row=idx, end_column=21)
        style_auto(ws.cell(idx, 12, qk), fill=FILL_KPI_BG, font=FONT_DATA_BOLD, align=ALIGN_LEFT)
        style_auto(ws.cell(idx, 13), fill=FILL_KPI_BG)
        style_auto(ws.cell(idx, 14), fill=FILL_KPI_BG)
        style_auto(ws.cell(idx, 15, qv), fill=FILL_WHITE, font=FONT_DATA, align=ALIGN_LEFT)
        for col in range(16, 22):
            style_auto(ws.cell(idx, col), fill=FILL_WHITE)

    p4_hdrs = ["P4_StartSlot", "P4_StartCO", "P4_StartRem", "P4_IsOff", "P4_OffReason", "P4_Mode", "P4_DayCap", "P4_EndCO", "P4_EndRem", "P4_RunSlot"]
    p5_hdrs = ["P5_StartSlot", "P5_StartCO", "P5_StartRem", "P5_IsOff", "P5_OffReason", "P5_Mode", "P5_DayCap", "P5_EndCO", "P5_EndRem", "P5_RunSlot"]
    for idx, h in enumerate(p4_hdrs, 24):
        ws.cell(2, idx, h)
        ws.column_dimensions[get_column_letter(idx)].hidden = True
    for idx, h in enumerate(p5_hdrs, 35):
        ws.cell(2, idx, h)
        ws.column_dimensions[get_column_letter(idx)].hidden = True
    ws.cell(2, 46, "YearMonth")
    ws.column_dimensions[get_column_letter(46)].hidden = True

    for d_idx in range(90):
        r = 3 + d_idx
        fill = FILL_ZEBRA if r % 2 == 1 else FILL_WHITE
        ws.row_dimensions[r].height = 20

        if d_idx == 0:
            ws.cell(r, 24, "=IF(_Calc_Engine!$D$135>0, 1, 0)")
            ws.cell(r, 25, f"=IF(X{r}=0, 0, _Calc_Engine!$F$135)")
            ws.cell(r, 26, f"=IF(X{r}=0, 0, _Calc_Engine!$D$135)")
        else:
            pr = r - 1
            ws.cell(r, 24, f"=IF(X{pr}=0, 0, IF(AF{pr}<=0, IF(IFERROR(INDEX(_Calc_Engine!$D$135:$D$149, X{pr}+1), 0)>0, X{pr}+1, 0), X{pr}))")
            ws.cell(r, 25, f"=IF(X{r}=0, 0, IF(AF{pr}<=0, IFERROR(INDEX(_Calc_Engine!$F$135:$F$149, X{r}), 0), AE{pr}))")
            ws.cell(r, 26, f"=IF(X{r}=0, 0, IF(AF{pr}<=0, IFERROR(INDEX(_Calc_Engine!$D$135:$D$149, X{r}), 0), AF{pr}))")

        ws.cell(r, 27, f'=OR(UPPER(TRIM(F{r}))="OFF", AND(ISNUMBER(F{r}), F{r}=0), COUNTIF($M$27:$M$31, B{r})>0, WEEKDAY(B{r},2)=7)')
        ws.cell(r, 28, f'=IF(COUNTIF($M$27:$M$31,B{r})>0, IFERROR(INDEX($L$27:$L$31,MATCH(B{r},$M$27:$M$31,0)),"Public Holiday"), IF(WEEKDAY(B{r},2)=7,"Sunday - Weekly Off", IF(OR(UPPER(TRIM(F{r}))="OFF",AND(ISNUMBER(F{r}),F{r}=0)),"Manual Off","")))')
        ws.cell(r, 29, f'=IF(X{r}=0, "IDLE", IF(AA{r}, "OFF", IF(Y{r}>0, "CHANGEOVER", "RUN")))')
        ws.cell(r, 30, f'=IF(AC{r}<>"RUN", 0, IF(ISNUMBER(F{r}), F{r}, IFERROR(INDEX(_Calc_Engine!$E$135:$E$149, X{r}), $P$3)))')
        ws.cell(r, 31, f'=IF(AC{r}="CHANGEOVER", MAX(0, Y{r}-1), Y{r})')
        ws.cell(r, 32, f'=IF(AC{r}="RUN", MAX(0, Z{r}-E{r}), Z{r})')
        ws.cell(r, 33, f'=IF(AC{r}="RUN", X{r}, 0)')

        if d_idx == 0:
            ws.cell(r, 35, "=IF(_Calc_Engine!$D$155>0, 1, 0)")
            ws.cell(r, 36, f"=IF(AI{r}=0, 0, _Calc_Engine!$F$155)")
            ws.cell(r, 37, f"=IF(AI{r}=0, 0, _Calc_Engine!$D$155)")
        else:
            pr = r - 1
            ws.cell(r, 35, f"=IF(AI{pr}=0, 0, IF(AQ{pr}<=0, IF(IFERROR(INDEX(_Calc_Engine!$D$155:$D$169, AI{pr}+1), 0)>0, AI{pr}+1, 0), AI{pr}))")
            ws.cell(r, 36, f"=IF(AI{r}=0, 0, IF(AQ{pr}<=0, IFERROR(INDEX(_Calc_Engine!$F$155:$F$169, AI{r}), 0), AP{pr}))")
            ws.cell(r, 37, f"=IF(AI{r}=0, 0, IF(AQ{pr}<=0, IFERROR(INDEX(_Calc_Engine!$D$155:$D$169, AI{r}), 0), AQ{pr}))")

        ws.cell(r, 38, f'=OR(UPPER(TRIM(I{r}))="OFF", AND(ISNUMBER(I{r}), I{r}=0), COUNTIF($M$27:$M$31, B{r})>0, WEEKDAY(B{r},2)=7)')
        ws.cell(r, 39, f'=IF(COUNTIF($M$27:$M$31,B{r})>0, IFERROR(INDEX($L$27:$L$31,MATCH(B{r},$M$27:$M$31,0)),"Public Holiday"), IF(WEEKDAY(B{r},2)=7,"Sunday - Weekly Off", IF(OR(UPPER(TRIM(I{r}))="OFF",AND(ISNUMBER(I{r}),I{r}=0)),"Manual Off","")))')
        ws.cell(r, 40, f'=IF(AI{r}=0, "IDLE", IF(AL{r}, "OFF", IF(AJ{r}>0, "CHANGEOVER", "RUN")))')
        ws.cell(r, 41, f'=IF(AN{r}<>"RUN", 0, IF(ISNUMBER(I{r}), I{r}, IFERROR(INDEX(_Calc_Engine!$E$155:$E$169, AI{r}), $P$3)))')
        ws.cell(r, 42, f'=IF(AN{r}="CHANGEOVER", MAX(0, AJ{r}-1), AJ{r})')
        ws.cell(r, 43, f'=IF(AN{r}="RUN", MAX(0, AK{r}-H{r}), AK{r})')
        ws.cell(r, 44, f'=IF(AN{r}="RUN", AI{r}, 0)')
        ws.cell(r, 46, f'=TEXT(B{r},"yyyy-mm")')

        style_auto(ws.cell(r, 1, f'="Week "&MIN(5,INT((DAY(B{r})-1)/7)+1)'), fill=fill, align=ALIGN_CENTER)
        style_auto(ws.cell(r, 2, "=$M$3" if d_idx == 0 else f"=B{r-1}+1"), fill=fill, align=ALIGN_CENTER, num_format="dd-mmm-yyyy")
        style_auto(ws.cell(r, 3, f'=TEXT(B{r},"ddd")'), fill=fill, align=ALIGN_CENTER)

        style_auto(ws.cell(r, 4, f'=IF(AC{r}="OFF", AB{r}, IF(AC{r}="CHANGEOVER", "Swap -> "&IFERROR(INDEX(_Calc_Engine!$C$135:$C$149,X{r}),""), IF(AC{r}="RUN", IFERROR(INDEX(_Calc_Engine!$C$135:$C$149,X{r}),"")&" ("&IFERROR(INDEX(_Calc_Engine!$G$135:$G$149,X{r}),"")&")", "Idle")))'), fill=fill, align=ALIGN_LEFT)
        style_auto(ws.cell(r, 5, f'=IF(AC{r}<>"RUN", 0, MIN(Z{r}, AD{r}))'), fill=fill, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0")
        style_input(ws.cell(r, 6, None), num_format="#,##0", align=ALIGN_RIGHT)

        style_auto(ws.cell(r, 7, f'=IF(AN{r}="OFF", AM{r}, IF(AN{r}="CHANGEOVER", "Swap -> "&IFERROR(INDEX(_Calc_Engine!$C$155:$C$169,AI{r}),""), IF(AN{r}="RUN", IFERROR(INDEX(_Calc_Engine!$C$155:$C$169,AI{r}),"")&" ("&IFERROR(INDEX(_Calc_Engine!$G$155:$G$169,AI{r}),"")&")", "Idle")))'), fill=fill, align=ALIGN_LEFT)
        style_auto(ws.cell(r, 8, f'=IF(AN{r}<>"RUN", 0, MIN(AK{r}, AO{r}))'), fill=fill, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0")
        style_input(ws.cell(r, 9, None), num_format="#,##0", align=ALIGN_RIGHT)
        style_auto(ws.cell(r, 10, f"=E{r}+H{r}"), fill=fill, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0")

    ws.row_dimensions[93].height = 22
    t93 = {4: ("90-DAY TOTALS", ALIGN_RIGHT, None), 5: ("=SUM(E3:E92)", ALIGN_RIGHT, "#,##0"), 8: ("=SUM(H3:H92)", ALIGN_RIGHT, "#,##0"), 10: ("=SUM(J3:J92)", ALIGN_RIGHT, "#,##0")}
    for col in range(1, 11):
        v, al, nf = t93.get(col, ("", ALIGN_CENTER, None))
        style_auto(ws.cell(93, col, v), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=al, num_format=nf, border=BORDER_TOTAL)

    ws.conditional_formatting.add("D3:F92", FormulaRule(formula=['$AC3="OFF"'], fill=PatternFill("solid", fgColor=GREY_OFF), font=Font(name=FONT_FAMILY, color="4B5563")))
    ws.conditional_formatting.add("D3:F92", FormulaRule(formula=['$AC3="CHANGEOVER"'], fill=PatternFill("solid", fgColor=AMBER_CO), font=Font(name=FONT_FAMILY, bold=True, color="92400E")))
    ws.conditional_formatting.add("G3:I92", FormulaRule(formula=['$AN3="OFF"'], fill=PatternFill("solid", fgColor=GREY_OFF), font=Font(name=FONT_FAMILY, color="4B5563")))
    ws.conditional_formatting.add("G3:I92", FormulaRule(formula=['$AN3="CHANGEOVER"'], fill=PatternFill("solid", fgColor=AMBER_CO), font=Font(name=FONT_FAMILY, bold=True, color="92400E")))
    ws.conditional_formatting.add("T8:U22", FormulaRule(formula=['OR(T8="Over 90 Days",T8="⚠️ Re-pick")'], fill=FILL_WARN, font=Font(name=FONT_FAMILY, bold=True, color=RED_WARN_FG)))

    widths = [9, 13, 6, 33, 12, 11, 33, 12, 11, 12, 3, 10, 8, 20, 9, 32, 11, 10, 9, 10, 11]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    protect_sheet(ws)
    return ws


def build_order_calculator(wb, all_prods):
    ws = wb.create_sheet("Raw_Material_Calculator")
    ws.views.sheetView[0].showGridLines = True
    style_single_banner(ws, 14, "RAW MATERIAL CALCULATOR (TUBES + PET + AEROSOL) — 1. CUSTOMER -> 2. SIZE -> 3. PRODUCT -> 4. QTY")

    ws.merge_cells("A2:N2")
    c2 = ws["A2"]
    c2.value = "Edit YELLOW cells on the LEFT (up to 25 orders across Tubes, PET & Aerosol). Only raw materials needed (> 0) appear on the RIGHT."
    c2.font = FONT_SUBTITLE
    c2.fill = FILL_SUBHEADER
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    ws.merge_cells("A3:F3")
    c_l = ws["A3"]
    c_l.value = "1. ENTER CUSTOMER ORDERS (ALL 3 DIVISIONS)"
    c_l.font = FONT_SEC
    c_l.fill = FILL_SEC_BANNER
    c_l.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.merge_cells("H3:N3")
    c_r = ws["H3"]
    c_r.value = "2. TOTAL REQUIRED MATERIALS (AUTO-FILTERED — ONLY ITEMS NEEDED > 0)"
    c_r.font = FONT_SEC
    c_r.fill = FILL_SEC_BANNER
    c_r.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[3].height = 22

    ws.row_dimensions[4].height = 24
    left_hdrs = ["#", "1. Customer", "2. Dia / ML / Size", "3. Product Name", "Order Qty", "Div / BOM Check"]
    for col, h in enumerate(left_hdrs, 1):
        c = ws.cell(4, col, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    right_hdrs = ["Division", "Category", "Item ID", "Material Name", "UOM", "Required Qty (Gross)", "Used By"]
    for idx, h in enumerate(right_hdrs, 8):
        c = ws.cell(4, idx, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
        c.protection = openpyxl.styles.Protection(locked=True)

    # Hidden Col P (16) stores resolved SKU_Key (e.g. TUBE-6206, PET-8001, AERO-9001)
    ws.cell(4, 16, "SKU_Key_Helper")
    ws.column_dimensions["P"].hidden = True

    add_cascading_dv(ws, range(5, 30), "B", "C", "D", "LIST_CUST_ALL", "DA")

    samples = {
        5: (*find_prod(all_prods, "TUBE", 6206), 168018),
        6: (*find_prod(all_prods, "TUBE", 5814), 120000),
        7: (*find_prod(all_prods, "TUBE", 6515), 40032),
        8: (*find_prod(all_prods, "TUBE", 6228), 22000),
        9: (*find_prod(all_prods, "TUBE", 6530), 6700),
        10: (*find_prod(all_prods, "PET", 8006), 36520),
        11: (*find_prod(all_prods, "PET", 8007), 20000),
        12: (*find_prod(all_prods, "PET", 8011), 8120),
        13: (*find_prod(all_prods, "PET", 8015), 9480),
        14: (*find_prod(all_prods, "PET", 8020), 25000),
        15: (*find_prod(all_prods, "PET", 8001), 349727),
        16: (*find_prod(all_prods, "AEROSOL", 9001), 100000),
    }

    for r in range(5, 30):
        fill = FILL_ZEBRA if r % 2 == 1 else FILL_WHITE
        ws.row_dimensions[r].height = 20
        samp = samples.get(r)
        style_auto(ws.cell(r, 1, r - 4), fill=fill, align=ALIGN_CENTER)
        style_input(ws.cell(r, 2, samp[0] if samp else None), align=ALIGN_LEFT)
        style_input(ws.cell(r, 3, samp[1] if samp else None), align=ALIGN_CENTER)
        style_input(ws.cell(r, 4, samp[2] if samp else None), align=ALIGN_LEFT)
        style_input(ws.cell(r, 5, samp[3] if samp else None), num_format="#,##0", align=ALIGN_RIGHT)
        key_expr = f'B{r}&"|"&C{r}&"|"&D{r}'
        style_auto(
            ws.cell(
                r, 6,
                f'=IF(AND(B{r}="",C{r}="",D{r}=""),"",IF(OR(B{r}="",C{r}="",D{r}=""),"⚠️ Re-pick",'
                f'IFERROR(INDEX(Product_Catalog!$B$4:$B$110,MATCH({key_expr},Product_Catalog!$A$4:$A$110,0))&" — "&'
                f'INDEX(Product_Catalog!$N$4:$N$110,MATCH({key_expr},Product_Catalog!$A$4:$A$110,0)),"⚠️ Re-pick")))'
            ),
            fill=fill, align=ALIGN_CENTER
        )
        ws.cell(
            r, 16,
            f'=IF(OR(B{r}="",C{r}="",D{r}=""),"",IFERROR(INDEX(Product_Catalog!$C$4:$C$110,MATCH({key_expr},Product_Catalog!$A$4:$A$110,0)),""))'
        )

    ws.row_dimensions[30].height = 22
    l_tots = [
        (1, "TOTAL", ALIGN_CENTER, None),
        (2, '=COUNTIFS(P5:P29,"<>",E5:E29,">0")&" Active Order(s)"', ALIGN_LEFT, None),
        (3, "-", ALIGN_CENTER, None),
        (4, "-", ALIGN_CENTER, None),
        (5, "=SUM(E5:E29)", ALIGN_RIGHT, "#,##0"),
        (6, '=IF(COUNTIF(F5:F29,"*Incomplete*")+COUNTIF(F5:F29,"*Re-pick*")>0,"⚠️ Check BOM / Re-pick","All OK")', ALIGN_CENTER, None),
    ]
    for col, val, al, nf in l_tots:
        style_auto(ws.cell(30, col, val), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=al, num_format=nf, border=BORDER_TOTAL)

    ws.conditional_formatting.add(
        "F5:F29",
        FormulaRule(formula=['OR(ISNUMBER(SEARCH("Incomplete",F5)),ISNUMBER(SEARCH("Re-pick",F5)))'], fill=FILL_WARN, font=Font(name=FONT_FAMILY, bold=True, color=RED_WARN_FG))
    )

    # Compact On-Sheet Quick Guide (A32:F37)
    ws.merge_cells("A32:F32")
    c_qg = ws["A32"]
    c_qg.value = "QUICK GUIDE (NO PLANNING EXPERIENCE NEEDED)"
    c_qg.font = FONT_SEC
    c_qg.fill = FILL_SUBHEADER
    c_qg.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    qg_rows = [
        ("1. Yellow = Edit Only", "Only edit yellow cells on the left. Clear old rows when starting a fresh calculation."),
        ("2. Pick Any Product", "Pick 1. Customer -> 2. Dia/ML/Size -> 3. Product Name -> type Order Qty."),
        ("3. Auto Material List", "Only materials needed (> 0) appear automatically on the right (Tubes + PET + Aerosol)."),
        ("4. Warning Flags", "'⚠️ Re-pick' = re-select Size & Product after changing Customer. '⚠️ Incomplete BOM' = confirm rates with store."),
        ("5. Need a New SKU?", "Send this file + voice note to AI and tell it the new product & BOM rates — it will add & update everything."),
    ]
    for idx, (qk, qv) in enumerate(qg_rows, 33):
        ws.merge_cells(start_row=idx, start_column=1, end_row=idx, end_column=2)
        ws.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=6)
        style_auto(ws.cell(idx, 1, qk), fill=FILL_KPI_BG, font=FONT_DATA_BOLD, align=ALIGN_LEFT)
        style_auto(ws.cell(idx, 2), fill=FILL_KPI_BG)
        style_auto(ws.cell(idx, 3, qv), fill=FILL_WHITE, font=FONT_DATA, align=ALIGN_LEFT)
        for col in range(4, 7):
            style_auto(ws.cell(idx, col), fill=FILL_WHITE)
        ws.row_dimensions[idx].height = 22

    # Right Side Rows 5..114 (110 material slots, Cols H..N)
    for idx in range(110):
        r = 5 + idx
        n = idx + 1
        fill = FILL_ZEBRA if r % 2 == 1 else FILL_WHITE
        if r >= 31:
            ws.row_dimensions[r].height = 19

        c_div = ws.cell(r, 8, f'=IFERROR(INDEX(_Calc_Engine!$B$3:$B$112,MATCH({n},_Calc_Engine!$I$3:$I$112,0)),"")')
        c_cat = ws.cell(r, 9, f'=IFERROR(INDEX(_Calc_Engine!$C$3:$C$112,MATCH({n},_Calc_Engine!$I$3:$I$112,0)),"")')
        c_iid = ws.cell(r, 10, f'=IFERROR(INDEX(_Calc_Engine!$D$3:$D$112,MATCH({n},_Calc_Engine!$I$3:$I$112,0)),"")')
        c_nam = ws.cell(r, 11, f'=IFERROR(INDEX(_Calc_Engine!$E$3:$E$112,MATCH({n},_Calc_Engine!$I$3:$I$112,0)),"")')
        c_uom = ws.cell(r, 12, f'=IFERROR(INDEX(_Calc_Engine!$F$3:$F$112,MATCH({n},_Calc_Engine!$I$3:$I$112,0)),"")')
        c_req = ws.cell(r, 13, f'=IFERROR(INDEX(_Calc_Engine!$G$3:$G$112,MATCH({n},_Calc_Engine!$I$3:$I$112,0)),"")')
        c_use = ws.cell(r, 14, f'=IFERROR(INDEX(_Calc_Engine!$J$3:$J$112,MATCH({n},_Calc_Engine!$I$3:$I$112,0)),"")')

        style_auto(c_div, fill=fill, font=FONT_DATA_BOLD, align=ALIGN_CENTER)
        style_auto(c_cat, fill=fill, font=FONT_DATA_BOLD, align=ALIGN_CENTER)
        style_auto(c_iid, fill=fill, align=ALIGN_CENTER)
        style_auto(c_nam, fill=fill, align=ALIGN_LEFT)
        style_auto(c_uom, fill=fill, align=ALIGN_CENTER)
        style_auto(c_req, fill=fill, font=FONT_DATA_BOLD, align=ALIGN_RIGHT, num_format="#,##0.00")
        style_auto(c_use, fill=fill, align=ALIGN_LEFT)

    sum_row = 115
    ws.row_dimensions[sum_row].height = 22
    r_tots = {
        8: ("TOTAL", ALIGN_CENTER, None),
        11: ('=COUNT(M5:M114)&" Material Items Needed"', ALIGN_LEFT, None),
        13: ("=SUM(M5:M114)", ALIGN_RIGHT, "#,##0.00"),
    }
    for col in range(8, 15):
        v, al, nf = r_tots.get(col, ("", ALIGN_CENTER, None))
        style_auto(ws.cell(sum_row, col, v), fill=FILL_TOTAL, font=FONT_DATA_BOLD, align=al, num_format=nf, border=BORDER_TOTAL)

    widths = [5, 22, 13, 34, 12, 22, 3, 10, 15, 10, 34, 7, 17, 28]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A5"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    protect_sheet(ws)
    return ws


def build_ai_context(wb, cust_all_count, tubes, pets, aerosols, sec_info, sorted_mats):
    ws = wb.create_sheet("AI_Context")
    ws.views.sheetView[0].showGridLines = True
    style_single_banner(ws, 5, "AI_CONTEXT — UNIFIED 3-DIVISION PLANT BRAIN, FUTURE-AI CONTRACT & LIVE HEALTH CHECK")
    ws.row_dimensions[2].height = 20

    # Section 0: Live System Health Check
    ws.merge_cells("A3:E3")
    c0 = ws["A3"]
    c0.value = "0. LIVE SYSTEM HEALTH CHECK (IF ANY CELL SHOWS ❌ OR ⚠️, SEND THIS FILE TO AI)"
    c0.font = FONT_SEC
    c0.fill = FILL_SEC_BANNER
    c0.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[3].height = 22

    health_checks = [
        ("Raw Material Calculator Check", '=IF(ISERROR(SUM(Raw_Material_Calculator!M5:M114)),"❌ Formula Error — Send File to AI","✅ OK")'),
        ("PET Daily Plan Check", '=IF(ISERROR(SUM(PET_Daily_Plan!G3:G92)),"❌ Formula Error — Send File to AI",IF(COUNTIF(PET_Daily_Plan!R8:R19,"Over 90 Days")>0,"⚠️ Orders Exceed 90-Day Sheet (Increase Daily Qty or Split)","✅ OK"))'),
        ("Tubes Daily Plan Check", '=IF(ISERROR(SUM(Tubes_Daily_Plan!J3:J92)),"❌ Formula Error — Send File to AI",IF(COUNTIF(Tubes_Daily_Plan!U8:U22,"Over 90 Days")>0,"⚠️ Orders Exceed 90-Day Sheet (Increase Daily Qty or Split)","✅ OK"))'),
        ("Aerosol Daily Plan Check", '=IF(ISERROR(SUM(Aerosol_Daily_Plan!G3:G92)),"❌ Formula Error — Send File to AI",IF(COUNTIF(Aerosol_Daily_Plan!R8:R19,"Over 90 Days")>0,"⚠️ Orders Exceed 90-Day Sheet (Increase Daily Qty or Split)","✅ OK"))'),
        ("Dropdown Lists Check", f'=IF(COUNTA(_Lists!A2:A100)>={cust_all_count},"✅ "&COUNTA(_Lists!A2:A100)&" Customers / All 3-Division Cascading Lists Active","⚠️ _Lists Modified")'),
    ]
    r = 4
    for lbl, formula in health_checks:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        style_auto(ws.cell(r, 1, lbl), fill=FILL_KPI_BG, font=FONT_DATA_BOLD, align=ALIGN_LEFT)
        style_auto(ws.cell(r, 2, formula), fill=FILL_OK, font=FONT_DATA_BOLD, align=ALIGN_LEFT)
        for col in range(3, 6):
            style_auto(ws.cell(r, col), fill=FILL_OK)
        ws.row_dimensions[r].height = 22
        r += 1
    ws.conditional_formatting.add("B4:E8", FormulaRule(formula=['OR(ISNUMBER(SEARCH("❌",B4)),ISNUMBER(SEARCH("⚠️",B4)))'], fill=FILL_WARN, font=Font(name=FONT_FAMILY, bold=True, color=RED_WARN_FG)))
    r += 1

    blocks = [
        ("1. MANDATORY SELF-UPDATING AI CONTRACT (READ FIRST BEFORE ANY EDIT)", [
            ("Who You Are Helping", "Non-technical Production Manager overseeing consolidated Tubes, PET Bottles, and Monobloc Aerosol Cans in one plant. He sends this Excel workbook + a voice note (English, Urdu, or Roman Urdu)."),
            ("Rule 1 — Never Break Formulas", "For daily schedule/order edits, ONLY modify YELLOW input cells. NEVER overwrite formula cells or hidden _Calc_Engine state-machine rows."),
            ("Rule 2 — Keep Segregation Intact", "Product_Catalog and BOM are strictly segregated into 3 sections (TUBE, PET, AEROSOL) with pre-wired blank buffer rows. Always use SKU_Key (TUBE-/PET-/AEROSOL-) and Mat_Key (TUBE-/PET-/AEROSOL-) because Tubex and Aerosol share overlapping PID numbers (e.g. 9002, 9004)."),
            ("Rule 3 — Preserve Division BOM Physics", "TUBES & PET use Additive Scrap: Gross = Net * (1 + Scrap%). AEROSOL uses Yield-Inverse Physics: Gross = Net / (1 - Waste%). NEVER mix these two formulas!"),
            ("Rule 4 — Mandatory AI_Context Self-Update", "Whenever you add/modify a product, BOM, size, or customer, you MUST: (a) update _Lists & Workbook Defined Names, (b) verify Section 0 Health Checks show ✅ OK, and (c) UPDATE Section 6 below (Live Counts + append a row to the Change Log) before returning the file so the next AI session stays 100% accurate without Sikander!"),
        ]),
        ("2. COMPLETE 3-DIVISION WORKBOOK & CELL MAP", [
            ("PET_Daily_Plan", "YELLOW: K3 (Start Date), N3 (Default Qty=10000), J8:J19 (Pri# or HOLD), K8:K19 (1. Customer =LIST_CUST_PET), L8:L19 (2. ML =INDIRECT DP_), M8:M19 (3. Product =INDIRECT P_), N8:N19 (Qty), O8:O19 (Daily Qty), P8:P19 (Swap Day), J24:K28 (Holidays), H3:H92 (Day Override). Hidden state machine: U3:AE92; _Calc_Engine rows 118..129."),
            ("Tubes_Daily_Plan", "YELLOW: M3 (Start Date), P3 (Default Qty/Line=22000), L8:L22 (Pline-04/Pline-05/HOLD), M8:M22 (Pri#), N8:N22 (1. Customer =LIST_CUST_TUBE), O8:O22 (2. Dia =INDIRECT DT_), P8:P22 (3. Product =INDIRECT P_), Q8:Q22 (Qty), R8:R22 (Daily Qty), S8:S22 (Swap Day), L27:M31 (Holidays), F3:F92 (P4 Override), I3:I92 (P5 Override). Hidden state machines: X3:AT92; _Calc_Engine rows 135..149 & 155..169."),
            ("Aerosol_Daily_Plan", "YELLOW: K3 (Start Date), N3 (Default Cans=15000), J8:J19 (Pri# or HOLD), K8:K19 (1. Customer =LIST_CUST_AERO), L8:L19 (2. Size =INDIRECT DR_), M8:M19 (3. Product =INDIRECT P_), N8:N19 (Qty), O8:O19 (Daily Qty), P8:P19 (Swap Day), J24:K28 (Holidays), H3:H92 (Day Override). Hidden state machine: U3:AE92; _Calc_Engine rows 175..186."),
            ("Raw_Material_Calculator", "YELLOW: B5:B29 (1. Customer =LIST_CUST_ALL), C5:C29 (2. Size =INDIRECT DA_), D5:D29 (3. Product =INDIRECT P_), E5:E29 (Order Qty). Hidden SKU_Key: P5:P29. Filtered Materials Needed (>0): H5:N114 (Row 115 Total). _Calc_Engine Block 1: Rows 3..112 (110 slots)."),
            ("Product_Catalog & BOM", "Product_Catalog!A4:N110 (Tubes 4..58, PET 60..89, Aerosol 91..110). BOM!A4:R" + str(sec_info['AEROSOL']['end']) + " (3 segregated sections with pre-wired buffer rows)."),
        ]),
        ("3. LOCKED ENGINEERING & PLANT RULES (ALL 3 DIVISIONS)", [
            ("Aluminum Tubes", "Parallel lines Pline-04 & Pline-05, default 22,000/line/day. Press mapping: 12.5->Press-01, 16->Press-02, 19->Press-03, 20.5->Press-04, 25->Press-05, 28->Press-06, 30->Press-07, 32/35->Press-08. Incomplete BOM SKUs: TUBE-6624, TUBE-9002, TUBE-9004. Additive BOM: Gross = Net * (1 + Scrap%)."),
            ("PET Bottles", "Single machine PF Machine, default 10,000/day (8k dark/tricky, 12–15k smooth clear). Run Light -> Dark (Clear -> White -> Yellow -> Black). Mould swap = 1 working day. Additive BOM: Gross = Net * (1 + Scrap%)."),
            ("Monobloc Aerosol Cans", "Container: 45x140mm trimmed / 130–131mm finished (0.40mm wall; alt 45x150mm 0.35mm). Coating areas at 140mm trimmed height: Outside = 0.019792 m², Inside = 0.020975 m². Yield-Inverse Physics: Gross = Net / (1 - Waste%). Locked wastes: Slugs 38 pcs/kg (26.316 kg/1k) + 15%; Washer 5.0 kg/1k + 15%; Lacquer 10%; Base Coat & OPV 15%; Ink 0.245 net -> 0.280 gross/station/1k (12.5%); Thinners 20% (lacquer 1.5%+purge; coating 3% of BC+OPV). Schekosol 6-month shelf life, 20–25°C AC storage. Single-stage finished-can tracking only."),
            ("Holidays & Overrides", "Sundays + Public Holidays auto-skip. Day Override = 0 or OFF skips that day; numeric Day Override sets custom output for that day and shifts remaining balance."),
        ]),
        ("4. STARTING A NEW MONTH & USING VOICE NOTES WITH AI", [
            ("Starting a Fresh Month (4 Steps)", "When entering next month's orders manually: 1) Change Plan Start Date (K3 on PET/Aerosol, M3 on Tubes) to the new start date. 2) Clear finished orders and type remaining or new Order Qtys. 3) Clear old Day Override cells (H3:H92, F3:F92, I3:I92). 4) Update Public Holidays if any."),
            ("Voice-Note Handling", "Boss speaks English, Urdu, or Roman Urdu. Map product nicknames to Product_Catalog!I4:I110, return exact Sheet->Cell->Value edits + material/BOM alerts + a 4-line WhatsApp summary for the Seth."),
        ]),
        ("5. HOW FUTURE AI ADDS A NEW PRODUCT + BOM (COMPLETE SELF-CONTAINED PLAYBOOK FOR CLAUDE / CHATGPT / GEMINI)", [
            ("Rule 0 — OpenPyXL Save Discipline", "CRITICAL: Open with `openpyxl.load_workbook(path)` (NEVER `data_only=True`, which destroys all formulas!). Preserve all existing sheet protections, DataValidations, classic non-CSE formulas (NO FILTER/XLOOKUP/UNIQUE/MINIFS/MAXIFS), and numeric 0 placeholders (never `\"\"` in cells compared with `>0`). Leave all formula columns untouched unless adding a new row formula explicitly specified below."),
            ("Step 1 — Add to Product_Catalog", "Pick the first blank buffer row in the matching section: Tubes `4..58` (Division=`TUBE`), PET `60..89` (`PET`), Aerosol `91..110` (`AEROSOL`). Note Col B (`Division`) is pre-filled. Write ONLY Col D (`PID`, integer), Col E (`BOM_ID`), Col F (`Customer`), Col G (`Display_Name` = Customer | Product | Size | PID), Col H (`Dia / ML / Size`, e.g. `25mm`, `150 ml`, `45x140mm`), Col I (`Product Name (Exact)`), Col J (`Specs`), Col K (`Pcs/Carton`), Col L (`Machine / Press`). NEVER overwrite formula columns A (`Lookup Key =F&\"|\"&H&\"|\"&I`), C (`SKU Key =B&\"-\"&D`), M (`BOM Lines =COUNTIF`), N (`BOM Status =IF(...)`)."),
            ("Step 2 — Add BOM Lines & _Calc_Engine Slot", "Pick consecutive blank buffer rows in the matching section of `BOM` (Tubes `4..310`, PET `312..408`, Aerosol `410..519`; if full, insert rows inside the section and extend `SUMIF`/`SUMIFS` ranges). Write ONLY: Col A (Division: `TUBE`/`PET`/`AEROSOL`), Col C (`PID`), Col D (`BOM_ID`), Col E (`Customer`), Col F (`Product_Name`), Col G (`Size`), Col H (`Category`), Col J (`Item_ID`), Col K (`Item_Name`), Col L (`UOM`), Col M (`Net per 1000`, numeric), Col N (`Waste %`, decimal e.g. `0.15`), and Col R (`Note`). DO NOT overwrite formula columns B (`SKU_Key =A&\"-\"&C`), I (`Mat_Key =A&\"-\"&J`), O (`Gross per 1000` — Tubes/PET `=M*(1+N)`, Aerosol `=M/(1-N)`), P (`Order Qty =SUMIF(Raw_Material_Calculator!$P$5:$P$29,...)`), Q (`Total Material Needed =IF(OR(O=0,NOT(ISNUMBER(P))),0,(P/1000)*O)`). If adding a NEW `(Division, Item_ID)` not yet in `_Calc_Engine!A3:A112`, write it to the first blank row `r` of `_Calc_Engine!A3:F112`: Col A=`DIV-ItemID`, Col B=`DIV`, Col C=`Category`, Col D=`Item_ID`, Col E=`Item_Name`, Col F=`UOM` — leave Col G..J formulas (`G`: `SUMIF`, `H`: `COUNTIFS`, `I`: `Rank_Needed`, `J`: `Used By`) untouched!"),
            ("Step 3 — Rebuild _Lists & Cascading Defined Names", "Because Excel DataValidation dropdowns point to `_Lists` via `DefinedName`, rebuild ALL `_Lists` columns + Defined Names whenever a Customer, Size, or Product is added: (a) Exact 6-char Python sanitizer: `san(s) = re.sub(r'[ \\-&.()]', '_', str(s).strip())` (must match the nested `SUBSTITUTE` in `DA_`/`DT_`/`DP_`/`DR_` formulas). (b) Update `_Lists` Col A=`LIST_CUST_ALL` (sorted unique Customers across all 3 divisions), Col B=`LIST_CUST_TUBE`, Col C=`LIST_CUST_PET`, Col D=`LIST_CUST_AERO` and register `DefinedName(name, attr_text=f'_Lists!$A$2:$A${n+1}')` in `wb.defined_names`. (c) Write Size lists `DA_{san(cust)}` (all-division sizes for Customer), `DT_{san(cust)}` (Tube sizes), `DP_{san(cust)}` (PET sizes), `DR_{san(cust)}` (Aerosol sizes) across consecutive columns of `_Lists` and register `DA_`/`DT_`/`DP_`/`DR_` DefinedNames. (d) Write Product lists `P_{san(cust)}_{san(size)}` (sorted unique `Product Name (Exact)` values for that `(Customer, Size)` pair) to `_Lists` columns and register each `P_` DefinedName. Note: DataValidations on `Raw_Material_Calculator` and `*_Daily_Plan` already use `=LIST_CUST_*` and `=INDIRECT(...)` so they auto-pick up new Defined Names without editing DV rules!"),
            ("Step 4 — Post-Edit Verification & Update Section 6", "Before saving: (1) Assert every `(Customer)` and `(Customer, Size)` in `Product_Catalog` has a matching `DA_`/`DT_`/`DP_`/`DR_` and `P_` entry in `wb.defined_names`; (2) Assert zero `#REF!`/`#NAME?`/`#VALUE!` formula strings and all `_Calc_Engine` slots `3..112` cover all unique `BOM` `Mat_Key`s; (3) Confirm Section 0 Health Checks remain `✅ OK` (including dynamic `COUNTA(_Lists!A2:A100)>=19`); (4) Increment Section 6 Live Counts and append one audit row to the Section 6 Change Log; (5) Remind the user to open the file in Excel and press `Ctrl+S` once so Excel recalculates cached values."),
        ]),
    ]

    for sec_title, rows in blocks:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        c = ws.cell(r, 1, sec_title)
        c.font = FONT_SEC
        c.fill = FILL_SEC_BANNER
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[r].height = 22
        r += 1
        for k, v in rows:
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
            style_auto(ws.cell(r, 1, k), fill=FILL_KPI_BG, font=FONT_DATA_BOLD, align=ALIGN_TOP_LEFT)
            style_auto(ws.cell(r, 2, v), fill=FILL_WHITE, font=FONT_DATA, align=ALIGN_TOP_LEFT)
            for col in range(3, 6):
                style_auto(ws.cell(r, col), fill=FILL_WHITE)
            lines = max(2, (len(v) // 105) + 1)
            ws.row_dimensions[r].height = max(26, lines * 15 + 6)
            r += 1
        ws.row_dimensions[r].height = 8
        r += 1

    # Section 6: Live Counts, Section Row Map & Change Log
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    c6 = ws.cell(r, 1, "6. LIVE COUNTS, SECTION ROW MAP & SELF-UPDATING AI CHANGE LOG")
    c6.font = FONT_SEC
    c6.fill = FILL_SEC_BANNER
    c6.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[r].height = 22
    r += 1

    live_rows = [
        ("Product_Catalog Map", f"TUBE: Rows 4..58 ({len(tubes)} active) | PET: Rows 60..89 ({len(pets)} active) | AEROSOL: Rows 91..110 ({len(aerosols)} active) | Total Active SKUs = {len(tubes)+len(pets)+len(aerosols)}"),
        ("BOM Section Map", f"TUBE: Rows {sec_info['TUBE']['start']}..{sec_info['TUBE']['end']} ({sec_info['TUBE']['active']} active + 30 buf) | PET: Rows {sec_info['PET']['start']}..{sec_info['PET']['end']} ({sec_info['PET']['active']} active + 20 buf) | AEROSOL: Rows {sec_info['AEROSOL']['start']}..{sec_info['AEROSOL']['end']} ({sec_info['AEROSOL']['active']} active + 30 buf)"),
        ("Unique Materials (_Calc_Engine)", f"{len(sorted_mats)} active unique (Division, Item ID) materials loaded in Rows 3..{2+len(sorted_mats)} (buffer up to Row 112)."),
    ]
    for k, v in live_rows:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        style_auto(ws.cell(r, 1, k), fill=FILL_KPI_BG, font=FONT_DATA_BOLD, align=ALIGN_LEFT)
        style_auto(ws.cell(r, 2, v), fill=FILL_WHITE, font=FONT_DATA, align=ALIGN_LEFT)
        for col in range(3, 6):
            style_auto(ws.cell(r, col), fill=FILL_WHITE)
        ws.row_dimensions[r].height = 24
        r += 1

    log_hdrs = ["Date", "Version / Actor", "Action Taken", "Updated Counts / Rows", "Notes for Next AI"]
    ws.row_dimensions[r].height = 22
    for col, h in enumerate(log_hdrs, 1):
        c = ws.cell(r, col, h)
        c.font = FONT_HDR
        c.fill = FILL_SUBHEADER
        c.alignment = ALIGN_CENTER
        c.border = BORDER_DATA
    r += 1

    init_log = ("2026-12-07", "v4.2 (Handover Final)", "Renamed Raw_Material_Calculator, reordered/color-coded tabs, dynamic _Lists check, full Section 5 AI playbook", "62 SKUs | 434 BOM lines | 12 live Dec orders", "Use buffer rows when adding SKUs; update Section 6 after any structural edit.")
    ws.row_dimensions[r].height = 24
    for col, v in enumerate(init_log, 1):
        style_auto(ws.cell(r, col, v), fill=FILL_ZEBRA, align=ALIGN_LEFT if col > 2 else ALIGN_CENTER)
    r += 1

    for _ in range(10):
        ws.row_dimensions[r].height = 20
        for col in range(1, 6):
            style_auto(ws.cell(r, col, None), fill=FILL_WHITE)
        r += 1

    for i, w in enumerate([26, 26, 36, 36, 38], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    protect_sheet(ws)
    return ws


def main():
    tubes, pets, aerosols, tube_boms, pet_boms, aero_boms, sorted_mats = load_all_sources()
    all_prods = tubes + pets + aerosols
    print(f"Loaded {len(all_prods)} SKUs (TUBE={len(tubes)}, PET={len(pets)}, AEROSOL={len(aerosols)}), BOMs=(T:{len(tube_boms)}, P:{len(pet_boms)}, A:{len(aero_boms)}), Unique Mats={len(sorted_mats)}.")

    wb = openpyxl.Workbook()
    default_ws = wb.active

    cust_all_count = build_lists_and_names(wb, all_prods)

    pet_samples = {
        8: (1, *find_prod(all_prods, "PET", 8006), 36520, None, 0),
        9: (2, *find_prod(all_prods, "PET", 8007), 20000, None, 1),
        10: (3, *find_prod(all_prods, "PET", 8011), 8120, None, 1),
        11: (4, *find_prod(all_prods, "PET", 8015), 9480, None, 1),
        12: (5, *find_prod(all_prods, "PET", 8020), 25000, None, 1),
        13: (6, *find_prod(all_prods, "PET", 8001), 349727, None, 1),
    }
    build_single_line_daily_plan(
        wb, "PET_Daily_Plan",
        "PET DAILY PRODUCTION PLAN (PF MACHINE) — 1. CUSTOMER -> 2. ML -> 3. PRODUCT ON THE RIGHT",
        "ORDERS TO RUN (Priority # 1,2,3... or HOLD | Pick Customer -> ML -> Product)",
        "LIST_CUST_PET", "DP", "$A$60:$A$89", 118, 129, 10000, "ML", "Mould Swap", pet_samples, all_prods
    )

    build_tubes_daily_plan(wb, all_prods)

    aero_samples = {
        8: (1, *find_prod(all_prods, "AEROSOL", 9001), 100000, None, 0),
    }
    build_single_line_daily_plan(
        wb, "Aerosol_Daily_Plan",
        "AEROSOL DAILY PRODUCTION PLAN (MONOBLOC LINE) — 1. CUSTOMER -> 2. SIZE -> 3. PRODUCT ON THE RIGHT",
        "ORDERS TO RUN (Priority # 1,2,3... or HOLD | Pick Customer -> Size -> Product)",
        "LIST_CUST_AERO", "DR", "$A$91:$A$110", 175, 186, 15000, "Size", "Line Swap", aero_samples, all_prods
    )

    build_order_calculator(wb, all_prods)
    # Build BOM first to know final row, then Product_Catalog, then _Calc_Engine, then AI_Context
    sec_info, bom_end_row = build_bom_sheet(wb, tube_boms, pet_boms, aero_boms)
    build_product_catalog(wb, tubes, pets, aerosols, bom_end_row)
    build_calc_engine(wb, sorted_mats, bom_end_row)
    build_ai_context(wb, cust_all_count, tubes, pets, aerosols, sec_info, sorted_mats)

    # Reorder sheets cleanly: user sheets first (Raw_Material_Calculator front & center), reference/engine sheets after
    desired = ["Raw_Material_Calculator", "PET_Daily_Plan", "Tubes_Daily_Plan", "Aerosol_Daily_Plan", "Product_Catalog", "BOM", "AI_Context", "_Lists", "_Calc_Engine"]
    wb._sheets = [wb[s] for s in desired]
    tab_colors = {
        "Raw_Material_Calculator": "10B981",
        "PET_Daily_Plan": "0F766E",
        "Tubes_Daily_Plan": "1D4ED8",
        "Aerosol_Daily_Plan": "D97706",
        "Product_Catalog": "64748B",
        "BOM": "64748B",
        "AI_Context": "64748B",
    }
    for sname, hex_rgb in tab_colors.items():
        wb[sname].sheet_properties.tabColor = hex_rgb

    try:
        wb.save(OUT_FILE)
        print(f"Successfully built unified workbook: {OUT_FILE}")
    except PermissionError:
        alt_out = OUT_FILE.replace(".xlsx", "_unified.xlsx")
        wb.save(alt_out)
        print(f"Primary file locked in Excel; saved to: {alt_out}")
    print("Sheets:", wb.sheetnames)


if __name__ == "__main__":
    main()
