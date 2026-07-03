#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
select_ac.py  —  AC selection engine for the Daikin "AC Table" selection workbook.

Implements the engineer's selection workflow (work_flow_18_11_2025):
  detect system -> detect FCU form factor (from the customer's abbreviation)
  -> pick the DEFAULT model series that has a unit meeting the capacity/ESP/airflow/phase
     rule, falling to the next series only if the default has no fitting size.

Modes:
  fill-design : write a designer Load Schedule (JSON) into the Design-Spec pane (cols B-R)
  select      : read the Design-Spec pane, choose a model from "Data Spec AC", write Selection pane

See SKILL.md and references/ for the full rule set. Operate on a COPY of the user's workbook.
"""
import argparse, json, re, sys
from copy import copy
import openpyxl
from openpyxl.utils import get_column_letter

CATALOG_SHEET = "Data Spec AC"
SHEET_BY_SYSTEM = {
    "split": " AC Table ( Split )",
    "vrv":   "AC Table ( VRV )",
    "all":   " AC Table ( All )",
}
FIRST_DATA_ROW, LAST_DATA_ROW = 18, 70

DESIGN_COLS = {
    "floor": "B", "room_type": "C", "unit_no": "D", "cdu_no": "E", "area_served": "F",
    "area_m2": "G", "unit_type": "H", "qty": "I", "ent_cdb": "J", "ent_cwb": "K",
    "total_btu": "L", "sensible_btu": "M", "cfm": "N", "esp": "O",
    "power_kw": "P", "power_supply": "Q", "btu_per_m2": "R",
}
SEL_COLS_SPLIT = {
    "model": "U", "qty": "V", "ent_cdb": "W", "ent_cwb": "X",
    "total_btu": "Y", "sensible_btu": "Z", "total_diff": "AA", "sensible_diff": "AB",
    "idu_type": "AC", "cfm": "AD", "cfm_diff": "AE", "esp": "AF", "esp_diff": "AG",
    "idu_mca": "AH", "idu_mfa": "AI", "idu_kw": "AJ", "idu_supply": "AK", "idu_wire": "AL",
    "idu_cb": "AM", "air_filter": "AN", "drain_pump": "AO", "idu_dim": "AP",
    "odu_type": "AQ", "odu_mca": "AR", "odu_mfa": "AS", "odu_kw": "AT", "odu_supply": "AU",
    "odu_wire": "AV", "odu_cb": "AW", "safety_switch": "AX", "odu_dim": "AY",
    "oi_wire": "AZ", "liquid": "BA", "gas": "BB", "max_length": "BC",
    "btu_per_m2": "BD", "remark": "BE",
}
SEL_COLS_VRV = {
    "model": "U", "qty": "W",
    "total_btu": "Z", "sensible_btu": "AA", "total_diff": "AB", "sensible_diff": "AC",
    "cfm": "AD", "cfm_diff": "AE", "esp": "AF", "esp_diff": "AG",
    "liquid": "AO", "gas": "AP", "btu_per_m2": "AT", "remark": "AU",
}
CAT = dict(
    status=2,
    model=7, desc=8, type_boq=9, type_of_ac=10, hp=11, cap_index=12,
    total_btu=16, sensible_btu=18, fcu_type=31, cfm=32, esp=35,
    idu_kw=37, idu_phase=39, idu_mca=40, idu_mfa=41, idu_wire=42, idu_cb=43,
    idu_dim=46, air_filter=47, drain_pump=48,
    cdu_type=50, odu_kw=54, odu_phase=58, odu_mca=59, odu_mfa=61,
    odu_wire=67, odu_cb=68, safety_switch=69, odu_dim=72,
    control_cable=74, liquid=76, gas=77, max_length=80,
)

SPLIT_TYPES = {"SA-R32", "SA-R410A", "SA-R22", "RA-R32", "PA-R410A", "PA-R22", "PA WC"}
VRV_IDU_TYPES = {"VRV-IDU", "VRV-AHU"}

# ---- form-factor detection (abbreviations vary per customer) ----
def detect_formfactor(text):
    t = (text or "").lower()
    # Fresh-air / Outdoor-Air-Processing / Pre-cool units (OAPU) — check first
    if re.search(r"\b(oau|oapu|pfcu|pfc)\b|fresh\s*air|pre.?fresh|pre.?cool|precool"
                 r"|outdoor air|เติมอากาศ|อากาศภายนอก|อากาศบริสุทธิ", t):
        return "oau"
    # ventilators (heat recovery) next
    if re.search(r"\b(vam|vkm|hrv|erv|ventilat)", t):
        return "ventilator"
    if "air handling" in t or re.search(r"\bahu\b", t):
        return "ahu"
    if "wall" in t or re.search(r"\bwm\b", t):
        return "wall"
    # cassette + way
    way = None
    m = re.search(r"(\d)\s*-?\s*way", t)
    if m: way = m.group(1)
    if not way:
        m = re.search(r"c[c]?(\d)w", t)   # CC4 / C4W / C2W
        if m: way = m.group(1)
    if "cassette" in t or re.search(r"\bc[c]?\dw?\b", t):
        return {"4": "cassette4", "2": "cassette2", "1": "cassette1"}.get(way, "cassette4")
    if "duct" in t or "concealed" in t or re.search(r"\bcod[p]?\b", t):
        return "floor_duct" if "floor" in t else "duct"
    if "floor" in t or re.search(r"\bfsd\b", t):
        return "floor"
    if "suspend" in t or "ceiling mounted" in t or "ceiling type" in t \
       or re.search(r"\b(cs|hed)\b", t):
        return "suspend"
    if "ceiling" in t:
        return "cassette4"   # bare "ceiling cassette" already caught; bare "ceiling" -> 4way
    return None

# ---- model-series priority (default first) ----
# Entries may be "PREFIX" or "PREFIX|SUFFIX" (IDU token must start with PREFIX and end with SUFFIX).
PREF_VRV = {
    "wall": ["FXAQ"],
    "cassette4": ["FXFQ", "FXFSQ", "FXZQ", "FXFTQ", "FXFRQ", "FXUQ"],
    "cassette2": ["FXCQ"],          # Double flow
    "cassette1": ["FXEQ"],          # Single flow
    # Duct: FXSQ → FXMQ (high-Btu PVM before MVES) → FXDQ(SPV1→DV2S→PDVTS/NDVTS) → FXDSQ → FXDBQ
    "duct": ["FXSQ", "FXMQ|PAVS", "FXMQ|PVM", "FXMQ|MVES",
             "FXDQ|SPV1", "FXDQ|PDV2S", "FXDQ|NDV2S", "FXDQ|PDVTS", "FXDQ|NDVTS",
             "FXDSQ", "FXDBQ"],
    "suspend": ["FXHQ"],
    "floor": ["FXVQ"],
    "floor_duct": ["FXVQ"],
    "ahu": ["AHUR"],
}
PREF_SPLIT_INV = {
    "wall": ["FTKB", "FTKQ", "FTKF", "FTKC", "FTKM", "FTKZ", "FAVF"],  # FAVF = large wall (30k/36k)
    "cassette4": ["FCFC", "FCF", "FCNQ", "FCFV", "FCRN"],
    "cassette2": ["FCFC", "FCF", "FCNQ", "FCFV", "FCRN"],   # split: no 2/1-way -> 4-way (+remark)
    "cassette1": ["FCFC", "FCF", "FCNQ", "FCFV", "FCRN"],
    "suspend": ["FHFC", "FHA", "FHFQ", "FHNQ"],
    # Floor standing (also gates External static): FVGR(QV→RNY) then FVPR(QY→RNY)
    "floor": ["FVGR|QV2S", "FVGR|RNY2S", "FVPR|QY2S", "FVPR|RNY2S"],
    "duct": ["FBA", "FBFC", "FDBF", "FDLF", "FDR|QY2S", "FDR|RNY2S"],
    "floor_duct": ["FVPR|QY2S", "FVPR|RNY2S", "FVGR|QV2S", "FVGR|RNY2S"],
}
PREF_SPLIT_NONINV = {
    "wall": ["FTM"],
    "cassette4": ["FCC"],
    "cassette2": ["FCC"],
    "cassette1": ["FCC"],
    "suspend": ["FHNQ"],
    "floor": ["FVRN", "FVGR"],
    "duct": ["FDR", "FDN", "2FGN", "3FGN", "4FGN"],
    "floor_duct": ["FVPR"],
}
# ventilator sub-routing by keyword -> series prefix
VENT_SERIES = [("vkm", ["VKM"]), ("hrv", ["VAM"]), ("vam", ["VAM"]),
               ("erv", ["VAM"]), ("oau", ["FXMQ"]), ("ventilat", ["VAM"])]


def num(v):
    if v is None: return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip().replace(",", "")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None

def phase_kind(supply):
    if supply is None: return None
    s = str(supply)
    m = re.search(r"/\s*(\d)\s*/", s)
    if m: return m.group(1)
    if "/1/" in s or s.strip().startswith("220") or s.strip().startswith("230"): return "1"
    if "/3/" in s or s.strip().startswith("380") or s.strip().startswith("400"): return "3"
    return None


# --- live VLOOKUP formulas: spec cells follow the MODEL in col U ---
# Lookup table is 'Data Spec AC' starting at the MODEL column (G). VLOOKUP col index = catalog_idx - 6.
CATALOG_RANGE = "'Data Spec AC'!$G:$CB"
LOOKUP_OFFSET = {
    "total_btu": 10, "sensible_btu": 12, "idu_type": 25, "cfm": 26, "esp": 29,
    "idu_mca": 34, "idu_mfa": 35, "idu_kw": 31, "idu_wire": 36, "idu_cb": 37,
    "air_filter": 41, "drain_pump": 42, "idu_dim": 40,
    "odu_type": 44, "odu_mca": 53, "odu_mfa": 55, "odu_kw": 48,
    "odu_supply": 52, "odu_wire": 61, "odu_cb": 62, "safety_switch": 63, "odu_dim": 66,
    "liquid": 70, "gas": 71, "max_length": 74,
}
IDU_PHASE_OFF, ODU_PHASE_OFF = 33, 52  # catalog AM(39)-6, BF(58)-6


def write_formulas(ws, selcols, r):
    """Write VLOOKUP-on-MODEL formulas into spec cells + computed diff/Btu-per-m2 formulas.
    Editing the MODEL in col U then auto-refreshes every spec value."""
    mr = f"$U{r}"
    for field, off in LOOKUP_OFFSET.items():
        if field in selcols:
            ws[f"{selcols[field]}{r}"] = f'=IFERROR(VLOOKUP({mr},{CATALOG_RANGE},{off},0),"-")'
    if "idu_supply" in selcols:  # prefer IDU phase, fall back to ODU phase when blank/0
        idu = f'VLOOKUP({mr},{CATALOG_RANGE},{IDU_PHASE_OFF},0)'
        odu = f'VLOOKUP({mr},{CATALOG_RANGE},{ODU_PHASE_OFF},0)'
        ws[f"{selcols['idu_supply']}{r}"] = f'=IFERROR(IF(OR({idu}="-",{idu}=0,{idu}=""),{odu},{idu}),"-")'
    D = DESIGN_COLS
    def diff(diff_field, value_field, design_field):
        dc, vc = selcols.get(diff_field), selcols.get(value_field)
        if dc and vc:
            dd = D[design_field]
            # cells are %-formatted, so write the RATIO (not ×100)
            ws[f"{dc}{r}"] = f'=IFERROR(({vc}{r}-{dd}{r})/{dd}{r},0)'
    diff("total_diff", "total_btu", "total_btu")
    diff("sensible_diff", "sensible_btu", "sensible_btu")
    diff("cfm_diff", "cfm", "cfm")
    diff("esp_diff", "esp", "esp")
    if "btu_per_m2" in selcols:
        ws[f"{selcols['btu_per_m2']}{r}"] = f'=IFERROR({selcols["total_btu"]}{r}/{D["area_m2"]}{r},0)'


class Catalog:
    def __init__(self, path):
        # read_only: the catalog is scanned once, sequentially — no need for the full
        # (slow, style-carrying) load; random ws.cell() access is O(n) in this mode,
        # so read each row as a tuple instead.
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        maxc = max(CAT.values())
        self.rows = []
        for row in wb[CATALOG_SHEET].iter_rows(min_row=9, max_col=maxc, values_only=True):
            model = row[CAT["model"] - 1]
            if model in (None, "", "-", "MODEL"): continue
            self.rows.append({k: row[c - 1] for k, c in CAT.items()})
        wb.close()

    def by_prefix(self, prefix, sysset, current_only=True, svm_only=False, suffix=None):
        out = []
        for rec in self.rows:
            if rec["type_of_ac"] not in sysset: continue
            idu = str(rec["model"]).split("/")[0].strip().upper()   # IDU token (before "/ODU")
            if not idu.startswith(prefix.upper()): continue
            if suffix and not idu.endswith(suffix.upper()): continue
            if svm_only:
                if not idu.endswith("SVM"): continue
                # SVM is Discon. — intentionally bypass current_only
            elif current_only and str(rec.get("status") or "").strip().lower() != "current": continue
            out.append(rec)
        return out

    def get_desc(self, model):
        for rec in self.rows:
            if str(rec["model"]) == str(model): return rec.get("desc", "")
        return ""

    def by_model(self, model):
        """Find a catalog row by a model string from a drawing. Drawings usually give the
        IDU token only (e.g. 'FBA48CV2S'); the catalog stores the full set 'IDU / ODU'.
        Match on the full string or the IDU token (before '/'), case-insensitive."""
        if not model: return None
        m = str(model).strip().upper()
        for rec in self.rows:
            full = str(rec["model"]).strip().upper()
            idu = full.split("/")[0].strip()
            if m == full or m == idu:
                return rec
        return None

    def vrv_odus_by_series(self, prefix, current_only=True):
        """Current VRV-ODU of one model-series prefix, sorted by total Btu ascending."""
        out = []
        for rec in self.rows:
            if rec["type_of_ac"] != "VRV-ODU": continue
            if current_only and str(rec.get("status") or "").strip().lower() != "current": continue
            if num(rec["total_btu"]) is None: continue
            if not str(rec["model"]).upper().startswith(prefix.upper()): continue
            out.append(rec)
        return sorted(out, key=lambda x: num(x["total_btu"]))


def best_in_pool(pool, required, total_margin, req_esp, sens_required, sens_margin,
                 req_phase, prefer_phase):
    """Capacity-driven pick within a candidate pool. Returns (rec, diff%, phase_ok) or None."""
    floor = required * (1.0 + total_margin)
    qualers = []
    for rec in pool:
        cap = num(rec["total_btu"])
        if cap is None or cap < floor - 1e-6: continue
        if req_esp not in (None, 0):
            cesp = num(rec["esp"])
            if cesp is None or cesp + 1e-9 < req_esp: continue
        if sens_margin is not None and sens_required:
            scap = num(rec["sensible_btu"])
            if scap is None or scap < sens_required * (1.0 + sens_margin) - 1e-6: continue
        qualers.append(rec)
    if not qualers: return None
    def pm(rec):
        cp = phase_kind(rec["odu_phase"]) or phase_kind(rec["idu_phase"])
        return (req_phase is None) or (cp == req_phase)
    def key(rec):
        cap = num(rec["total_btu"]); diff = abs(cap - required) / required
        return ((0 if pm(rec) else 1) if prefer_phase else 0, diff, cap)
    best = sorted(qualers, key=key)[0]
    cap = num(best["total_btu"])
    return best, (cap - required) / required * 100.0, pm(best)


def best_ventilator(pool, req_cfm, cfm_margin, req_esp, esp_margin, req_phase, prefer_phase):
    floor = (req_cfm or 0) * (1.0 + cfm_margin)
    qualers = []
    for rec in pool:
        cfm = num(rec["cfm"])
        if req_cfm and (cfm is None or cfm < floor - 1e-6): continue
        if req_esp not in (None, 0):
            cesp = num(rec["esp"])
            if cesp is None or cesp + 1e-9 < req_esp * (1.0 + (esp_margin or 0)): continue
        qualers.append(rec)
    if not qualers: return None
    def pm(rec):
        cp = phase_kind(rec["odu_phase"]) or phase_kind(rec["idu_phase"])
        return (req_phase is None) or (cp == req_phase)
    def key(rec):
        cfm = num(rec["cfm"]) or 0
        return ((0 if pm(rec) else 1) if prefer_phase else 0,
                abs(cfm - (req_cfm or 0)), cfm)
    best = sorted(qualers, key=key)[0]
    cfm = num(best["cfm"]) or 0
    diff = ((cfm - req_cfm) / req_cfm * 100.0) if req_cfm else 0.0
    return best, diff, pm(best)


# --split-standard now follows the same definitive ordering (FTKB-first wall, etc.)
PREF_SPLIT_STD = PREF_SPLIT_INV


def choose(catalog, line_system, ff, opts, req):
    """Series-priority selection. Returns (rec, diff%, phase_ok, series_note) or (None,...)."""
    sysset = VRV_IDU_TYPES if line_system == "vrv" else SPLIT_TYPES
    note = None
    if ff == "oau":
        # Fresh-air / Outdoor-Air-Processing Unit (OAPU): FXMQ-BFV2S (default) then FXMQ-MFV1.
        # Cover the fresh-air cooling load (Total) and the airflow (CFM); high static is inherent.
        for suf in ("BFV2S", "MFV1"):
            pool = catalog.by_prefix("FXMQ", VRV_IDU_TYPES, opts["current_only"], suffix=suf)
            if req["cfm"]:
                floor = req["cfm"] * (1.0 + opts["cfm_margin"])
                pool = [r for r in pool if (num(r["cfm"]) or 0) >= floor - 1e-6]
            r = best_in_pool(pool, req["total"], opts["total_margin"], None,  # ESP inherent (~0.8)
                             req["sensible"], None, req["phase"], opts["prefer_phase"])
            if r:
                sn = "Fresh Air / OAU — Outdoor Air Processing Unit (FXMQ-%s)" % suf
                return r[0], r[1], r[2], sn
        return None, None, None, "OAU: no FXMQ OAPU covers required capacity/airflow"
    if ff == "ventilator":
        sysset = VRV_IDU_TYPES
        series = next((s for kw, s in VENT_SERIES if kw in (req["unit_type"] or "").lower()), ["VAM"])
        for pfx in series:
            pool = catalog.by_prefix(pfx, sysset, opts["current_only"])
            r = best_ventilator(pool, req["cfm"], opts["cfm_margin"], req["esp"],
                                opts["esp_margin"], req["phase"], opts["prefer_phase"])
            if r: return r[0], r[1], r[2], "ventilator (airflow/ESP based)"
        return None, None, None, None

    if line_system == "vrv":
        pref = PREF_VRV
        # S Hi SEER: for cassette4, try FXFQ××SVM first (even if Discon.)
        if opts.get("vrv_hi_seer") and ff == "cassette4":
            svm_pool = catalog.by_prefix("FXFQ", VRV_IDU_TYPES, current_only=False, svm_only=True)
            r_svm = best_in_pool(svm_pool, req["total"], opts["total_margin"], req["esp"],
                                 req["sensible"], opts["sens_margin"], req["phase"], opts["prefer_phase"])
            if r_svm:
                sn = (note + "; " if note else "") + "S Hi SEER (FXFQ-SVM)"
                return r_svm[0], r_svm[1], r_svm[2], sn
            note = (note + "; " if note else "") + "S Hi SEER SVM: no size covers; used current"
    else:
        if opts.get("split_standard"):
            pref = PREF_SPLIT_STD
        elif opts["inverter"]:
            pref = PREF_SPLIT_INV
        else:
            pref = PREF_SPLIT_NONINV
    series = pref.get(ff)
    if not series:
        series = pref.get("cassette4")  # last-ditch
    # split has no 2/1-way cassette
    if line_system == "split" and ff in ("cassette2", "cassette1"):
        note = f"Split has no {ff[-1]}-way cassette; used 4-way series"

    for entry in series:
        pfx, _, suf = entry.partition("|")
        pool = catalog.by_prefix(pfx, sysset, opts["current_only"], suffix=(suf or None))
        r = best_in_pool(pool, req["total"], opts["total_margin"], req["esp"],
                         req["sensible"], opts["sens_margin"], req["phase"], opts["prefer_phase"])
        if r:
            sn = note
            if entry != series[0]:
                sn = (note + "; " if note else "") + f"default series empty at this size; used {pfx}{('-'+suf) if suf else ''}"
            return r[0], r[1], r[2], sn
    # fallback: any same-system unit of the right boq form factor
    return None, None, None, note


# --------------------------------------------------------------------------- #
# CDU combination area (input cells): write CDU No. + selected ODU MODEL; the sheet's own
# array-formulas then compute the FCU/CDU index, %COMBI, etc. Outdoor section starts at row 74.
CDU_AREA = {  # system -> (cdu_no_col, odu_model_col, cap_req_col)
    "vrv": ("BC", "BD", "BI"),
    "all": ("BM", "BN", "BS"),
}
OUTDOOR_FIRST_ROW = 74

COSTING_SHEET = {
    "vrv":   "Costing ( VRV )",
    "split": "Costing (Split )",
    "all":   "Costing ( All ) ",  # trailing space is part of the name
}


def write_costing(catalog, wb, system, ac_ws, selcols):
    """Compile every selected model (indoor + outdoor) into the Costing sheet's MODEL rows.
    Aggregates by model, writes MODEL (C), DESCRIPTION (K), Q'TY (Q). Returns count written."""
    name = COSTING_SHEET.get(system)
    if not name or name not in wb.sheetnames:
        return 0
    cs = wb[name]
    # catalog description lookup
    desc = {str(rec["model"]): rec["desc"] for rec in catalog.rows}

    # aggregate indoor/split models (col U + qty V/W) then CDU models (BD/BN, 1 set each)
    fcu, cdu = {}, {}
    qty_col = selcols["qty"]
    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        m = ac_ws[f"{selcols['model']}{r}"].value
        if m in (None, "", "-"):
            continue
        q = num(ac_ws[f"{qty_col}{r}"].value) or 1
        fcu[m] = fcu.get(m, 0) + int(q)
    model_col = CDU_AREA.get(system, (None, None, None))[1]
    if model_col:
        for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
            m = ac_ws[f"{model_col}{r}"].value
            if m in (None, "", "-", "NO ODU"):
                continue
            cdu[m] = cdu.get(m, 0) + 1

    # collect writable MODEL item rows (rows numbered under any 'MODEL' header)
    item_rows = []
    in_section = False
    for r in range(1, cs.max_row + 1):
        cval = cs[f"C{r}"].value
        bval = cs[f"B{r}"].value
        if str(cval).strip() == "MODEL":
            in_section = True; continue
        if in_section:
            if isinstance(bval, (int, float)) or (isinstance(bval, str) and bval.strip().isdigit()):
                item_rows.append(r)
            elif bval not in (None, "") and str(bval).strip() != "":
                in_section = False  # hit TOTAL or next block label

    rows_iter = iter(item_rows)
    written = 0
    for group in (fcu, cdu):
        for m in sorted(group, key=lambda x: (str(x))):
            try:
                rr = next(rows_iter)
            except StopIteration:
                break
            cs[f"C{rr}"] = m
            d = desc.get(str(m))
            if d not in (None, "", "-"):
                cs[f"K{rr}"] = d
            cs[f"Q{rr}"] = group[m]
            written += 1
    return written



def select_cdus(catalog, ws, system, sys_by_row, current_only, odu_series, targets=None):
    """Size a VRV outdoor unit (CDU) for each CDU group so it covers the group's total Btu.
    odu_series = ordered ODU model-series prefixes; pick the first series with a covering unit.
    targets = optional {CDU No.: drawing Btu/h}. For a CDU in targets the ODU is the model whose
    rating is CLOSEST to the drawing Btu (designer-sized), regardless of the summed indoor load.
    Writes CDU No. + ODU MODEL into the combination area and the OUTDOOR UNIT section."""
    targets = targets or {}
    if system not in CDU_AREA:
        return []
    cdu_col, model_col, req_col = CDU_AREA[system]
    # accumulate required Btu per CDU over VRV indoor lines
    groups, order = {}, []
    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        tot = num(ws[f"{DESIGN_COLS['total_btu']}{r}"].value)
        if not tot:
            continue
        line_system = sys_by_row.get(r, "split") if system == "all" else system
        if line_system != "vrv":
            continue
        cdu = str(ws[f"{DESIGN_COLS['cdu_no']}{r}"].value or "").strip()
        if not cdu or cdu == "-":
            continue
        q = num(ws[f"{DESIGN_COLS['qty']}{r}"].value) or 1
        if cdu not in groups:
            groups[cdu] = 0.0; order.append(cdu)
        groups[cdu] += tot * q

    series_pools = [(s, catalog.vrv_odus_by_series(s, current_only)) for s in odu_series]
    report = []
    for i, cdu in enumerate(order):
        req = groups[cdu]
        pick, note = None, ""
        tgt = targets.get(cdu)
        if tgt:
            # drawing-sized: pick the ODU whose rating is CLOSEST to the drawing target Btu
            allpool = [o for _, p in series_pools for o in p]
            if allpool:
                pick = min(allpool, key=lambda o: abs(num(o["total_btu"]) - tgt))
                note = f"sized to drawing {tgt:,.0f} Btu/h"
            req = tgt
        else:
            for s, pool in series_pools:                  # series priority order (e.g. RSUQ -> RXQ)
                cand = next((o for o in pool if num(o["total_btu"]) >= req - 1e-6), None)
                if cand is not None:
                    pick = cand
                    if s != odu_series[0]:
                        note = f"{odu_series[0]} doesn't cover; used {s}"
                    break
            if pick is None:                               # nothing covers -> largest available
                allpool = [o for _, p in series_pools for o in p]
                if allpool:
                    pick = max(allpool, key=lambda o: num(o["total_btu"]))
                    note = "exceeds largest ODU — combine modules"
        model = pick["model"] if pick else "NO ODU"
        odu_btu = num(pick["total_btu"]) if pick else 0
        row = FIRST_DATA_ROW + i
        ws[f"{cdu_col}{row}"] = cdu                      # CDU No.  -> sheet sums FCU index
        ws[f"{model_col}{row}"] = model                  # ODU MODEL -> sheet derives index + %COMBI
        ws[f"{req_col}{row}"] = round(req)               # CAP.REQ (Btu)
        orow = OUTDOOR_FIRST_ROW + i                     # OUTDOOR UNIT section shows the model
        if orow <= ws.max_row:
            ws[f"D{orow}"] = cdu                          # col D = CDU No. (sheet INDEX/MATCH -> model)
        report.append((cdu, round(req), model, odu_btu,
                       (odu_btu / req if req else 0), note))
    return report


def resolve_systems_all(ws, vrv_cdus, split_cdus):
    counts, rows = {}, []
    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        if not num(ws[f"{DESIGN_COLS['total_btu']}{r}"].value): continue
        cdu = str(ws[f"{DESIGN_COLS['cdu_no']}{r}"].value or "").strip()
        q = num(ws[f"{DESIGN_COLS['qty']}{r}"].value) or 1
        rows.append((r, cdu))
        if cdu and cdu != "-": counts[cdu] = counts.get(cdu, 0) + q
    vrv_set = {c.strip() for c in (vrv_cdus or "").split(",") if c.strip()}
    split_set = {c.strip() for c in (split_cdus or "").split(",") if c.strip()}
    out = {}
    for r, cdu in rows:
        if cdu in vrv_set: out[r] = "vrv"
        elif cdu in split_set: out[r] = "split"
        elif cdu and counts.get(cdu, 0) >= 2: out[r] = "vrv"
        else: out[r] = "split"
    return out


BAND_LABEL_COL = "D"            # the floor label sits in col D, like the template's row-17 band
BAND_TEMPLATE_ROW = FIRST_DATA_ROW - 1   # row 17 — the pre-styled "1st.FLOOR" band the template ships with
BAND_STYLE_COLS = range(2, 48)  # B..AU — the band fill spans the whole machine table


def _style_floor_band(ws, row, label, template_row=BAND_TEMPLATE_ROW):
    """Paint `row` as a floor-separator band (light-blue fill, red Arial label in col D),
    cloning the look of the template's row-17 band so every floor reads the same."""
    for col in BAND_STYLE_COLS:
        src, dst = ws.cell(row=template_row, column=col), ws.cell(row=row, column=col)
        dst.value = None
        dst.fill = copy(src.fill); dst.font = copy(src.font)
        dst.alignment = copy(src.alignment); dst.border = copy(src.border)
    ws[f"{BAND_LABEL_COL}{row}"] = label
    ws[f"{BAND_LABEL_COL}{row}"].font = copy(ws.cell(row=template_row, column=4).font)
    ws.row_dimensions[row].height = ws.row_dimensions[template_row].height or 24.95


def fill_design(args):
    wb = openpyxl.load_workbook(args.workbook)
    ws = wb[SHEET_BY_SYSTEM[args.system]]
    lines = json.load(open(args.design, encoding="utf-8"))
    if isinstance(lines, dict) and "lines" in lines: lines = lines["lines"]
    bands = getattr(args, "floor_bands", True)

    # When floor-bands are on, each change of `floor` opens a separator band row instead of
    # repeating the floor on every data line — the layout the engineer asks for ("แยกชั้น").
    # The first floor reuses the template's row-17 band (above the data block); later floors
    # get a band row inside the 18-70 block. select()/select_cdus()/export-bim all skip band
    # rows naturally (no total_btu / no model), so the combination block and BIM export are
    # unaffected. With --no-floor-bands the floor is written per row, contiguously, as before.
    r = FIRST_DATA_ROW
    prev_floor = None
    n = 0
    for ln in lines:
        floor = ln.get("floor")
        if bands and floor and floor != prev_floor:
            if prev_floor is None:
                _style_floor_band(ws, BAND_TEMPLATE_ROW, floor)        # floor-1 band = row 17
            else:
                if r > LAST_DATA_ROW: break
                _style_floor_band(ws, r, floor); r += 1                # later floors: band inside block
            prev_floor = floor
        if r > LAST_DATA_ROW: break

        def setc(field, value):
            if value is not None: ws[f"{DESIGN_COLS[field]}{r}"] = value
        data_fields = ("room_type", "unit_no", "cdu_no", "area_served", "area_m2",
                       "unit_type", "cfm", "esp", "power_kw", "power_supply", "sensible_btu", "total_btu")
        for f in data_fields:
            setc(f, ln.get(f))
        if bands:
            ws[f"{DESIGN_COLS['floor']}{r}"] = None   # band carries the floor; clear the per-row label
        else:
            setc("floor", ln.get("floor"))
        setc("qty", ln.get("qty", 1)); setc("ent_cdb", ln.get("ent_cdb", 27)); setc("ent_cwb", ln.get("ent_cwb", 19))
        area, tot = num(ln.get("area_m2")), num(ln.get("total_btu"))
        if area and tot: ws[f"{DESIGN_COLS['btu_per_m2']}{r}"] = round(tot / area, 1)
        r += 1; n += 1
    if n < len(lines):
        # Refuse to deliver a truncated schedule: the template data block (rows
        # 18-70, minus any floor-band rows) is full. Extending the block needs the
        # formula-cloning procedure in references/extend-rows.md — do that first.
        print(f"ERROR: only {n} of {len(lines)} design lines fit the template block "
              f"(rows {FIRST_DATA_ROW}-{LAST_DATA_ROW}, incl. floor bands). Nothing saved. "
              f"Extend the table first — see references/extend-rows.md.", file=sys.stderr)
        sys.exit(1)
    wb.save(args.workbook)
    extra = f" + {len(set(ln.get('floor') for ln in lines if ln.get('floor')))} floor band(s)" if bands else ""
    print(f"fill-design: wrote {n} design line(s){extra} into '{ws.title}'.")


def select(args):
    catalog = Catalog(args.workbook)
    wb = openpyxl.load_workbook(args.workbook)
    ws = wb[SHEET_BY_SYSTEM[args.system]]
    selcols = SEL_COLS_VRV if args.system == "vrv" else SEL_COLS_SPLIT
    sys_by_row = resolve_systems_all(ws, args.vrv_cdus, args.split_cdus) if args.system == "all" else {}
    opts = dict(total_margin=args.total_margin, sens_margin=args.sensible_margin,
                cfm_margin=args.airflow_margin, esp_margin=args.esp_margin,
                prefer_phase=not args.ignore_phase, inverter=not args.non_inverter,
                current_only=not args.include_discontinued,
                vrv_hi_seer=args.vrv_s_hi_seer,
                split_standard=args.split_standard)

    # Optional: models taken straight from the drawing. The design JSON may carry a
    # "model" per line; those lines are written as-drawn (live specs) instead of searched.
    forced = []
    if getattr(args, "design", None):
        _lines = json.load(open(args.design, encoding="utf-8"))
        forced = [(str(d.get("model")).strip() if d.get("model") else None) for d in _lines]

    report = []
    di = -1
    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        total_btu = num(ws[f"{DESIGN_COLS['total_btu']}{r}"].value)
        cfm = num(ws[f"{DESIGN_COLS['cfm']}{r}"].value)
        unit_type = ws[f"{DESIGN_COLS['unit_type']}{r}"].value
        if not total_btu and not cfm:  # nothing to select
            continue
        di += 1
        line_system = sys_by_row.get(r, "split") if args.system == "all" else args.system
        qty = ws[f"{DESIGN_COLS['qty']}{r}"].value or 1

        # --- Model specified in the drawing: write it as-drawn (no priority search) ---
        forced_model = forced[di] if di < len(forced) else None
        if forced_model:
            crec = catalog.by_model(forced_model)
            # write the full catalog model string so the live VLOOKUP formulas resolve
            ws[f"{selcols['model']}{r}"] = crec["model"] if crec else forced_model
            ws[f"{selcols['qty']}{r}"] = qty
            write_formulas(ws, selcols, r)   # live VLOOKUP specs keyed on the MODEL cell
            remarks = ["Model per drawing"]
            if crec is None:
                remarks.append("model not found in 'Data Spec AC' (specs show '-')")
            else:
                des_ph = phase_kind(ws[f"{DESIGN_COLS['power_supply']}{r}"].value)
                mod_ph = phase_kind(crec.get("odu_phase")) or phase_kind(crec.get("idu_phase"))
                if des_ph and mod_ph and des_ph != mod_ph:
                    remarks.append(f"Phase differs: designer {des_ph}-ph, model {mod_ph}-ph")
            ws[f"{selcols['remark']}{r}"] = "; ".join(remarks)
            report.append((r, line_system, "drawing", total_btu or 0,
                           crec["model"] if crec else forced_model, None, "DRAWING"))
            continue

        req = dict(
            total=total_btu or 0, sensible=num(ws[f"{DESIGN_COLS['sensible_btu']}{r}"].value),
            cfm=cfm, esp=num(ws[f"{DESIGN_COLS['esp']}{r}"].value),
            phase=phase_kind(ws[f"{DESIGN_COLS['power_supply']}{r}"].value), unit_type=unit_type,
        )
        # per-line inverter override
        lt = (unit_type or "").lower()
        if "non inverter" in lt or "non-inverter" in lt: opts["inverter"] = False
        elif "inverter" in lt: opts["inverter"] = True

        # Form factor: detect from unit type + area served + unit no (so "PFCU" / "Pre Fresh Air" is caught)
        area = ws[f"{DESIGN_COLS['area_served']}{r}"].value
        unit_no = ws[f"{DESIGN_COLS['unit_no']}{r}"].value
        ff = detect_formfactor(f"{unit_type or ''} {area or ''} {unit_no or ''}")
        # Secondary fresh-air signal: entering air near the outdoor/ambient condition
        if ff not in ("oau", "ventilator"):
            ecdb = num(ws[f"{DESIGN_COLS['ent_cdb']}{r}"].value)
            if ecdb is not None and ((32 <= ecdb <= 60) or (90 <= ecdb <= 110)):
                ff = "oau"
        rec, diff, phase_ok, snote = (None, None, None, None)
        if ff:
            rec, diff, phase_ok, snote = choose(catalog, line_system, ff, opts, req)

        def setc(field, value):
            if field in selcols and value is not None: ws[f"{selcols[field]}{r}"] = value

        if rec is None:
            hint = "" if args.include_discontinued else " (Current-only: try Inverter or --include-discontinued)"
            ws[f"{selcols['remark']}{r}"] = (
                f"NO MATCH: type='{unit_type}' need>={(total_btu or 0)*(1+args.total_margin):,.0f}Btu/h"
                f"{' ESP>='+str(req['esp']) if req['esp'] else ''}{hint}")
            report.append((r, line_system, ff or "?", total_btu or cfm or 0, None, None, "NO MATCH"))
            continue

        cap = num(rec["total_btu"])
        setc("model", rec["model"]); setc("qty", qty)
        if args.static:
            # static looked-up values (won't follow a manual MODEL change)
            setc("total_btu", cap); setc("sensible_btu", num(rec["sensible_btu"]))
            if diff is not None: setc("total_diff", round(diff / 100.0, 4))
            sreq = req["sensible"]
            if num(rec["sensible_btu"]) is not None and sreq:
                setc("sensible_diff", round((num(rec["sensible_btu"]) - sreq) / sreq, 4))
            setc("idu_type", rec["fcu_type"]); setc("cfm", rec["cfm"]); setc("esp", rec["esp"])
            setc("idu_mca", rec["idu_mca"]); setc("idu_mfa", rec["idu_mfa"]); setc("idu_kw", rec["idu_kw"])
            idu_sup = rec["idu_phase"] if rec["idu_phase"] not in (None, "-", "", 0, "0") else rec["odu_phase"]
            setc("idu_supply", idu_sup); setc("idu_wire", rec["idu_wire"]); setc("idu_cb", rec["idu_cb"])
            setc("air_filter", rec["air_filter"]); setc("drain_pump", rec["drain_pump"]); setc("idu_dim", rec["idu_dim"])
            setc("odu_type", rec["cdu_type"]); setc("odu_mca", rec["odu_mca"]); setc("odu_mfa", rec["odu_mfa"])
            setc("odu_kw", rec["odu_kw"]); setc("odu_supply", rec["odu_phase"]); setc("odu_wire", rec["odu_wire"])
            setc("odu_cb", rec["odu_cb"]); setc("safety_switch", rec["safety_switch"]); setc("odu_dim", rec["odu_dim"])
            setc("liquid", rec["liquid"]); setc("gas", rec["gas"]); setc("max_length", rec["max_length"])
            area = num(ws[f"{DESIGN_COLS['area_m2']}{r}"].value)
            if area and cap: setc("btu_per_m2", round(cap / area, 1))
        else:
            # live VLOOKUP formulas keyed on the MODEL cell — spec follows manual model edits
            write_formulas(ws, selcols, r)

        remarks = []
        if line_system == "vrv" and ff != "ventilator":
            remarks.append("VRV indoor unit — outdoor/CDU sized separately by CDU NO.")
        if snote: remarks.append(snote)
        if req["phase"] and not phase_ok:
            cp = phase_kind(rec["odu_phase"]) or phase_kind(rec["idu_phase"])
            remarks.append(f"Phase differs: designer {req['phase']}-ph, selected {cp}-ph")
        if remarks: ws[f"{selcols['remark']}{r}"] = "; ".join(remarks)
        report.append((r, line_system, ff, total_btu or cfm or 0, rec["model"],
                       None if diff is None else round(diff, 1), "OK" if phase_ok else "phase-alt"))

    print(f"select: '{ws.title}'  total_margin={args.total_margin:+.0%}  "
          f"inverter={not args.non_inverter}  prefer_phase={not args.ignore_phase}")
    print(f"{'row':>4} {'sys':<5} {'form':<11} {'req':>9} {'model':<26} {'diff%':>6}  status")
    for r, ls, ff, req_, model, diff, st in report:
        print(f"{r:>4} {ls:<5} {str(ff):<11} {req_:>9,.0f} {str(model)[:26]:<26} "
              f"{('' if diff is None else f'{diff:+.1f}'):>6}  {st}")
    print(f"--- {sum(1 for x in report if x[4] is not None)}/{len(report)} matched ---")

    # VRV outdoor (CDU) sizing — cover each CDU group's total Btu.
    # Works on the same in-memory wb: everything it reads (design pane, MODEL, Q'ty)
    # was written statically above, so no reload is needed.
    if not args.no_odu and args.system in ("vrv", "all"):
        sysmap = resolve_systems_all(ws, args.vrv_cdus, args.split_cdus) if args.system == "all" else {}
        odu_series = [s.strip() for s in args.vrv_odu_series.split(",") if s.strip()]
        targets = {}
        for tok in (getattr(args, "cdu_target", "") or "").split(","):
            tok = tok.strip()
            if "=" in tok:
                k, v = tok.split("=", 1)
                try: targets[k.strip()] = float(v.strip().replace(",", ""))
                except ValueError: pass
        cdu_report = select_cdus(catalog, ws, args.system, sysmap,
                                 not args.include_discontinued, odu_series, targets)
        if cdu_report:
            print(f"\nVRV CDU (outdoor) sizing — series {odu_series}, cover total Btu:")
            print(f"{'CDU':<12} {'req Btu/h':>10} {'ODU model':<18} {'ODU Btu/h':>10} {'cover':>6}")
            for cdu, req, model, obtu, cov, note in cdu_report:
                print(f"{cdu:<12} {req:>10,.0f} {str(model)[:18]:<18} {obtu:>10,.0f} "
                      f"{cov*100:>5.0f}%  {note}")

    # Costing sheet — compile all selected models (BOM), still on the in-memory wb
    if not args.no_costing:
        n = write_costing(catalog, wb, args.system, ws, selcols)
        if n:
            print(f"\nCosting: wrote {n} model line(s) into '{COSTING_SHEET[args.system]}'.")

    wb.save(args.workbook)


def expand_units(unit_no, qty):
    """Split a schedule Unit No. into one tag per physical FCU.
    'FCU-1-01 TO 05' -> [FCU-1-01..FCU-1-05] (zero-pad width taken from the start token).
    A bare name with qty>1 increments its trailing number; if it has none, appends -1..-n.
    Range always wins over qty if both are present."""
    import re
    s = str(unit_no or "").strip()
    try:
        qty = max(int(qty or 1), 1)
    except (TypeError, ValueError):
        qty = 1
    m = re.search(r'^(.*?)(\d+)\s+TO\s+(\d+)\s*$', s, re.IGNORECASE)   # explicit range
    if m:
        prefix, a, b = m.group(1), m.group(2), m.group(3)
        width = len(a); start, end = int(a), int(b)
        if end < start:
            start, end = end, start
        return [f"{prefix}{str(n).zfill(width)}" for n in range(start, end + 1)]
    if qty <= 1:
        return [s]
    m2 = re.search(r'^(.*?)(\d+)\s*$', s)                              # trailing number -> increment
    if m2:
        prefix, a = m2.group(1), m2.group(2); width = len(a); start = int(a)
        return [f"{prefix}{str(start + k).zfill(width)}" for k in range(qty)]
    return [f"{s}-{k + 1}" for k in range(qty)]                        # fallback suffix


def export_bim(args):
    """After selection: take VRV FCU rows from the AC Table and write them into the
    Daikin BIM 'Import_FCU_DK_BIM' template, one row per physical unit (Q'ty=1),
    expanding 'X TO Y' / Q'ty>1 into individual tags."""
    src = openpyxl.load_workbook(args.workbook, data_only=True)
    sheet = SHEET_BY_SYSTEM.get(args.system, SHEET_BY_SYSTEM["vrv"])
    ws = src[sheet]
    selcols = SEL_COLS_VRV if args.system == "vrv" else SEL_COLS_SPLIT
    sysmap = resolve_systems_all(ws, args.vrv_cdus, args.split_cdus) if args.system == "all" else {}

    units = []
    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        model = ws[f"{selcols['model']}{r}"].value
        if model in (None, "", "-"):
            continue
        # only VRV indoor units go to the FCU BIM import
        if args.system == "all" and sysmap.get(r, "split") != "vrv":
            continue
        unit_no = ws[f"{DESIGN_COLS['unit_no']}{r}"].value
        cdu_no = ws[f"{DESIGN_COLS['cdu_no']}{r}"].value
        area = ws[f"{DESIGN_COLS['area_served']}{r}"].value
        qty = ws[f"{selcols['qty']}{r}"].value or ws[f"{DESIGN_COLS['qty']}{r}"].value or 1
        ecdb = ws[f"{DESIGN_COLS['ent_cdb']}{r}"].value or 27
        ecwb = ws[f"{DESIGN_COLS['ent_cwb']}{r}"].value or 19
        idu = str(model).split("/")[0].strip()   # VRV: indoor model only (no ODU token)
        for tag in expand_units(unit_no, qty):
            units.append(dict(tag=tag, model=idu, cdu=cdu_no, area=area, ecdb=ecdb, ecwb=ecwb))

    imp = openpyxl.load_workbook(args.bim_template)
    iws = imp["FCU Import sheet"]
    DATA0 = 8

    # --- Auto-extend the pre-formatted FCU block if there are more units than rows ---
    # The template formats a fixed FCU data block (row 8 down). Find its last styled row,
    # then clone that row's full styling (font/fill/border/alignment/number-format + height)
    # into as many extra rows as the unit count needs, so new rows match the template exactly.
    from copy import copy as _copy
    def _row_styled(r):
        c = iws.cell(r, 40)  # col AN — the FCU-tag column, always styled in the block
        has_border = bool(c.border and c.border.left and c.border.left.style)
        has_fill = bool(c.fill and c.fill.patternType)
        return has_border or has_fill or iws.cell(r, 1).value is not None
    block_last = DATA0
    r = DATA0
    while _row_styled(r):
        block_last = r
        r += 1
    needed_last = DATA0 + len(units) - 1
    if needed_last > block_last:
        tmpl_row = block_last                      # clone the last styled row's look
        for nr in range(block_last + 1, needed_last + 1):
            for col in range(1, iws.max_column + 1):
                s = iws.cell(tmpl_row, col)
                d = iws.cell(nr, col)
                d._style = _copy(s._style)          # font/fill/border/alignment/number-format
                d.value = None                      # clone style only, not the sample data
            if tmpl_row in iws.row_dimensions:
                iws.row_dimensions[nr].height = iws.row_dimensions[tmpl_row].height
        print(f"export-bim: extended FCU block by {needed_last - block_last} row(s) "
              f"(template had {block_last - DATA0 + 1}, needed {len(units)}).")

    last = max(iws.max_row, DATA0 + len(units))
    # clear any prior data in the FCU Selection + main + paste blocks
    for r in range(DATA0, last + 1):
        for col in ("A", "L", "M", "N", "O", "P", "Q", "R", "S", "T",
                    "AN", "AO", "AP", "AQ", "AR", "AS", "AT", "AU",
                    "AX", "AY", "AZ", "BO", "BP"):
            iws[f"{col}{r}"] = None
        for col in ("F", "G", "H", "I", "J", "K"):
            iws[f"{col}{r}"] = None

    for i, u in enumerate(units):
        r = DATA0 + i
        iws[f"A{r}"] = "A/C"
        for col in ("F", "G", "H", "I", "J", "K"):
            iws[f"{col}{r}"] = 0
        # FCU Selection block (the real inputs); L/M/AS derive from it
        iws[f"AN{r}"] = u["tag"]; iws[f"AO{r}"] = "VRV"
        iws[f"AT{r}"] = u["model"]; iws[f"AU{r}"] = 1
        iws[f"L{r}"] = f"=AN{r}"; iws[f"M{r}"] = f"=AU{r}"
        iws[f"AS{r}"] = f'=_xlfn.XLOOKUP(AT{r},DB!E:E,DB!D:D,"NO DATA",0,1)'
        # design conditions (entering air from the AC table; rest = template defaults)
        iws[f"N{r}"] = u["ecdb"]; iws[f"O{r}"] = u["ecwb"]
        iws[f"P{r}"] = 20; iws[f"Q{r}"] = 0; iws[f"R{r}"] = 35; iws[f"S{r}"] = 26.8; iws[f"T{r}"] = 0
        # reference paste block (FCU NO. / CDU NO. / AREA / MODEL / QTY)
        iws[f"AX{r}"] = u["tag"]; iws[f"AY{r}"] = u["cdu"]; iws[f"AZ{r}"] = u["area"]
        iws[f"BO{r}"] = u["model"]; iws[f"BP{r}"] = 1

    imp.save(args.out)
    print(f"export-bim: {len(units)} FCU row(s) written to '{args.out}' (sheet 'FCU Import sheet').")
    for u in units[:60]:
        print(f"  {u['tag']:<16} {u['model']:<16} qty 1")
    if len(units) > 60:
        print(f"  ... (+{len(units) - 60} more)")


def qc(args):
    """Post-write verification. Re-opens the finished workbook and checks the Selection pane,
    the CDU combination area, and the Costing sheet. Prints a compact PASS/WARN/FAIL report
    (so Claude never needs to re-inspect the workbook cell-by-cell). Exit code 1 on FAIL."""
    catalog = Catalog(args.workbook)
    wb = openpyxl.load_workbook(args.workbook)
    sheet = SHEET_BY_SYSTEM[args.system]
    ws = wb[sheet]
    selcols = SEL_COLS_VRV if args.system == "vrv" else SEL_COLS_SPLIT
    issues, warns = [], []
    n_data = n_sel = n_nomatch = n_band = 0
    models_used = set()
    sys_by_row = (resolve_systems_all(ws, args.vrv_cdus, args.split_cdus)
                  if args.system == "all" else {})

    for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
        tot = num(ws[f"{DESIGN_COLS['total_btu']}{r}"].value)
        model = ws[f"{selcols['model']}{r}"].value
        if not tot:
            label = ws[f"{DESIGN_COLS['unit_no']}{r}"].value
            if model not in (None, "", "-"):
                issues.append(f"row {r}: model '{model}' sits on a row without a design Total Btu")
            elif label not in (None, "", "-"):
                n_band += 1            # floor band (or stray label) — must stay model-free
            continue
        n_data += 1
        remark = str(ws[f"{selcols['remark']}{r}"].value or "").upper()
        if model in (None, "", "-"):
            n_nomatch += 1
            if "NO MATCH" in remark:
                warns.append(f"row {r}: NO MATCH (remarked) — needs a flag change or manual pick")
            else:
                issues.append(f"row {r}: no model written and no NO MATCH remark")
            continue
        n_sel += 1
        rec = catalog.by_model(model)
        if rec is None:
            issues.append(f"row {r}: '{model}' not in Data Spec AC — spec VLOOKUPs will show #N/A")
            continue
        models_used.add(str(rec["model"]))
        if not num(ws[f"{selcols['qty']}{r}"].value):
            issues.append(f"row {r}: Q'ty missing")
        cat_tot = num(rec["total_btu"])
        if cat_tot:
            diff = (cat_tot - tot) / tot
            if diff < args.total_margin - 1e-9:
                warns.append(f"row {r}: {model} {diff:+.1%} vs design — below margin "
                             f"({args.total_margin:+.0%})")
            elif diff > 0.60:
                warns.append(f"row {r}: {model} oversized {diff:+.1%} vs design")

    # --- VRV CDU combination area ---
    cdu_line = ""
    if args.system in CDU_AREA:
        cdu_col, model_col, _req = CDU_AREA[args.system]
        groups = set()
        for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
            if not num(ws[f"{DESIGN_COLS['total_btu']}{r}"].value):
                continue
            if args.system == "all" and sys_by_row.get(r) != "vrv":
                continue
            c = str(ws[f"{DESIGN_COLS['cdu_no']}{r}"].value or "").strip()
            if c and c != "-":
                groups.add(c)
        written = {}
        for r in range(FIRST_DATA_ROW, LAST_DATA_ROW + 1):
            c = ws[f"{cdu_col}{r}"].value
            if c in (None, "", "-"):
                continue
            written[str(c).strip()] = ws[f"{model_col}{r}"].value
        ok = 0
        for c in sorted(groups):
            m = written.get(c)
            if m in (None, "", "-", "NO ODU"):
                issues.append(f"CDU {c}: no ODU model in the combination area")
                continue
            rec = catalog.by_model(m)
            if rec is None:
                issues.append(f"CDU {c}: ODU '{m}' not in Data Spec AC")
            else:
                models_used.add(str(rec["model"])); ok += 1
        for c in written:
            if c not in groups:
                warns.append(f"CDU {c}: in combination area but no VRV design row references it")
        cdu_line = f"  CDU groups: {ok}/{len(groups)} have a valid ODU model"

    # --- Costing sheet holds every selected model ---
    cost_line = ""
    name = COSTING_SHEET.get(args.system)
    if not args.no_costing and name and name in wb.sheetnames:
        cs = wb[name]
        in_cost = set()
        for r in range(1, cs.max_row + 1):
            v = cs[f"C{r}"].value
            if v in (None, "", "-", "MODEL"):
                continue
            rec = catalog.by_model(v)
            if rec is not None:
                in_cost.add(str(rec["model"]))
        missing = sorted(models_used - in_cost)
        for m in missing:
            warns.append(f"Costing '{name}': selected model {m} not listed")
        cost_line = f"  Costing: {len(models_used) - len(missing)}/{len(models_used)} selected models present"

    print(f"QC  sheet='{sheet}'  design rows={n_data}  selected={n_sel}  "
          f"no-match={n_nomatch}  floor bands={n_band}")
    if cdu_line:
        print(cdu_line)
    if cost_line:
        print(cost_line)
    for w in warns:
        print(f"  WARN  {w}")
    for i in issues:
        print(f"  FAIL  {i}")
    if issues:
        print(f"RESULT: FAIL ({len(issues)} issue(s), {len(warns)} warning(s)) — fix before delivery")
        raise SystemExit(1)
    print("RESULT: PASS" + (f" with {len(warns)} warning(s)" if warns else ""))


def main():
    ap = argparse.ArgumentParser(description="Daikin AC selection engine (workflow-based)")
    sub = ap.add_subparsers(dest="mode", required=True)
    fd = sub.add_parser("fill-design")
    fd.add_argument("--workbook", required=True); fd.add_argument("--system", choices=SHEET_BY_SYSTEM, required=True)
    fd.add_argument("--design", required=True)
    fd.add_argument("--floor-bands", dest="floor_bands", action="store_true", default=True,
                    help="separate floors with a band row (default); the floor label sits on the band, not every row")
    fd.add_argument("--no-floor-bands", dest="floor_bands", action="store_false",
                    help="legacy layout: write the floor on every data row, contiguous (no separator bands)")
    fd.set_defaults(func=fill_design)
    se = sub.add_parser("select")
    se.add_argument("--workbook", required=True); se.add_argument("--system", choices=SHEET_BY_SYSTEM, required=True)
    se.add_argument("--total-margin", type=float, default=-0.05,
                    help="lowest allowed (selected-required)/required for TOTAL cap. -0.05=5%% under (default)")
    se.add_argument("--sensible-margin", type=float, default=None,
                    help="if set, also gate SENSIBLE (e.g. -0.10 allows 10%% under). Default: not gated")
    se.add_argument("--airflow-margin", type=float, default=-0.05, help="ventilator airflow lower bound")
    se.add_argument("--esp-margin", type=float, default=0.0, help="ventilator ESP lower bound multiplier")
    se.add_argument("--vrv-s-hi-seer", action="store_true",
                    help="VRV indoor: try FXFQ-SVM (S Hi SEER series) first for cassette 4-way")
    se.add_argument("--split-standard", action="store_true",
                    help="Split: prefer 'Standard' labelled models (FTKF/FTKE/FTKC/FTKM) for wall type")
    se.add_argument("--non-inverter", action="store_true", help="Split: choose Non-Inverter series (default Inverter)")
    se.add_argument("--include-discontinued", action="store_true",
                    help="allow Discon. models too (default: Current models only)")
    se.add_argument("--no-odu", action="store_true",
                    help="skip VRV outdoor (CDU) sizing (default: size CDUs to cover total Btu)")
    se.add_argument("--cdu-target", default="",
                    help="per-CDU target Btu/h from the drawing, e.g. 'CDU-1-1=382000,CDU-1-2=444000'. "
                         "Listed CDUs are sized to the ODU model whose rating is CLOSEST to the target "
                         "(drawing size), not the summed indoor load; unlisted CDUs auto-size to cover.")
    se.add_argument("--vrv-odu-series", default="RXQ",
                    help="ODU model-series priority for VRV CDU sizing (default 'RXQ'; use 'RXUQ,RXQ' for single-module first)")
    se.add_argument("--no-costing", action="store_true",
                    help="skip writing the model BOM into the Costing sheet (default: write it)")
    se.add_argument("--static", action="store_true",
                    help="write fixed values instead of live VLOOKUP formulas (default: formulas)")
    se.add_argument("--ignore-phase", action="store_true")
    se.add_argument("--vrv-cdus", default=""); se.add_argument("--split-cdus", default="")
    se.add_argument("--design", default=None,
                    help="design JSON; lines carrying a \"model\" are written as-drawn (no search)")
    se.set_defaults(func=select)

    eb = sub.add_parser("export-bim",
                        help="write VRV FCU rows into the Daikin Import_FCU_DK_BIM template (1 row/unit)")
    eb.add_argument("--workbook", required=True, help="the AC Table workbook (already selected)")
    eb.add_argument("--system", choices=SHEET_BY_SYSTEM, default="vrv",
                    help="which AC Table sheet to read (default vrv; 'all' filters VRV rows)")
    eb.add_argument("--bim-template", required=True, help="Import_FCU_DK_BIM.xlsx template")
    eb.add_argument("--out", required=True, help="output path for the filled BIM import file")
    eb.add_argument("--vrv-cdus", default=""); eb.add_argument("--split-cdus", default="")
    eb.set_defaults(func=export_bim)

    q = sub.add_parser("qc", help="verify a selected workbook before delivery "
                                  "(compact PASS/WARN/FAIL report; exit 1 on FAIL)")
    q.add_argument("--workbook", required=True); q.add_argument("--system", choices=SHEET_BY_SYSTEM, required=True)
    q.add_argument("--total-margin", type=float, default=-0.05,
                   help="warn when (selected-required)/required falls below this (default -5%%)")
    q.add_argument("--no-costing", action="store_true", help="skip the Costing-sheet check")
    q.add_argument("--vrv-cdus", default=""); q.add_argument("--split-cdus", default="")
    q.set_defaults(func=qc)
    args = ap.parse_args(); args.func(args)


if __name__ == "__main__":
    main()
