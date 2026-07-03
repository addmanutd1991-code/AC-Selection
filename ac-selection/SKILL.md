---
name: ac-selection
description: >
  Select air-conditioning units against a designer's Load Schedule using the Daikin
  "AC Table" Excel workbook (the file with sheets "Data Spec AC", " AC Table ( Split )",
  "AC Table ( VRV )", " AC Table ( All )", and Costing sheets). Use this whenever the user
  wants to choose/select AC equipment, fill an AC equipment schedule, match Daikin models to
  a cooling-load schedule, or turn a designer spec (e.g. an FCU/CDU load schedule PDF) into a
  filled selection table — especially when they mention "เลือกเครื่องปรับอากาศ", "AC Table",
  "Load Schedule", "Design Spec", "FCU/CDU schedule", "Split / VRV selection", or hand over
  this workbook. The deliverable is the same .xlsx in the original format with the Selection
  pane filled in. Trigger even if the user just uploads the workbook and a load schedule and
  asks to "select the units" without naming this skill.
---

# AC selection (Daikin "AC Table" workbook)

Fill the **Selection** side of the AC Table workbook by matching each line of a designer's
load schedule to a model from the **`Data Spec AC`** catalog. Work entirely in the Excel
file — the final deliverable is that same `.xlsx`, in the original format, with column `U →`
filled and a Remark on anything notable.

The engine is `scripts/select_ac.py`. It never touches the workbook's formulas, formatting,
or Costing sheets — it only writes the Design and Selection panes of one AC Table sheet.

## Before doing anything
1. Always operate on a **copy** of the user's upload, e.g.
   `cp "<upload>.xlsx" /home/claude/out.xlsx`, so the original is preserved.
2. **Read `references/workbook-map.md`** to confirm sheet names and column positions against
   the user's actual file (revisions shift things). The script assumes the documented layout.
3. **Read the other references only when the situation calls for them** — the selection logic
   is already implemented inside `select_ac.py`, so a plain run needs none of these:

   | Read… | when… |
   |---|---|
   | `workflow-priority.md` | the engineer questions/overrides the series priority, or a pick needs justifying |
   | `selection-logic.md` | the user's wording doesn't map to a flag via the Step-3 list below |
   | `from-drawing.md` | the designer input is a **plan drawing** (ผังพื้นแอร์): tag anatomy, "printed model wins", forced models |
   | `floor-schedule.md` | floor-band layout questions (bands are on by default anyway) |
   | `bim-export.md` | running `export-bim` on an `Import_FCU_DK_BIM` template |

## Decide the system (ask if unclear)
Routing is by the user's instruction:
- "ทำเป็น Split" → `--system split` (every line is split)
- "ทำเป็น VRV" → `--system vrv` (every line is a VRV indoor unit)
- "รวมใน All" → `--system all` — **the All sheet holds VRV *and* Split mixed in one table.**

In **All** mode the engine decides each line's system from the **CDU NO.** grouping:
a CDU NO. shared by ≥2 indoor lines → **VRV**; a CDU with a single line → **Split**.
Override per CDU with `--vrv-cdus "CDU-2-1,CDU-2-2"` / `--split-cdus "CDU-1-3"` when the
engineer says so. The All sheet's own array-formulas (cols BH–BL) auto-classify the BOM
category from the model you write into `U`, so never write into that helper area.

If they haven't said which system, ask once.

## Workflow

### Step 1 — Get the designer data into the Design pane
If the schedule is in a PDF/image/text (like an FCU–CDU load schedule), first **digitise it
into a JSON array**, one object per indoor unit, then write it with `fill-design`. Fields
(all optional except `total_btu` and `unit_type`):

```json
[
  {"floor":"1st.FLOOR","room_type":"Office","unit_no":"FCU-1-1","cdu_no":"CDU-1-1",
   "area_served":"Open Office","area_m2":40,"unit_type":"Ceiling Cassette Type (4-Way)",
   "qty":1,"total_btu":36000,"sensible_btu":27000,"cfm":900,"esp":0.0,
   "power_supply":"380/3/50"}
]
```

```bash
python scripts/select_ac.py fill-design --workbook /home/claude/out.xlsx \
       --system split --design /home/claude/design.json
```

`unit_type` only needs to contain a keyword the engine maps: *cassette* (optionally "4/2/1-way"),
*wall*, *duct*, *ceiling/suspended*, *floor*. `power_supply` is `V/Ph/Hz` (e.g. `220/1/50`,
`380/3/50`). If the designer already typed their spec into the sheet, **skip this step**.

> **Floor separation (default).** When design lines carry a `floor`, `fill-design` separates the
> floors with a **band row** (the light-blue "Xst.FLOOR" strip, styled like the template's row-17
> band) instead of repeating the floor on every data line — the engineer's preferred "แยกชั้น"
> layout. The first floor reuses row 17; each later floor opens a band row inside the 18–70 block,
> and the per-row FLOOR cell (col B) is left blank because the band carries it. `select`,
> `select_cdus`, costing and `export-bim` all **skip band rows** automatically (no `total_btu` /
> no model), so the combination block, % combi and BIM export are unaffected. Pass
> `--no-floor-bands` for the legacy contiguous layout (floor written on every row). Keep the
> design JSON **data-only** — never add band entries; bands are emitted from the `floor` field.
> Consolidate identical adjacent units that serve the **same zone** into one line with a `X TO Y`
> `unit_no` + `qty` (e.g. `"FCU-1-06 TO 07"`, `qty:2`); units in different rooms stay on their own
> lines. See `references/floor-schedule.md`.

> **Model already specified (e.g. from a plan drawing).** If a design line carries a `"model"`
> key, that model is used **as-drawn** — no priority search. Add it to the JSON and pass the same
> `--design` file to the `select` step (Step 2). The engine expands the IDU token to the full
> `IDU / ODU` catalog set, writes Q'ty + live spec formulas + Diff% vs the printed load, and marks
> the row **DRAWING**. Lines without `"model"` are still searched normally. See
> `references/from-drawing.md` for the full plan-drawing workflow and the "printed model wins over
> printed BTU" rule.

### Step 2 — Select the models
```bash
python scripts/select_ac.py select --workbook /home/claude/out.xlsx --system split
# add --design design.json when any line carries a "model" to honour drawn models as-is:
python scripts/select_ac.py select --workbook /home/claude/out.xlsx --system split --design design.json
```
This reads every non-empty Design line (rows 18–70), picks the best model, and writes the
Selection pane plus Remarks. It prints a per-row report (form factor, chosen model, diff %, status).

**Live formulas (default):** the spec cells are written as `VLOOKUP` formulas keyed on the
MODEL cell (col U), looking up `'Data Spec AC'`. So if the engineer later **changes a model by
hand in col U, every spec value (capacity, type, CFM, ESP, pipes, phase, breaker…) and the
Diff % auto-update**. Use `--static` to write fixed values instead.

Per the workflow: detect form factor from the unit type → pick the **default model series**
for that (system, inverter, form factor) that has a unit meeting the rule, falling to the next
series only if the default lacks a fitting size. Capacity basis is **Total @27°CDB/19°CWB**;
default allows at most **5 % undersize**, prefers the closest size, same phase. Ducts also gate
on **ESP**; ventilators (VAM/VKM/OAU/HRV) select on **airflow + ESP** instead of capacity.
**Fresh-air / pre-cool / OAU / PFCU** units (or any line whose entering air is near the outdoor
condition) are selected as **Outdoor Air Processing Units** — `FXMQ××BFV2S` (default) then
`FXMQ××MFV1` — covering both the fresh-air load and the airflow.
Split defaults to **Inverter**. **Only Current models are selectable** (catalog STATUS = Current);
discontinued models are skipped. Full series lists in `references/workflow-priority.md`.

> If a form factor has no Current model in its series (e.g. Split Non-Inverter 4-way cassette
> is fully discontinued), the line is reported NO MATCH — switch to Inverter, or pass
> `--include-discontinued` to allow Discon. models.

### Design-pane note — the AREA column
Column **F "AREA SERVED"** holds the **air-conditioned usage-area name** (พื้นที่การใช้งานเครื่อง),
e.g. the room/zone the unit serves. When digitising a schedule, put that name in `area_served`.
Column **G "Area (m²)"** is the numeric floor area used for the Btu/m² figure.

### Step 3 — Adjust conditions on request (re-run `select`)
Translate the user's words to flags:
- "ยอม Total ตก 10% / ±10%" → `--total-margin -0.10`
- "ยอม Sensible ตก 10%" → `--sensible-margin -0.10` (otherwise Sensible isn't gated)
- "เลือกตาม Total เฉย ไม่สน Sensible" → just omit `--sensible-margin` (default)
- "ทำเป็น Non-Inverter / รุ่นธรรมดา" → `--non-inverter`
- "ventilator airflow ตกได้ 10%" → `--airflow-margin -0.10`
- "ไม่ซีเรียสเฟส" → `--ignore-phase`
- "CDU-2-1 เป็น VRV" (All sheet) → `--vrv-cdus CDU-2-1`
Re-running `select` overwrites the Selection pane cleanly, so iterate freely.

### Step 4 — QC (required, before every delivery)
```bash
python scripts/select_ac.py qc --workbook /home/claude/out.xlsx --system split
```
Re-opens the finished file and verifies in one pass: every design line has a MODEL + Q'ty; every
model (IDU and CDU) exists in `Data Spec AC` — so no spec `VLOOKUP` will show `#N/A`; Diff % is
within margin (warns on >5 % under or gross oversizing); floor-band rows carry no model; every
VRV CDU group has a valid ODU in the combination area; and the Costing sheet lists every selected
model. It prints a compact `PASS` / `PASS with warnings` / `FAIL` report and exits 1 on FAIL —
fix FAILs (usually a re-run of `select` with adjusted flags) before presenting. **Never inspect
the workbook cell-by-cell with ad-hoc openpyxl code — `qc` already covers it** and its output is
far cheaper than dumping cells.

### Step 5 — Deliver
Present the finished `.xlsx` with `present_files`, and give a short summary of the report
(how many matched, any `NO MATCH`/phase/cassette-way remarks). Don't paste the whole table —
the `qc` summary line plus notable remarks is enough.

## VRV outdoor (CDU) sizing — automatic
In `vrv`/`all` mode, after indoor selection the engine sizes each **VRV outdoor unit (CDU)** to
**cover the group's total capacity**: it sums each CDU group's indoor Btu (Σ Total × Q'ty) and
picks a **Current** VRV-ODU covering it, following an **ODU series priority** from
`--vrv-odu-series` (**default `RXQ`** — RXQ leads; pass `RXUQ,RXQ` only if the engineer asks
for the RXUQ single-module line first). For the **VRV S Hi SEER** line use
`--vrv-odu-series RSUQ,RXQ`: small groups get RSUQ (VRV S Hi SEER), larger groups fall to
RXQ××BY1S (Standard). It writes the CDU No. + ODU model into the CDU-combination area (BC/BD on
the VRV sheet, BM/BN on All) and the OUTDOOR UNIT section (col D), so the sheet's own array-formulas
compute the FCU/ODU index and **% combination**. Console prints a CDU schedule. Pass `--no-odu` to skip.

**Sizing the CDU to the drawing capacity (not the indoor sum).** When the designer's plan already
prints a condenser size per CDU (e.g. `CDU-1-1  382,000 BTU/h`), the engineer usually wants the ODU
model chosen to **match that printed capacity**, not the summed indoor load (over-/under-combination
is intentional). Pass `--cdu-target "CDU-1-1=382000,CDU-1-2=444000,…"`: each listed CDU is sized to
the ODU model whose rating is **closest** to the drawing Btu/h (so `382,000 → RXQ40BY1S`,
`95,500 → RXQ10BY1S`, etc.), and the `CAP.REQ` cell records that target. CDUs **not** listed still
auto-size to cover their indoor sum. Combine with `--vrv-odu-series` to choose the family.

Split air-cons default to the **Standard** series (FCFC/FBFC/FHFC lead the priority lists; Premium
FBA/FHA come later) — so "Split = Standard" is the default behaviour.

## Costing sheet — model BOM (automatic)
After selection the engine compiles **every selected model** (indoor + outdoor) into the matching
**Costing** sheet (`Costing ( All ) ` / `Costing ( VRV )` / `Costing (Split )`), aggregating by
model into the MODEL rows: MODEL (col C), DESCRIPTION (col K, from the catalog), Q'TY (col Q),
filling the `( A )` block first and overflowing into `( B )` if present. Pass `--no-costing` to skip.

> "Cover" means ODU Btu ≥ Σ indoor Btu (≈100 % coverage). Real designs often run an
> over-combination ratio (indoor sum > ODU rating, up to ~130 %); if the engineer wants the
> tighter designer rating, they can change the ODU model by hand — the % combination recomputes.

## Export VRV FCUs to the Daikin BIM importer (`export-bim`)
When the selection contains **VRV** indoor units and the user has a `Import_FCU_DK_BIM` template,
push the selected FCU **models** into it — **one row per physical unit, Q'ty = 1** — expanding any
`X TO Y` range or `Q'ty>1` into individual tags (e.g. `FCU-1-01 TO 05` → `FCU-1-01 … FCU-1-05`,
five rows). Run this **after** `select`:

```bash
python scripts/select_ac.py export-bim --workbook /home/claude/out.xlsx --system vrv \
       --bim-template /path/Import_FCU_DK_BIM.xlsx --out /home/claude/Import_FCU_DK_BIM_filled.xlsx
```

It reads the AC Table **VRV** sheet (Unit No. col D, CDU No. col E, Area col F, MODEL col U, Q'ty
col W), and into the template's **'FCU Import sheet'** writes, from row 8 down, the **FCU Selection
block** that drives the importer: `AN` = FCU Tag (the expanded unit no.), `AO` = `VRV`, `AT` = FCU
model, `AU` = 1 — plus `L`=`=AN`, `M`=`=AU`, and the `AS` `XLOOKUP` that derives FCU Type from the
model via the `DB` sheet. It also fills the reference paste block (`AX` FCU NO., `AY` CDU NO., `AZ`
AREA, `BO` MODEL, `BP` QTY) and copies entering-air (`N`/`O`) from the AC table. Only VRV rows are
exported (Split/SkyAir are skipped); with `--system all` it filters VRV rows via `CDU NO.`. If a
model isn't in the BIM `DB` list, it's still written and the `AS` cell shows `NO DATA` (a
naming-map gap, not a selection error).

**More units than template rows → auto-extended.** The template's FCU block is pre-formatted for a
fixed number of rows (e.g. 8–35). When the expanded unit count exceeds it, `export-bim` finds the
last styled row, **clones its full styling (fill/border/alignment/number-format + row height) into
the extra rows**, then writes the values — so the block is always fully formatted at any project
size, with no manual row-insertion. It prints `extended FCU block by N row(s)`. See
`references/bim-export.md`.

## Honest scope
- **Split / All**: fully selected — matched IDU+ODU set and all key spec columns filled.
- **VRV**: indoor units are selected by type + capacity, and each **CDU is auto-sized** to a
  single ODU module covering the group's total Btu (or matching `--cdu-target`). What is **not**
  auto-composed is a **multi-module combination** (e.g. a 34-HP bank built from 16+18): when a
  group exceeds the largest single module, the report says *"exceeds largest ODU — combine
  modules"* and the engineer picks the module split by hand.
- No per-model price exists in this workbook, so "cheapest" means **Standard series + smallest
  sufficient capacity**, not a real price — never invent prices.

## If the layout doesn't match
If `select` reports many `NO MATCH` or writes to wrong cells, the template revision likely
shifted columns. Re-derive the map by inspecting the file (header row 16, the `Data Spec AC`
columns) and update the `*_COLS` / `CAT` dicts at the top of `scripts/select_ac.py`.
