# Exporting VRV FCUs to the Daikin BIM importer (`Import_FCU_DK_BIM`)

The Daikin BIM tool ingests indoor units through the `Import_FCU_DK_BIM.xlsx` workbook, sheet
**'FCU Import sheet'**. This skill writes the selected **VRV** FCUs into that template after
`select`, one row per physical unit.

## What the template expects
- Header occupies rows 1–7; **data starts at row 8**.
- The real inputs live in the **FCU Selection** block:
  - `AN` FCU Tag No. · `AO` Series (`VRV`) · `AP` Refrigerant · `AQ`/`AR` CU Type/Model
    (*Multi-Split only* — left blank for VRV) · `AS` FCU Type · `AT` **FCU Model** · `AU` Q'ty.
  - `AS` is a formula: `=XLOOKUP(AT, DB!E:E, DB!D:D, "NO DATA", 0, 1)` — it derives the FCU Type
    from the model using the `DB` sheet, so only `AT` needs a valid model.
- The main columns mirror the selection: `L` Unit Designation = `=AN`, `M` Q'ty = `=AU`,
  `A` Cat = `A/C`, and design conditions `N..T` (Room/Return air, Outdoor air).
- A scratch **paste block** (`AX` FCU NO., `AY` CDU NO., `AZ` AREA, … `BO` MODEL, `BP` QTY) exists
  for copying the AC-table columns across; the engine fills it too for traceability.

## The two rules implemented
1. **VRV only.** Only VRV indoor units are exported; Split/SkyAir rows are skipped. The model
   string is the AC-Table VRV `MODEL` (col U), i.e. the indoor-unit model (no ODU token).
2. **One row per unit, Q'ty = 1.** A schedule line that covers several units is split:
   - `FCU-1-01 TO 05` (Q'ty 5) → `FCU-1-01, FCU-1-02, FCU-1-03, FCU-1-04, FCU-1-05` — 5 rows.
   - Zero-pad width is taken from the start token (`01` → two digits).
   - A bare tag with Q'ty>1 and no range increments its trailing number; if it has none, `-1..-n`
     is appended. An explicit `TO` range always wins over Q'ty.

## Command
```bash
python scripts/select_ac.py export-bim \
  --workbook /home/claude/out.xlsx --system vrv \
  --bim-template /path/Import_FCU_DK_BIM.xlsx \
  --out /home/claude/Import_FCU_DK_BIM_filled.xlsx
```
`--system all` reads the All sheet and exports only the rows whose `CDU NO.` resolves to VRV.
Existing data rows in the template are cleared before writing, and rows past the data are blanked.

## Auto-extending the FCU block when there are more units than template rows
The template ships a **fixed, pre-formatted FCU data block** (e.g. rows 8–35 = 28 rows, each with
the yellow input fill, medium borders, and the per-row `AS` `XLOOKUP`). A real project often has
**more indoor units than that block holds** — when expanded one-row-per-unit it can easily exceed
the formatted range, and writing raw values into the blank rows below would produce unstyled,
border-less rows that look broken and may miss row-level formatting the BIM tool relies on.

`export-bim` handles this automatically:
1. It scans down from row 8 to find the **last styled row** of the block (a row counts as styled if
   col `AN` carries a border/fill or col `A` has a value).
2. If the expanded unit count needs more rows than that, it **clones the last styled row's full
   styling** — font, fill, border, alignment, number format (`cell._style`) and the row height —
   into each additional row, leaving the values blank.
3. Only then are the unit values written. The console prints e.g.
   `extended FCU block by 6 row(s) (template had 28, needed 34).`

So the deliverable always has a clean, fully-formatted block sized to the actual unit count. The
clone copies *style only*, never the sample data, and the `AS` formula is (re)written per row by the
normal write step, so every extended row resolves its FCU Type exactly like the original block.
No manual row-insertion or reformatting is needed regardless of project size.

## Model-name matching
The AC-Table catalog VRV-IDU names (FXFTQ…, FXFSQ…, FXSQ…, FXAQ…, FXFQ…) largely match the BIM
`DB!E` model list, so `AS` resolves the FCU Type automatically. Some catalog entries carry
annotations (e.g. trailing "( Max.)") or are older series not present in `DB`; for those the model
is still written and `AS` shows `NO DATA`. That is a naming-map gap to confirm with the user — it
is not a selection failure. Do not silently rename a model to force a match.
