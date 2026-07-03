# Workbook map — Daikin "AC Table" selection file

This file documents the structure the engine depends on. Read it when the template
changes, when a column doesn't line up, or to validate a new revision of the file.

## Sheets and routing

The workbook ships three parallel sheet *families*; pick by system:

| `--system` | AC Table sheet (write target) | Costing sheet (untouched) |
|-----------|-------------------------------|---------------------------|
| `split`   | ` AC Table ( Split )`         | `Costing (Split )`        |
| `vrv`     | `AC Table ( VRV )`            | `Costing ( VRV )`         |
| `all`     | ` AC Table ( All )`           | `Costing ( All ) `        |

Note the leading/trailing spaces in several sheet names — they are part of the name.
The master catalog used for every selection is the sheet **`Data Spec AC`** (~2,900 model rows).

## AC Table layout (all three families)

- Header band: rows 1–16 (multi-row merged headers). **Row 16 is the single clean machine header.**
- Data block: **rows 18–70**, pre-formatted and pre-labelled (FLOOR is pre-filled). Write here.
- Left pane (cols **B–R**) = *Design Spec — By Designer* (the input you type / fill from a load schedule).
- Right pane (cols **U →**) = *Selection — By Siam Daikin Sales* (what the engine fills).
- A helper/summary area to the right (cols BG+ / rows 74+) and an `ABB` breaker lookup
  are driven by the sheet's own formulas. **Do not overwrite formula cells.**

### Design-Spec (input) columns — same for Split / All / VRV
`B` Floor · `C` Room type · `D` Unit no. · `E` CDU no. · `F` **AREA SERVED = air-conditioned usage-area name** ·
`G` Area m² (numeric, for Btu/m²) · `H` Unit type · `I` Q'ty · `J` Ent.air °CDB (def 27) · `K` Ent.air °CWB (def 19) ·
`L` **Total cooling Btu/h** · `M` Sensible Btu/h · `N` Air flow CFM · `O` **ESP in.wg** ·
`P` Power input kW · `Q` **Power supply V/Ph/Hz** · `R` Btu/m² (auto = L÷G).

### Selection (output) columns — **Split / All** family
`U` Model · `V` Q'ty · `W/X` Ent.air · `Y` Total Btu/h · `Z` Sensible · `AA/AB` Diff % ·
`AC` IDU type · `AD` CFM · `AF` ESP · `AH/AI` MCA/MFA · `AJ` kW · `AK` IDU supply ·
`AL` wire · `AM` CB · `AN` filter · `AO` drain pump · `AP` IDU dim ·
`AQ` ODU type · `AR/AS` MCA/MFA · `AT` kW · `AU` ODU supply · `AV` wire · `AW` CB ·
`AX` safety switch · `AY` ODU dim · `AZ` O→I wire · `BA` Liquid pipe · `BB` Gas pipe ·
`BC` Max length · `BD` Btu/m² · `BE` **Remark**.

### Selection (output) columns — **VRV** family (shifted!)
`U` Model · `W` Q'ty · `Z` Total Btu/h · `AA` Sensible · `AB/AC` Diff % ·
`AD` CFM · `AF` ESP · `AO` Liquid · `AP` Gas · `AT` Btu/m² · `AU` **Remark**.
(VRV indoor/outdoor detail cells are largely template-driven; the engine writes the core fields.)

## `Data Spec AC` catalog schema (1-indexed source columns)

`B` **STATUS** (`Current` / `Discon.`) · `G` model · `H` description · `I` **TYPE FOR BOQ** (form factor in words) ·
`J` **TYPE OF AC** (system class) · `K` HP · `L` cap.index · `P` **Total cap Btu/h @27°CDB/19°CWB** ·
`R` sensible Btu/h · `AE` FCU type code · `AF` CFM · `AI` **ESP in.wg (max)** ·
`AK` IDU kW · `AM` IDU V/Ph/Hz · `AN/AO` IDU MCA/MFA · `AP` IDU wire · `AQ` IDU CB ·
`AT` IDU dim · `AU` air filter · `AV` drain pump ·
`AX` CDU type · `BB` ODU kW · `BF` **ODU V/Ph/Hz** · `BG` ODU MCA · `BI` ODU MFA ·
`BO` ODU wire · `BP` ODU CB · `BQ` safety switch · `BT` ODU dim ·
`BV` control cable · `BX` Liquid · `BY` Gas · `CB` Max length.

### `TYPE OF AC` (col J) → system class
- **Split**: `SA-R32`, `SA-R410A`, `SA-R22`, `RA-R32`, `PA-R410A`, `PA-R22`, `PA WC`.
  A split row's **MODEL holds the matched set** `IDU / ODU` (e.g. `FTM13PV2S / RM13PV2S`).
- **VRV**: `VRV-ODU` (condensers), `VRV-IDU` / `VRV-AHU` (indoor units) are **separate rows**.
- `Multi-IDU` / `Multi-ODU` = multi-split (handled like split IDUs if needed).

### `TYPE FOR BOQ` (col I) → form factor keywords the engine matches
`cassette` → "cassette" · `wall` → "wall" · `duct` → "duct" ·
`ceiling` → "suspend"/"ceiling mounted" · `floor` → "floor".
Cassette sub-type via `AE` code: `CC4W` (4-way), `CC2W` (2-way), `CC1W` (1-way).
**Split range is 4-way cassette only**; 2-/1-way exist only in the VRV indoor range.

## CDU combination area (VRV outdoor sizing)
Each AC Table sheet has a CDU-combination block whose **input** cells are CDU No. + ODU MODEL
(+ optional CAP.REQ); the rest are sheet formulas. Columns: VRV sheet `BC`=CDU No, `BD`=ODU MODEL,
`BI`=CAP.REQ; All sheet `BM`/`BN`/`BS`. The sheet auto-derives the ODU index (array-formula
`INDEX('Data Spec AC'…, MATCH(BD,…), …)`), sums the FCU indexes per CDU (`SUMIF`), and computes
`% COMBI`. The OUTDOOR UNIT section (rows 74+) shows each CDU's model via `INDEX/MATCH` keyed on
col `D` = CDU No. The engine writes only the input cells (CDU No, ODU MODEL, col D).

## Percent-formatted Diff cells
The Diff cells (`AA/AB/AE/AG` etc.) use a `0.00%` number format, so the engine writes the **ratio**
(e.g. `(Y−L)/L` → 0.267), which Excel displays as `26.70%`. Do **not** multiply by 100.

## Live-formula mode (default)
In the default mode the Selection spec cells are `VLOOKUP` formulas, not fixed values, so a
manual model change in col U refreshes everything. The lookup table is the catalog starting at
the MODEL column: `'Data Spec AC'!$G:$CB`. A catalog column at absolute index `c` is reached
with VLOOKUP `col_index_num = c − 6` (because G is column 7). Example: Total cap is catalog
`P`=16 → offset 10; Gas pipe `BY`=77 → offset 71. Diff % cells reference the designer columns
(e.g. `AA = (Y − L)/L×100`). The `LOOKUP_OFFSET` map in `scripts/select_ac.py` holds every offset;
if a future revision shifts catalog columns, update that map (and re-confirm `$G:$CB` still spans them).
