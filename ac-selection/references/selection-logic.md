# Selection logic and adjustable conditions

How the engine chooses a model for one design line, and how to tune it from a prompt.

## Inputs read per design line (from the Design-Spec pane)
- **Total cooling** (col L) — the capacity to match, in Btu/h.
- **Unit type** (col H) — mapped to a form factor (cassette / wall / duct / ceiling / floor).
- **Q'ty** (col I), **ESP** (col O, used for duct), **Power supply** (col Q → 1- or 3-phase).
- **Area m²** (col G) — used to back-compute Btu/m².

## Capacity basis
Match against the catalog's **Total Capacity @ 27°CDB / 19°CWB (Btu/h)** — column `P`
in `Data Spec AC`. This is the Thai-standard rating condition (per the designer's intent).

## The rule (default)
1. **Form factor filter** — keep catalog rows whose `TYPE FOR BOQ` matches the requested type.
   For a cassette with a stated way-count (4/2/1), prefer that `AE` code; if that sub-type
   doesn't exist in the chosen range, fall back to the available cassette and note it in Remark.
2. **System filter** — `split` keeps `SA-/RA-/PA-` rows; `vrv` keeps `VRV-IDU/VRV-AHU` rows.
3. **Capacity floor** — keep only candidates with
   `total_btu ≥ required × (1 + min_margin)`, where `min_margin` defaults to **−0.05**
   (selected may be at most **5 % below** the requirement; "ติดลบไม่เกิน 5%").
4. **ESP gate (duct only)** — if the line has an ESP, require catalog `ESP ≥ required ESP`.
5. **Rank** the survivors, best first:
   1. **phase match** (designer phase == model phase) — unless `--ignore-phase`,
   2. **closeness** — smallest `|selected − required| / required`,
   3. **smaller capacity** — cheaper proxy (no price column exists; per the engineer's call),
   4. **Standard series** preferred over premium (silent tie-break),
   5. **current refrigerant** — R32 > R410A > R22.
6. If nothing clears the floor → write a `NO MATCH` note in Remark (states what was needed).

> "Cheapest" has no price column in this workbook (the Costing sheets are install-cost,
> not unit price). Per the engineer's decision, the engine treats **Standard series +
> smallest sufficient capacity** as the cost proxy and does **not** invent prices.

## Phase handling
Phase is a *ranking preference*, not a hard filter: if no same-phase model fits, the engine
still selects the best-fitting model of another phase and writes a Remark like
`Phase differs: designer 1-ph, selected 3-ph`. Use `--ignore-phase` to stop prioritising phase.

## Adjustable conditions (prompt → flag)
The engineer can change conditions in plain language; translate to flags on `select`:

| Prompt (any language)                              | Flag                       |
|----------------------------------------------------|----------------------------|
| "ยอมติดลบได้ถึง 10%" / "allow up to 10% under" / "±10%" | `--min-margin -0.10`       |
| "ห้ามต่ำกว่าโหลดเลย" / "never undersize"            | `--min-margin 0.0`         |
| "เลือกใหญ่กว่าได้ ไม่ซีเรียสเฟส"                    | `--ignore-phase`           |
| "เปลี่ยนไปทำเป็น VRV" / "do it as VRV"              | `--system vrv` (re-run)    |
| "รวมทั้งหมดในชีต All" / "put both in All"           | `--system all` (re-run)    |
| "CDU-2-1 เป็น VRV" / "force these CDUs as VRV"      | `--vrv-cdus CDU-2-1,...`   |
| "CDU-1-3 เป็น Split"                                | `--split-cdus CDU-1-3,...` |

`min_margin` only sets how far **below** the load a unit may be; the engine always then
picks the **closest** acceptable unit, so a larger unit is chosen only when no closer one
clears the floor.

## Remark conventions (col BE / AU)
- `Phase differs: designer X-ph, selected Y-ph`
- `Requested N-way cassette not in range; selected available cassette`
- `NO MATCH: need >= <btu> Btu/h [+ ESP>=x] type='<type>'`
Keep remarks short and actionable — they are read by reviewers, not the model.

## Scope / limitations (state these honestly to the user)
- **Split / All**: fully selected (matched IDU+ODU set, all key spec columns filled).
- **All sheet = VRV + Split mixed.** The engine resolves each line by **CDU NO.** grouping
  (shared CDU → VRV indoor unit; unique CDU → split set); override with `--vrv-cdus` /
  `--split-cdus`. VRV lines in the All sheet fill the indoor-side columns; their condenser
  is sized separately (see below). The All sheet's BH–BL array-formulas auto-derive the BOM
  category from the written model.
- **VRV**: the engine selects **indoor units** by type + capacity and writes the core columns.
  VRV **outdoor (CDU) sizing, module combination and the % combination ratio are NOT
  auto-computed** — group IDUs by `CDU NO.` and size the ODU separately, or extend the engine.
- The engine never overwrites the workbook's own formula/summary cells.
