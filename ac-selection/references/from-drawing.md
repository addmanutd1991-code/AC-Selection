# Selecting from a plan drawing (AC Plan), not a load schedule

Some projects hand over **architectural AC plans** (ผังพื้นแอร์) instead of — or in addition to —
a tabular load schedule. Each indoor unit is tagged on the plan, and the table still has to be
filled. This path digitises those tags into the same Design JSON and fills the same Selection pane.

## Tag anatomy
A unit tag on these plans is three lines stacked at the unit symbol:

```
FCU-2-07          <- Unit No.
FTKB24ZV2S        <- Daikin MODEL (indoor/IDU token; sometimes a substitution note nearby)
20,500 BTU/h      <- design Total cooling load
```

Room-type zones are labelled separately on the plan (e.g. SDB, STW, DLX, TRP, SUP, FMS, ACC-SDB,
ACC-DLX for a hotel) — put that into `room_type` / `area_served`. Diffuser/duct callouts
(SAG sizes, "Double deflection") and FCU symbols (4-way cassette square vs. wall vs. ducted run)
confirm the **form factor**.

## The rule (per the engineer)
1. **Model is printed on the plan → use that model as-drawn.** Do *not* re-run the priority search.
   The drawn model wins even if the printed BTU and the model's catalog rating don't match
   (e.g. FTKB24ZV2S tagged "20,500 BTU/h" — keep FTKB24ZV2S). Put the model in the JSON `model`
   field and the printed load in `total_btu`.
2. **Only a BTU is printed (no model) → select by priority** exactly as for a load schedule
   (see `workflow-priority.md` / `selection-logic.md`).
3. **Unsure of the AC type** (the symbol/abbreviation is ambiguous and no model is printed) →
   **ask the user**; don't guess the form factor.

## Substitution notes
Designers sometimes annotate a forced change, e.g. a red cloud:
*"เปลี่ยนจาก 1way cassette เนื่องจากไม่มีในระบบ Split type"* (changed from a 1-way cassette
because Split type has none). In Split, **1-/2-way cassettes don't exist** (4-way only), so such
units are re-typed — usually to a wall or 4-way unit, and the plan already prints the new model.
Honour the printed model and keep the note in the Remark if useful.

## Model-suffix / lineup mapping (drawn token → current catalog model)
Drawings often carry an **older suffix** for a model that the catalog now ships under a newer
suffix. The drawn capacity/size is right; only the suffix moved. Map to the **Current** catalog
model so the live VLOOKUP resolves (the superseded one is usually `Discon.`):
- **VRV 4-way cassette** `FXFQ··AVM` (older) → `FXFQ··AVS` (current). `AVM` returns no match.
- **VRV wall** `FXAQ··AVMS` (older A-series, now `Discon.`) → `FXAQ··BVMS` (current B-series).
  Same nominal Btu (e.g. `FXAQ32AVMS`/`FXAQ32BVMS` = 12,300; `FXAQ63` = 24,200). The 80-size
  exists only as `FXAQ80BVMS`. If a hand-off table or older schedule shows the A-series, prefer
  the **B-series printed on the current plan** and note the swap if it matters.
- **VRV slim duct** appears as `FXSQ··PAVS` in this catalog revision.
Always confirm the drawn token against `Data Spec AC` (STATUS = `Current`) before writing it; if a
drawn token is only `Discon.`, substitute the current-suffix sibling of the same size.

## How to feed it to the engine
Add a `"model"` key to the relevant Design JSON objects (IDU token is fine — the engine expands it
to the full `IDU / ODU` catalog set so the live VLOOKUP specs resolve):

```json
[
  {"floor":"2nd.FLOOR","room_type":"SDB","unit_no":"FCU-2-07","area_served":"Guest Room (SDB)",
   "unit_type":"Wall Mounted Type","qty":1,"total_btu":20500,"power_supply":"220/1/50",
   "model":"FTKB24ZV2S"},
  {"floor":"2nd.FLOOR","unit_no":"FCU-2-99","area_served":"Lobby","unit_type":"Concealed Duct Type",
   "qty":1,"total_btu":40000}   // no "model" -> engine selects by priority
]
```

```bash
python scripts/select_ac.py fill-design --workbook out.xlsx --system split --design design.json
python scripts/select_ac.py select      --workbook out.xlsx --system split --design design.json
```

Passing `--design` to **`select`** is what activates the as-drawn path: lines carrying a `model`
are written straight into col U (with Q'ty, live spec formulas, Btu/m², and Diff% vs the printed
load) and reported with status **DRAWING**; lines without a `model` are searched normally. If a
drawn model isn't in `Data Spec AC`, it's still written and the Remark says so (specs show "-").
Phase is checked against the catalog and noted if it differs.

## Quantities across repeated/typical floors
Plans named for a range (e.g. "3-5", "6-7") are **typical floors** — the same layout repeats.
Decide with the engineer how to count:
- **One row per unique unit, Q'ty = units-on-the-plan × number-of-floors** (compact; the usual
  hotel/condo convention), or
- **One row per floor** (verbose, but keeps each physical unit traceable).
When unit numbers collide across floors or a number is reused on one plan (a drafting quirk),
keep both lines and flag it rather than silently merging.

## Reading the PDF
These plans are vector CAD at large sheet size; tag text often isn't in the extracted text layer.
Rasterise at ~2–3× and crop around each unit symbol to read the three-line tag reliably
(pymupdf `get_pixmap(matrix=Matrix(2.2,2.2))`, then crop). Capture the room-type labels and any
red-cloud substitution notes too.
