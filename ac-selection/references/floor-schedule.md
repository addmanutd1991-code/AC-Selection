# Floor-separated schedule — the band layout (แยกชั้น)

When a project spans several floors, the engineer wants the AC Table read as **one table,
separated by floor**, not with the floor repeated on every row. The AC Table sheets already ship
the structure for this: a title row (`VRV AIRCONDITIONERS SYSTEM`, row 14) and a pre-styled
floor band at **row 17** (`1st.FLOOR`, light-blue fill `FFC9F5FF`, red Arial-14 label in col D
spanning B–AU). This is the layout to reproduce for every floor.

## What the engine does (default ON)
`fill-design` reads the `floor` field on each design line and emits a **band row** whenever the
floor changes:

```
row 14   VRV AIRCONDITIONERS SYSTEM        (template title)
row 17   1st.FLOOR        <- band (reuses the template's row-17 strip)
18-23    FCU-1-xx data    (per-row FLOOR cell left blank; the band carries it)
row 24   2nd.FLOOR        <- band emitted inside the 18-70 block
25-31    FCU-2-xx data
row 32   3rd.FLOOR        <- band
33-40    FCU-3-xx data
```

Band rows clone row 17's fill/font/alignment/height, so all floors look identical. The first
floor reuses row 17 (above the data block); later floors get a band row inside the block.

Because a band row has **no `total_btu` and no model**, every downstream pass skips it cleanly:
- `select` — its `if not total_btu and not cfm: continue` guard skips bands, and the drawn-model
  `di` counter only advances on real data rows, so `--design` (forced models) stays aligned.
- `select_cdus` — the CDU combination block is written at fixed rows 18-20 in cols **BC+** (a
  different column band) and sums FCU index by **CDU No.** via SUMIF across the whole column, so
  it is independent of where the FCU rows land. `% COMBI`, CAP.REQ and the OUTDOOR section
  (rows 74+) all still resolve.
- costing and `export-bim` — skip rows with an empty MODEL cell.

Use `--no-floor-bands` to fall back to the legacy contiguous layout (floor written on every row).

## Keep the design JSON data-only
Never put band entries in the JSON. Bands are derived from the `floor` field. One object per
indoor line, in floor order, e.g.:

```json
[
 {"floor":"1st.FLOOR","unit_no":"FCU-1-01","cdu_no":"CDU-1-01","area_served":"LIVING AREA",
  "area_m2":42,"unit_type":"Concealed Duct Type","qty":1,"total_btu":38200,"model":"FXSQ100PAVS"},
 {"floor":"2nd.FLOOR","unit_no":"FCU-2-01","cdu_no":"CDU-2-01","area_served":"FAMILY ROOM",
  "area_m2":33,"unit_type":"Ceiling Cassette Type (4-Way)","qty":1,"total_btu":30700,"model":"FXFQ80AVS"}
]
```

## Consolidating repeated units
Collapse identical adjacent units that serve the **same zone** into one line with a `X TO Y`
`unit_no` and matching `qty` (e.g. `"unit_no":"FCU-1-06 TO 07","qty":2`). `total_btu` stays the
**per-unit** figure (the combination block multiplies by `qty`; `export-bim` expands the range
back to one row per physical tag). Units in **different rooms** keep their own lines even when the
model repeats (e.g. three `FXAQ32BVMS` walk-in-closet units that each have their own area/m²).

## Columns the floor schedule shows
The engineer's summary view of this table is the design block plus MODEL: `UNIT NO.` (D),
`CDU NO.` (E), `LOCATION SERVED / AREA` (F) + `( m² )` (G), `MODEL` (U), `TYPE` (the FCU type code
`CMDM` / `CC4W` / `WMED`, catalog col `AE`, offset 25 from the MODEL VLOOKUP), `Q'ty` (W). When a
single zone is served by two units (e.g. two ducted units over one LIVING AREA), **merge the F and
G cells** across those rows so the area/m² reads once, mirroring the designer's schedule.

## Type codes (catalog col AE)
`CMDM` = ceiling concealed duct (FXSQ) · `CC4W` = ceiling cassette 4-way (FXFQ) ·
`WMED` = wall mounted (FXAQ). These are the codes shown in the `TYPE` column; they come straight
from the catalog, so a live VLOOKUP on the MODEL cell keeps them correct if a model is changed.
