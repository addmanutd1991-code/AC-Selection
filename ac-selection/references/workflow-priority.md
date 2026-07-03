# Selection workflow — model-series priority & abbreviations

This encodes the engineer's own selection flowchart (work_flow_18_11_2025). The engine
follows it: detect system → detect FCU form factor (from the customer's abbreviation) →
pick the **default model series** that has a unit meeting the capacity/ESP/airflow/phase
rule, falling to the next series only if the default has no fitting size.

## 1. System type
Use the schedule header first ("VARIABLE REFRIGERANT FLOW" → VRV; "SPLIT TYPE" → Split).
If unclear, use the CDU column: in **VRV** one CDU pairs with **>1 FCU**; in Split it's 1:1.
(In `--system all` the engine infers per line: a CDU serving ≥2 indoor *units* → VRV.)

## 2. Form factor — abbreviations vary per customer; always check
Map the customer's `unit type` text/abbreviation to a canonical form factor:

| Canonical      | Words / abbreviations seen |
|----------------|----------------------------|
| `wall`         | Wall Mounted, WM, WMD |
| `cassette4`    | Cassette 4-Way, CC4, C4W, "cassette" with no way stated (default) |
| `cassette2`    | Cassette 2-Way, CC2, C2W |
| `cassette1`    | Cassette 1-Way, CC1, C1W |
| `suspend`      | Ceiling Suspended, Ceiling Mounted, CS, HED |
| `duct`         | Concealed Duct, Ceiling Duct, Ducted, COD, CODP |
| `floor`        | Floor Standing, FSD |
| `floor_duct`   | Floor Standing Duct |
| `ventilator`   | VAM, VKM, OAU, HRV, ERV, Ventilator |
| `ahu`          | AHU, Air Handling Unit |

## 3. Capacity / ESP / airflow rule (per type)
- **Wall / Ceiling / Cassette / Floor** → match **Entering air**, **Total/Sensible @27/19**,
  **Power supply**. The engineer states how far Total/Sensible may fall (or "match Total,
  ignore Sensible").
- **Duct / Standard AHU** → same as above **plus External Static Pressure** (catalog ESP ≥ required).
- **Ventilator (VAM/VKM/OAU/HRV/ERV)** → match **Air flow rate** + **External static** + Power
  supply (state how far airflow / ESP may fall). Capacity is not the driver.
Capacity basis is **Total @ 27°CDB / 19°CWB** (catalog col P). Default ambient 35°CDB/95°FDB
when unstated; default entering 27/19 (or 80/67 °F).

## 4. Inverter vs Non-Inverter (Split only)
If the schedule doesn't say, default **Inverter**, choosing top-to-bottom in Data Spec.
The engineer may force a tier ("Premium") or a specific series (e.g. FBA).

## 5. Default model-series priority (pick first series that fits, then next)

### VRV (always inverter)
- wall → `FXAQ`
- cassette 4-way → `FXFQ` > `FXFSQ` > `FXZQ` > `FXFTQ` > `FXFRQ` > `FXUQ`
- cassette 1-way (single flow) → `FXEQ`
- cassette 2-way (double flow) → `FXCQ`
- duct → `FXSQ` > `FXMQ` (high-Btu: `FXMQ··PVM` before `FXMQ··MVES`) > `FXDQ··SPV1` > `FXDQ··DV2S` (PDV2S/NDV2S) > `FXDQ··PDVTS`/`FXDQ··NDVTS` > `FXDSQ` (3D Duct) > `FXDBQ`
- ceiling suspend → `FXHQ`
- floor standing → `FXVQ`

- ventilator: Outdoor-air → `FXMQ··MFV1` · HRV → `VAM` · VKM → `VKM`


### Fresh-air / Outdoor-Air-Processing / Pre-cool (OAPU)
When a line is a **fresh-air, pre-cool, OAU/OAPU, or PFCU** unit — or its **entering air is near
the outdoor/ambient condition** (≈35 °C / 95 °F rather than 27 °C / 80 °F return air) — it
processes outside air, so select a Daikin **Outdoor Air Processing Unit**, not a normal duct FCU:
- `FXMQ××BFV2S` *(default)* — 80/140/200/250 (30,700 / 54,600 / 76,400 / 95,500 Btu/h; ~0.8 in.wg)
- then `FXMQ××MFV1` — 125/200/250 (47,800 / 76,400 / 95,500 Btu/h; 0.74–0.9 in.wg)
Selected to cover both the **fresh-air cooling load (Total)** and the **airflow (CFM)**; the high
external static is inherent to the series. Detected from words like OAU/OAPU/PFCU/Fresh Air/
Pre-cool/Outdoor Air/เติมอากาศ/อากาศภายนอก, or an entering-air temperature near ambient.

### Split (Inverter; default)
- wall → `FTKB` > `FTKQ` > `FTKF` > `FTKC` > `FTKM` > `FTKZ` > `FAVF` (FAVF = large wall, 30k/36k,
  reached only when the FTK* series have no fitting size; FAVF36 is single-phase only)
- cassette (4-way; split has no 2/1-way → uses 4-way + remark) → `FCFC` > `FCF` > `FCNQ` > `FCFV` > `FCRN`
- duct → `FBA` > `FBFC` > `FDBF` > `FDLF` > `FDR··QY2S` > `FDR··RNY2S`
- ceiling suspended → `FHFC` > `FHA` > `FHFQ` > `FHNQ`
- floor standing *(gates External static too)* → `FVGR··QV2S` > `FVGR··RNY2S` > `FVPR··QY2S` > `FVPR··RNY2S`
  (floor units start at ~79,000 Btu/h — large package units)


## 6. Entering-air ≠ default
When the customer's entering air isn't 27/19 (or 80/67 °F), the chosen model + numbers go
into the **FCU Import Sheet** template (see ADDITIONAL REQUIREMENT in the workflow):
area name, CDU name (or "split"), running no., FCU qty, entering air, outdoor/ambient
(default 35°CDB/95°FDB), Total & Sensible, FCU no., model (default series). This is a separate
re-selection template; the engine still records the chosen model + capacities so it can be
transcribed there.
