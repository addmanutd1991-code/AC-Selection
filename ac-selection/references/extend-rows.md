# Extending the AC Table beyond the template rows (schedules > ~53 units)

The styled data block is **rows 18–71** (the summary `SUM`s below it span to 72/73), so the
template fits ~53 data lines (fewer when floor-band rows are used — each band consumes a row).
`fill-design` refuses (exit 1) when the schedule doesn't fit; extend the block **first**, then
re-run `fill-design`/`select`.

For a larger schedule, **clone a formula row — do not insert blank rows and leave them empty,
and do not fall back to static values**:

1. Snapshot the template **data row 18** (every cell's `ArrayFormula.text` / formula string /
   static value, plus its style) and the **band row 17**.
2. `insert_rows()` to open space, then **re-stamp every new data row `r` from row 18**: for an
   `ArrayFormula` cell write `ArrayFormula(ref=f"{col}{r}",
   text=Translator(text, origin=f"{col}18").translate_formula(f"{col}{r}"))`; translate plain
   formula strings the same way; copy static inputs (`J=27`, `K=19`, …) and the cell **style**.
3. **Widen the absolute combination ranges first.** Cells like `BO` (`SUMIF($E$18:$E$70,…)`) and
   `BT` (`…$D$18:$D$73…$V$18:$V$73…`) hard-code the data-block **end** (70/71/72/73). `Translator`
   leaves absolute refs unchanged, so **replace the end row with the new LAST data row in the text
   before translating**.
4. **Fix the summary formulas** below the block (`TOTAL =SUM(V18:V72)`, `=SUM($BJ$18:$BJ$71)`,
   `=SUM(BT17:BT71)`, `=SUM(BV18:BV73)`): they move down on insert but still point at the old end —
   widen their range ends to the new last data row. ⚠️ A `\b`-anchored regex will **not** match the
   row number inside a cell ref like `V72` (a letter precedes the digit); match with a lookbehind,
   e.g. `(?<=[A-Z$])(7[0-3])(?![0-9])`.
5. **Band rows carry no model/formula** — stamp them from row 17 (style + floor label in col D
   only, all other cells cleared); `select`, CDU sizing, costing and BIM skip them automatically.
6. **Widen the summary / Costing cross-sheet ranges too — or the BOM under-counts.** The Costing
   sheet builds the BOM with `SORT`/`UNIQUE`/`FILTER` + `SUMIF` that read **fixed** ranges into the
   AC Table (e.g. `' AC Table ( Split )'!$BW$18:$BX$71`, `$U$18:$U$71`, `$BY$18:$BY$71`,
   `$V$18:$V$71`). These do **not** follow the extension, so the summary page silently counts only
   the first ~53 units. After extending, scan **every sheet** (Costing + `Design Estimate`) for
   cross-sheet ranges into the AC table and widen their end row (70/71/72/73) to the new last data
   row.
7. **Patch the engine's row window**: update `FIRST_DATA_ROW, LAST_DATA_ROW = 18, 70` at the top
   of `scripts/select_ac.py` to the new last data row, or `select`/`qc`/costing will still stop at
   row 70.
8. **Verify**: recalc headless (`soffice --headless --calc --convert-to xlsx`) and read back with
   `openpyxl data_only=True` — the MODEL→spec lookups (Y, Z, AP, BA…) must resolve and the **TOTAL
   count must equal the unit count**. A wrong TOTAL means a summary range wasn't widened. Then run
   `select_ac.py qc` as usual.

## Excel-365 / LibreOffice / openpyxl caveats

- The Costing page uses Excel-365 dynamic-array functions (`SORT`/`UNIQUE`/`FILTER`), so it
  renders **blank in LibreOffice** — don't mistake that for an error. Verify the `SUMIF` totals by
  aggregating the AC-table `BW`/`BY` (model/qty) columns directly, and confirm the category helper
  `BX` equals the Costing `$AC$8` filter value so the `FILTER` spills.
- **openpyxl corrupts the spilling model list on save.** The Costing template's `MODEL` cells
  hold a *spilling* `SORT(UNIQUE(FILTER(…)))`; openpyxl does not preserve spill metadata, so after
  any round-trip Excel shows **only the first model**. That is why the engine's `write_costing`
  writes MODEL (C), DESCRIPTION (K) and Q'TY (Q) as **static values** — never "restore" the
  dynamic-array formulas there, and re-run `select` (or its costing step) after any model change
  so the static BOM follows.
