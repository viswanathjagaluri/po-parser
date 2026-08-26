# PO Text → Spreadsheet Parser

Turns a BHF-style vendor purchase order text file into a structured
spreadsheet matching `output_template_blank.xlsx`, with per-row quantity/cost
validation.

Optional take-home exercise (Software Engineer, Full Stack & Automation).
Approximate time spent: **~2 hours**.

## Running it

```bash
pip install -r requirements.txt
python parse_po.py sample_data/purchase_order_sample.txt \
    --template output_template_blank.xlsx \
    --output output/purchase_orders_output.xlsx
```

The committed output (`output/purchase_orders_output.xlsx`) was generated
with this exact command.

Run the tests:

```bash
pip install pytest
python -m pytest tests/ -v
```

## Approach

The PO is a fixed-layout text report, not a delimited format, so the parser
leans on the report's own structure rather than a generic tokenizer:

1. **Header fields** (`BUYER`, `SHIP TERMS`, `PO#`, `REF MASTER PO#`,
   `SHIP DATE`): these are laid out as several `LABEL: value` columns per
   line, separated by runs of 2+ spaces (e.g. line 2 is `SHIP TERMS: ...`,
   `PURCHASE ORDER`, `PO#: ...` side by side). I split each line on 2+
   spaces and keep only the segments that contain a colon — that
   incidentally skips the letterhead noise ("PURCHASE ORDER", the company
   name, the print date) without having to special-case it.
2. **`VENDOR`** is a single address block under a `VENDOR` / `------`
   header, read until the next blank line.
3. **`SHIP TO` / `BILL TO`** are printed as two side-by-side columns on the
   same lines. I find where `BILL TO` starts on its header line and use
   that character offset to split every line under it into a left and
   right half, rather than hardcoding a column number.
4. **Line items**: each item is one line of 11 fields (dept+SKU, vendor
   part #, description, retail, cost, ext cost, cartons, case pack, ext
   qty, cube, kilograms) followed by an indented line holding just the UPC.
   I split each item line on runs of 2+ spaces to get the fields — this is
   more robust than fixed character-column slicing here, because
   `DESCRIPTION` is left-aligned and free-length, so its column boundary
   moves depending on the value.

   **Gotcha found in the sample**: for two rows, `EXT COST` is a 6-digit
   number, and the PO's fixed-width layout only left a single space of
   padding before it instead of the usual two — e.g.
   `179.99   61.600 124801.600  1013` has `COST` and `EXT COST` joined by
   one space. A naive "split on 2+ spaces" merges those into one token. The
   parser detects this (a token that's really two numbers separated by one
   space) and splits it back apart — see `_split_item_fields` and the
   regression test for it in `tests/test_parse_po.py`.

## Validation

For every line item, the script recomputes:

- `EXT QTY = CTNS × CSPK`
- `EXT COST = COST × recomputed EXT QTY`

and compares both against what's printed on the PO. In this sample PO,
every row (and the `TOTALS:` line) is internally consistent — nothing to
flag. To prove the flagging logic actually fires, there's a unit test that
feeds `LineItem` a fabricated bad `EXT QTY`/`EXT COST` and asserts the
mismatch flags come back `True`, plus you can reproduce it end-to-end:

```bash
sed 's/6718.400    68     2      136/6718.400    68     2      999/' \
    sample_data/purchase_order_sample.txt > /tmp/bad_po.txt
python parse_po.py /tmp/bad_po.txt --output /tmp/bad_output.xlsx
```

That prints the mismatching SKU to the console, exits with status 1, and
fills the offending `EXT QTY` / `EXT Cost` cell in the output spreadsheet
with a highlight color — the spreadsheet's column structure has to match
the template exactly, so a mismatch column wasn't an option; a cell
highlight plus a console summary seemed like the least intrusive way to
"flag" a bad row without changing the schema.

## Assumptions

- **`FILENAME` and `Total Cost` columns**: the template has two columns the
  assessment's field list doesn't mention. I filled `FILENAME` with the
  source `.txt` filename (useful once you're processing more than one PO
  into the same sheet). For `Total Cost` I used the **recomputed** ext cost
  (`COST × recomputed EXT QTY`), while `EXT Cost` holds the value exactly as
  printed on the PO. That way the sheet always has one column that's a
  straight transcription of the source document and one that's the
  validated number, and you can diff them yourself for any row without
  needing to open the console log.
- **Contact info in address blocks**: `PHONE`/`FAX` lines under `VENDOR`
  and `SHIP TO` are dropped; the address fields hold only name/street/
  city-state-zip lines, joined with `; `.
- **One PO per run**: the script takes a single input file. Multiple POs
  would mean looping the same parse+append logic over a folder of `.txt`
  files into one workbook — the row-building code doesn't need to change,
  just the driver in `main()`.
- **Numbers as printed**: `Retail`/`Cost`/`Cube`/`Kilograms` are written to
  the sheet exactly as parsed (as floats), not reformatted or rounded.
- Only tested against the one sample PO provided. The header-field and
  address-block parsing (colon-delimited segments, a discovered column
  split) should generalize to other POs using this same layout, but I
  haven't seen a second example to confirm it.

## What I'd change with more time

- Handle multiple input files in one run (a `glob` over a folder, one
  workbook out) — the assessment gave one PO, so I kept the CLI
  single-file, but this is the first thing a real version would need.
- Reconcile against the PO's own `TOTALS:` line (sum of `EXT COST`, `CTNS`,
  `EXT QTY`, `KILOGRAMS` across items) as a second validation pass — I
  checked it manually while building this (it matches, `447455.12` /
  `3475` / `6950` / `119.18`) but the script doesn't assert it.
- Right now a malformed item line raises and stops the whole file; a
  batch job would want to log the bad row and keep going, and collect
  every failure into one report instead of stopping at the first.
- Real vendor POs won't all share this exact column layout — a production
  version would need either a per-vendor template registry or a more
  general table-extraction pass, plus a lot more sample documents to
  validate against.

## AI assistant use

Built with **Claude Code**, same as the Next.js exercise in this
submission. No hand-written `CLAUDE.md`/`AGENTS.md` in this folder — I
directed it conversationally: look at the sample PO and the template's
actual headers first (not just the written field list), work out the
header/address/line-item layout by inspecting exact character offsets and
whitespace, write the parser, then adversarially test it — which is how
the single-space-merged `COST`/`EXT COST` bug got caught before it could
silently corrupt two rows.
