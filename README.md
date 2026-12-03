# table-compare — local Beyond Compare "Table Compare" for Excel/CSV

<!--
> **License:** free to use for any purpose; source is visible for
> transparency but may not be copied, rehosted, or rebranded — see
> [`LICENSE`](LICENSE).
-->
<!-- former license note — no longer in effect; the project is public -->

Replicates the parts of Beyond Compare you use for `.xlsx` / `.csv`
comparison — two ways to run it:

## Option A — `compare.html` (browser UI, no setup)

Double-click `compare.html` (or drag it into a browser tab) — or open the
hosted copy: <https://rjarupula1729.github.io/table-compare/>.
100% client-side, zero dependencies — **your files never leave your machine**
(safe for OneDrive / company data). Supports `.xlsx`, `.xlsm`, `.csv`, `.tsv`.
Sheets and CSVs are **streamed while parsing**, so files with hundreds of
thousands of rows (sheet XML or CSV larger than JS's ~512M-char string
limit) load fine — tested to ~7M rows. The practical limit is how many
parsed rows fit in browser memory. Parsing, comparing, and group-by all
run in a **background Web Worker** (embedded in the page, still one file),
with live progress shown — the UI never freezes on huge files. Parsed
tables stay inside the worker; the UI only receives a small preview slice,
so even million-row files don't pay a serialization cost on every compare.

**Works fully offline.** A downloaded `compare.html` runs with zero
network — it's a single self-contained file. The hosted copy also caches
itself after the first visit (service worker), so the site and its
"install to home screen / dock" option keep working without a connection.

### Quick start

1. Drop your **LEFT** and **RIGHT** files onto the two panels — or just
   **one file** to preview its raw data and run group-by validation on it.
2. With two files, the tool **auto-detects the key column(s)** that
   uniquely identify matching records and runs the comparison
   immediately — no buttons needed.
3. Scroll to the bottom: records are aligned and sorted by key, differences
   highlighted.

Everything is live: change any option, column mapping, or key and the
comparison re-runs by itself.

### The panels, top to bottom

**Options bar**

- *Sheet L / Sheet R* — pick which sheet to compare **per file** (sheets
  can have different names on each side), or leave `All / auto` to pair
  every sheet by name.
- *Numeric / Date tolerance* — differences within tolerance count as
  unimportant (blue), never red.
- *ignore case / ignore whitespace* — same idea for text cells.
- *no header row* — treat the first row as data (applies once, safely).
- *flexible keys* — match key values forgiving representation: text like
  `2,040,981` equals the number `2040981`, leading/trailing spaces are
  ignored, and case/whitespace follow the options above. Without it, keys
  match by exact string (a cell ` 2,040,981` vs `2040981` would surface as
  left-only + right-only).
- *Find* — type a key value and press Enter to jump the record inspector
  and preview straight to that record.
- Options (tolerances, ignore-case) **and your column mappings**
  (key / unimp / remaps per file pair) are remembered in your browser
  via `localStorage` — nothing is sent anywhere.
- *Export diff CSV* — the full machine-readable diff, every row.
- *Export diff Excel* — the same diff as a colored `.xlsx` (orange =
  left-only, green = right-only, red/blue severity).
- *Export diff HTML* — the compare view as a self-contained colored
  webpage (same aligned tables and colors as on screen, every row).
- *Reset* — start over.

**Columns strip** (horizontal cards, scroll left→right)

- Each card pairs a LEFT column with its matched RIGHT column;
  use the dropdowns to remap columns whose headers differ.
- **key** — tick one or *more* columns; together they form the composite
  key that matches records across the files. Cards marked `auto` were
  detected automatically — untick/change freely, your choice wins.
- **unimp** — hides the column from both files entirely and excludes it
  from comparison (removes noise columns).
- A column sample is shown under each dropdown so you can see the data
  you're mapping.

**Data preview**

- LEFT and RIGHT file previews, side by side, with source row numbers.
- **Click any column header to toggle it as a key** — the easiest way to
  pick keys while looking at real values.
- Scrolling is synchronized: vertical keeps records level, horizontal
  keeps the same field aligned on both sides.
- After the compare runs, this same panel shows the aligned result
  (first 500 rows) — click any row to inspect that record below.

**Compare results**

- **match %** — headline score: matched rows / total aligned rows.
- If the key columns aren't unique, a **⚠ key not unique** warning shows
  per sheet — duplicate keys silently mis-pair otherwise (first match wins).
- Stats: same / different / left-only / right-only rows, important vs
  unimportant cells, per sheet.
- Filter buttons: **All / Differences / Same**.
- The bottom section is a **record inspector**: one record at a time,
  top row = left file's record, bottom row = right file's, sharing one
  union header so fields line up column-for-column. Navigate with
  `◀ prev` / `next ▶` / `go to`, or click a row in the preview.
  Columns only present in one file appear once, blank on the other side.

**Group-by summary**

- Pivot-style reconciliation: pick **Sheets** (multiple — their rows are
  combined), **Group by** columns (multiple — composite groups), and
  **Sum** columns (auto-detected numerics).
- **Column mappings carry over**: a pair you remapped in the Columns strip
  sums as one `Σ L | Σ R | Δ` column even when the two headers differ —
  shown as `left name ⇄ right name`. Explicitly unmapped columns stay
  one-sided.
- Works with **one file or two**: a single loaded file gives a one-sided
  summary (row counts + sums per group) — handy for validating raw data
  on its own. With two files the groups show both sides plus `Δ`.
- **Group-by order is yours**: click the *Group by* chips in the order you
  want to group — numbered badges show the hierarchy (`1` = outermost
  group). Untick and re-tick a chip to move it to the end.
- Every group shows `Σ field L | Σ field R | Δ` plus row counts and a
  TOTAL row. **Δ: red = mismatch** (the group key cell flags red too),
  **green = reconciled**. Tiny float noise on huge sums is ignored
  (~1e-9 of the magnitude), plus your numeric tolerance applies.
- **Download Excel** exports the summary as `.xlsx` with the same
  red/green coloring, one column per group-by field (great for sharing or
  auditing). **Download CSV** exports the same rows as plain text.
  **Download HTML** exports the colored table as a webpage.
  All run fully in the browser — no libraries, works offline.

### Colors

| Color | Meaning |
|---|---|
| Red cell | important difference |
| Blue cell | unimportant difference (within tolerance / case / whitespace) |
| Red row wash + bold row number | the record doesn't match |
| Yellow column | key column(s) — the values that paired the records |
| Orange row | exists only in LEFT |
| Green row | exists only in RIGHT |
| Tinted column header + count | that column contains differences |

## Option B — `table_compare.py` (terminal / scripts)

### Setup (once)

```bash
cd ~/Library/CloudStorage/OneDrive-Pepsico/Documents/table-compare
python3 -m venv .venv          # already done
.venv/bin/pip install openpyxl # already done
```

### Usage

```bash
.venv/bin/python table_compare.py LEFT.xlsx RIGHT.xlsx --key Date,Product
.venv/bin/python table_compare.py LEFT.csv RIGHT.xlsx --key id \
    --numeric-tolerance 0.001 --ignore-case \
    --report diff.html --csv-diff diff.csv
```

## How it maps to Beyond Compare

| BC concept | This tool |
|---|---|
| File format conversion (Excel → text) | openpyxl reads each sheet; dates/numbers kept as typed values |
| Delimited parse, text qualifier, first-line header detect | CSV sniffer + header heuristic (`--no-header` to force data) |
| Sheets aligned by name | matched by sheet name; unmatched sheets reported |
| Columns "align by left name" | columns matched by header name (remappable in the UI) |
| Key columns for row alignment | `--key ColA,ColB` / key checkboxes & header clicks in the UI |
| Standard/Myers row alignment (no keys) | difflib LCS alignment |
| Numeric tolerance | `--numeric-tolerance N` / Numeric tolerance field |
| Date tolerance | `--date-tolerance-days N` / Date tolerance field |
| Case / whitespace unimportant | `--ignore-case` / `--ignore-whitespace` / checkboxes |
| Column marked unimportant | `--unimportant-cols` / `unimp` checkbox (hides the column) |
| Sort rows before alignment | automatic whenever keys are set |
| BC red/blue/orange/teal colors | same palette in UI and `--report diff.html` |
| Report output | console summary, `--csv-diff` (machine-readable), `--report` (HTML) |

## Output (Python tool)

- **Console** — per-sheet counts: same rows, rows with differences
  (important vs unimportant cells), left-only/right-only rows and columns.
- **`--csv-diff diff.csv`** — one line per difference:
  `sheet,left_row,right_row,row_status,column,left_value,right_value,severity`
- **`--report diff.html`** — BC-style colored grid: red = important cell
  diff, blue = unimportant diff, orange = left-only row, green =
  right-only row. Only differing rows are shown.

## Example

```bash
.venv/bin/python table_compare.py \
  ~/Downloads/KSA_Digital_merged_data_snacks.xlsx \
  ~/Library/CloudStorage/OneDrive-Pepsico/Desktop/KSA_Data/Output/KSA_Digital_snacks_data.xlsx \
  --key Date,Product --report ksa_diff.html
```

(Small synthetic fixtures — `test_left.xlsx`, `test_right.xlsx`, etc. —
are handy for a quick sanity check; they are kept locally, not in the repo.)

## Repo layout

- `compare.html` — **the single source of truth** and the portable
  self-contained app (one file, double-click, works fully offline).
- `index.html` + `engine.js` + `app.js` — the **split build** served by
  GitHub Pages at the root URL; `view-source` shows only markup there and
  the two JS files are **minified** (terser). Regenerated from
  `compare.html` — never edit directly:

  ```bash
  python3 build.py     # run after editing compare.html (uses npx/terser)
  ```

  `build.py` also writes `.build-hash` (sha256 of `compare.html`); the
  test suite fails if the generated files drift from it.

- `sw.js` + `manifest.webmanifest` + `icon.svg` — offline caching /
  install-to-home-screen for the hosted copy.
- `test/engine.test.js` + `.github/workflows/test.yml` — CI tests,
  including a check that the split files are in sync (fails if `build.py`
  wasn't run after an edit).

## Tests

`test/engine.test.js` runs the shipped `engine.js` through the worker
message protocol — CSV + xlsx parsing, compare stats, duplicate-key
detection, severities, group-by sums, and the stored-table id commands.
Runs in Node ≥20, no dependencies:

```bash
node test/engine.test.js
```

A GitHub Action (`.github/workflows/test.yml`) runs it on every push.
