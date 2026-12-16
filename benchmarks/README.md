# Benchmarks

Reproducible benchmarks for WolfXL Community. Every number shown in the
repository README charts comes from a committed raw results file in
`results/`, and the charts are regenerated from that file, never edited by hand.

Two harnesses:

- `benchmark_openpyxl_vs_wolfxl.py`: deep openpyxl comparison (writes, reads,
  modify-and-save, styled rows, multi-sheet, peak memory).
- `benchmark_python_excel_ecosystem.py`: cross-library comparison against
  other open-source Python Excel libraries, each measured only inside its
  supported scope.

## What is measured

`benchmark_openpyxl_vs_wolfxl.py` runs matched workloads through the public
APIs of both libraries in the same process environment:

- plain, mixed-type, wide, formula, and styled row writes
- multi-sheet workbook writes
- full and read-only value reads, formula-text reads
- modify-two-cells-and-save on an existing workbook
- large-file variants (200,000 rows by default)
- a separate peak-RSS pass for selected standard and large cases in fresh processes

Plain rows contain at most five values. The large pass requests eight columns
by default but populates five. The JSON reports both widths: `cols` and
`large_cols` are requested widths; `populated_plain_columns` and
`large_populated_plain_columns` describe the fixtures. Plain-case units based
on requested widths are not counts of populated cells.

Standard timings discard one warmup per case and engine. Large cases use
`--large-rounds` (default one) without a warmup. The RSS pass runs each case
and engine once without a warmup. The harness sets no timeouts and does not
clear the OS page cache. A run without a warmup is not a cold-cache test.

## Reproduce

From the repository root in Bash or Zsh, start with a clean checkout, no
existing `.venv`, Python 3.11 or newer, and Rust. Build the current checkout
in release mode with a new Cargo target directory:

```bash
python3 -m venv .venv
. .venv/bin/activate
python3 -m pip install maturin==1.14.1 openpyxl==3.1.5 defusedxml
CARGO_TARGET_DIR="$PWD/.venv/bench-target" maturin develop --release --locked
python3 benchmarks/benchmark_openpyxl_vs_wolfxl.py \
    --build-mode release --build-reuse fresh \
    --rounds 5 \
    --output-dir /tmp/wolfxl-bench-results \
    --prefix my-run
```

The JSON records the checkout commit and dirty state, package versions,
workload settings, and SHA-256, size and modification time for both the
harness and the imported WolfXL native extension. The checkout commit alone
does not identify an installed binary. Build mode and reuse are declarations
(default `unknown`), not detected properties. Use `--build-reuse reused`
when rerunning without a fresh build. Keep the build command and any external
timeout with the results.

Useful options: `--case <name>[,<name>...]` runs a subset, `--no-large` skips
the 200,000-row workloads, `--no-memory` skips the peak-RSS pass. Run with
`--help` for the full list.

## Ecosystem comparison

`benchmark_python_excel_ecosystem.py` compares, in one environment:

| Library | Scope |
|---|---|
| wolfxl | full read/write |
| openpyxl | full read/write (baseline) |
| XlsxWriter | write-only |
| PyExcelerate | write-only |
| pylightxl | pure-Python read/write |
| pandas | DataFrame I/O (openpyxl write engine, openpyxl and calamine read engines) |
| Polars | DataFrame I/O (wraps XlsxWriter for writes, fastexcel for reads) |
| DuckDB | SQL engine (excel extension: COPY xlsx / read_xlsx to Arrow) |
| Tablib | Dataset wrapper (openpyxl xlsx backend) |
| pyexcel | wrapper (openpyxl backend via pyexcel-xlsx) |
| python-calamine | read-only, returns Python values |
| fastexcel | read-only, returns Arrow tables |
| xlsx2csv | read-only, transcodes to CSV text |

Inclusion bar: xlsx-capable, no external application required, and broad real
adoption (roughly one million PyPI downloads per month). Excluded for scope:
xlrd/xlwt (.xls only), pyxlsb (.xlsb only), xlwings (drives a running Excel
installation), and commercial SDKs.

Excluded pending adoption: excelize-py (the Python binding of Go's Excelize;
pre-1.0 and far below the download bar as of this run).

To steelman the baselines, three mode variants are measured on the large
plain write and the memory pass only: openpyxl in write_only mode, XlsxWriter
in constant_memory mode, and pandas with the xlsxwriter engine. They exist
because mode choice matters on exactly that workload; adding them to every
chart would only duplicate bars.

Cases: large plain write, mixed-type write, unique-strings write
(shared-strings stress), large value read, multi-sheet cached-formula read,
and a peak-RSS pass for the large plain cases. Write-only libraries appear
only in write cases and read-only libraries only in read cases. pandas,
Polars, and DuckDB are timed from a prebuilt DataFrame (DuckDB reads a
registered DataFrame view) and Tablib from a prebuilt Dataset, so their write
numbers include frame-to-worksheet conversion but not frame construction.
The large value-read fixture is written by openpyxl. pylightxl has no datetime
support and is excluded from the mixed-type write case.

The formula-read fixture is written by XlsxWriter: four sheets of 50,000 rows
and eight columns each, with numeric and string cached results in five formula
columns. All readers load every sheet. Each timed round includes a cell count
and a sum of the final numeric formula column. Arrow/DataFrame engines use
column reductions; row readers sum in Python. This is cached-value reading,
not formula evaluation or full value/type parity validation. Use
`--formula-sheets` and `--formula-rows` to change this workload.

Every run (including the discarded warmup) must finish one round within
`--round-budget` seconds (default 240). An engine that exceeds the budget is
recorded as DNF in the raw results and listed in the chart footnotes instead
of being silently dropped.

Reuse the source build above and install the additional comparison libraries:

```bash
.venv/bin/pip install xlsxwriter pyexcelerate \
    python-calamine fastexcel pyarrow pylightxl pandas polars duckdb \
    tablib pyexcel pyexcel-xlsx xlsx2csv
.venv/bin/python benchmarks/benchmark_python_excel_ecosystem.py \
    --rounds 5 --output-dir /tmp/ecosystem-results --prefix my-run
```

## Current measured results

- [2026-10-29 plain and multi-sheet formula reads, WolfXL 2.0.26](results/2026-10-29-ecosystem-formulas-wolfxl-2.0.26-linux-epyc.md)
  ([raw JSON](results/2026-10-29-ecosystem-formulas-wolfxl-2.0.26-linux-epyc.json)):
  the same cases, pins, and fixture shapes as the 2.0.25 run below, with five
  measured rounds after one warmup. No write or memory measurements.
- [Same-node WolfXL 2.0.25 control](results/2026-10-29-ecosystem-formulas-wolfxl-2.0.25-control-linux-epyc.md)
  ([raw JSON](results/2026-10-29-ecosystem-formulas-wolfxl-2.0.25-control-linux-epyc.json)):
  the same two read cases, restricted to WolfXL, on the 2.0.26 machine.
- [2026-10-29 plain and multi-sheet formula reads, WolfXL 2.0.25](results/2026-10-29-ecosystem-formulas-linux-epyc.md)
  ([raw JSON](results/2026-10-29-ecosystem-formulas-linux-epyc.json)): WolfXL
  2.0.25 with the October 27 competitor pins, including fastexcel 0.20.2,
  on a different VM of the same type.
- [2026-10-27 ecosystem comparison](results/2026-10-27-ecosystem-full-linux-epyc.md)
  ([raw JSON](results/2026-10-27-ecosystem-full-linux-epyc.json)): WolfXL
  2.0.21 and the same direct competitor pins and engine set as the
  [2026-08-18 run](results/2026-08-18-ecosystem-full-linux-epyc.json).
- [Same-node WolfXL 2.0.1 control](results/2026-10-27-ecosystem-wolfxl-2.0.1-control-linux-epyc.md)
  ([raw JSON](results/2026-10-27-ecosystem-wolfxl-2.0.1-control-linux-epyc.json)):
  the same ecosystem cases, restricted to WolfXL, on the rerun machine.
- [WolfXL 2.0.21 modify-and-save comparison](results/2026-10-27-community-2.0.21-modify-linux-epyc.md)
  ([raw JSON](results/2026-10-27-community-2.0.21-modify-linux-epyc.json)):
  the existing deep harness, with five measured rounds for both sizes.
  Use its `modify_save` phase for operation claims; total time also includes
  copying the fixture and reopening the result with openpyxl for verification.

The October 27 ecosystem rerun uses the default 240-second per-round budget,
not the August run's 43,200-second budget. Every original engine is included;
cases that exceed the new limit are recorded as DNF rather than substituted
with older measurements. Ecosystem timings are warmed measurements after one
discarded round, not cold-start latency. In runs with a peak-RSS pass, memory
is measured once per engine in a fresh process and includes the harness's input
data. Hardware, package identities, commands, timeouts, and cache conditions
are recorded alongside the raw samples. Historical charts are unchanged.

## Regenerate the charts

```bash
python benchmarks/render_charts.py \
    benchmarks/results/2026-08-18-community-2.0.1-vs-openpyxl-3.1.5.json \
    assets/benchmarks
python benchmarks/render_ecosystem_charts.py \
    benchmarks/results/2026-08-19-ecosystem-full-linux-epyc-merged.json \
    assets/benchmarks
```

Both renderers are deterministic and stdlib-only: the same input JSON always
produces byte-identical SVGs.

## Incremental runs

Engines are measured in isolation, so a new engine or variant does not
require rerunning the whole suite. On the *same machine, Python, and pinned
library versions* as the committed run:

```bash
.venv/bin/python benchmarks/benchmark_python_excel_ecosystem.py \
    --rounds 5 --engines new_engine --output-dir /tmp/results --prefix incr
python benchmarks/merge_ecosystem_results.py \
    benchmarks/results/<base>.json /tmp/results/incr.json \
    benchmarks/results/<merged>.json
```

`merge_ecosystem_results.py` refuses to merge unless CPU, machine, platform,
Python, round count, round budget, and every shared library version match
exactly, and it records each increment's source and timestamp in the merged
metadata. If the environment changed, rerun the full suite instead; with
pylightxl's numbers already on record, a full rerun without it takes well
under an hour.

## Reading the results honestly

- Speedups vary by workload. Large streaming reads and writes are where the
  Rust backend helps most; small workbooks see smaller wins.
- The styled-rows case compares `ws.write_styled_rows()` against per-cell
  styling in openpyxl, which is an API-shape difference as well as an engine
  difference. The plain write cases use the same `append()`/row-iteration
  shapes in both libraries.
- On small workloads, peak memory is roughly equal between the two libraries;
  the memory chart shows the large-file cases where they diverge.
- In the ecosystem read case, the Arrow-native engines (fastexcel, Polars,
  DuckDB) avoid materializing Python cell objects; wolfxl and python-calamine
  return Python cell values, and only wolfxl, openpyxl, pylightxl, Tablib, and
  pyexcel can also write.
- In both runs, DuckDB's excel extension wins the small mixed-type write
  outright. It is timed from a registered DataFrame, so DataFrame-construction
  cost is excluded from its number.
- pylightxl's writer scales quadratically with cell count. In the August run,
  the 12-hour budget allowed every round to finish (241 s plain, 1,438 s
  unique strings), and the chart axis was clipped at the second-slowest engine
  so the remaining bars stayed readable. The printed value is always the
  true measurement; the October rerun applies the shorter budget above.
- PyExcelerate, Tablib, and pyexcel serialize floats with fewer significant
  digits than the other writers (a value like `8/7` does not round-trip
  bit-exactly), so their write numbers come with a precision tradeoff.
- Engines that exceed the per-round budget are recorded as DNF, not omitted.
- Numbers are from the pinned versions, hardware, and OS recorded in the
  results JSON. Different machines will produce different absolute times.

## Bounded reader admission

`reader_limits.py` runs each workbook in a fresh Linux interpreter with GNU
`/usr/bin/time`, a 5-second timeout and a 2 GiB address-space ceiling. It records
peak RSS in bytes, wall seconds, fixture SHA-256, normalized per-sheet value
hashes and errors. String normalization hashes each Python string identity
once so repeated shared strings do not dominate the measurement.

Use the `.xlsx` files from Apache POI's `test-data/spreadsheet` directory at
revision `6327f056ba3cfdae326a0261a236460592b80f5c` in a `corpus` directory.
That revision has 352 XLSX files and no `zip-bomb.xlsx`. Generate the substitute
1 GiB high-ratio part and 200,002-member ZIP; do not commit binaries.
Generation reuses the pytest helpers, so it also requires `pytest`:

```bash
python benchmarks/reader_limits.py --corpus-dir corpus --generate-cases
python benchmarks/reader_limits.py --corpus-dir corpus \
    --source HEAD --output reader-fixtures.json
python benchmarks/reader_limits.py --corpus-dir corpus --corpus \
    --source HEAD --output reader-corpus.json
```

Run the same committed harness in an isolated environment with `wolfxl==2.0.35`
for the released baseline (`--source pypi-wolfxl-2.0.35`). Install the current
checkout with `maturin develop --release` for the candidate. Keep the exact
source SHA, build configuration, Python version, native-library hash, fixture
hashes, iteration count and cache state with the raw results. One resource
sample is a bounded-load observation, not a throughput or speedup benchmark.

The [2026-10-31 manifest](results/2026-10-31-reader-limits/manifest.json)
links raw measurement summaries, all fixture hashes, the corpus comparison
and the separately labeled verification results. Summary files omit normalized
row arrays but retain row counts and value hashes; the harness emits all rows.

## Large path-backed inputs

`large_path_reads.py` generates ordinary approximately 50 MB and 250 MB XLSX
packages, with two unique inline-string and two numeric columns. The larger
workbook is split across three worksheets. Every part and worksheet stays
within the default admission budgets and Excel's row limit. No opaque padding
or adversarial compression is used; generated binaries are not committed.

For Bash/Zsh on Linux with Python 3.11 or later, from the repository root with
an installed release-mode extension:

```bash
python benchmarks/large_path_reads.py generate large-inputs
python benchmarks/large_path_reads.py measure large-inputs \
    --python .venv/bin/python --label candidate \
    --source "$(git rev-parse HEAD)" \
    --build-reuse "describe the actual release rebuild or cache reuse" \
    --output large-path-candidate.json
```

Repeat the measurement with separately installed baseline interpreters against
the same generated files. Each of three cases uses a fresh interpreter: both
sizes with `read_only=True`, then the smaller size with `read_only=False`.
Every sheet is consumed with `iter_rows(values_only=True)`, hashing every value.
The latter case measures the default non-read-only API, not forced Cell-object
hydration; the library may automatically stream large worksheets in that mode.

The harness records GNU time peak RSS, total process wall time, load/iteration
time, value and input hashes, native binary hash/mtime, source identity and
build-reuse description. Each case has a 600-second timeout and an 8 GiB address
space ceiling. There is one measured iteration and no warmup. OS page-cache
state is unspecified, including warming from generation or earlier cases;
these resource observations are not a cold-cache or speedup claim.

### 2026-10-31 observations

The [large-path evidence manifest](results/2026-10-31-reader-limits/large-path-manifest.json)
records exact input, harness, source and native-binary hashes, build reuse and
raw JSON artifacts. Compressed sizes are 49,959,975 and 249,818,535 bytes.
The same inputs were reused for all four implementations on Linux x86_64,
Python 3.12.14, Ryzen 9 9950X3D, one fresh interpreter per case and no warmup:

| Input / API | Released 2.0.35 RSS bytes / wall s | Main `04804b02` | Before fix `6be833b3` | Candidate `a506450b` |
| --- | ---: | ---: | ---: | ---: |
| 50 MB / read-only | 31,322,112 / 0.729600 | 33,705,984 / 0.748063 | 81,539,072 / 0.819356 | 39,915,520 / 1.262267 |
| 250 MB / read-only | 31,907,840 / 2.688875 | 32,124,928 / 3.174253 | 281,153,536 / 4.831362 | 40,267,776 / 3.583958 |
| 50 MB / non-read-only | 31,559,680 / 1.747720 | 30,662,656 / 0.788696 | 82,137,088 / 0.953748 | 40,087,552 / 1.387580 |

All row, cell and value hashes match. The candidate passes the conservative
RSS gate against both released and main: added RSS is below
`max(10% of compressed file size, 32 MiB)` for each case. The allowance is
33,554,432 bytes here; observed candidate increases over those two baselines
range from 6,209,536 to 9,424,896 bytes. This is one non-isolated observation,
not a cold-cache, speedup or statistically established timing comparison.
The non-read-only case uses the default auto-streaming behavior, not forced
Cell-object hydration. Windows uses bounded bytes and was not measured.
The candidate's observed wall time is higher than main in all three samples
and higher than released 2.0.35 in both read-only samples; no statistical timing
conclusion is drawn.
