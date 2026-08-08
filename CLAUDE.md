# compbot/python

See [README.md](./README.md) for the full picture. Quick pointers:

- **Manual runs** (both `cli.py build` and `python3 builder.py` paths,
  and when to use which): README → *Manual runs*.
- **`cli.py` ↔ Go contract** (functions, exceptions, exit codes, stdout
  JSON shape): README → *The contract `cli.py` requires from `builder.py`*
  and *CLI surface*. Do not edit `cli.py` without coordinating with the
  Go side in `core/cases/compbot/`.
- **File ownership** (what's safe to iterate on freely vs. what's a
  contract): README → *Ownership*.
- **Render semantics** (what's hard-coded vs. formula-driven, logo
  aspect ratio handling): README → *What's hard-coded vs. derived* and
  *Logo aspect ratio*.
- **CPP Inputs tab** (classification logic, grid structure, how GRP
  formulas reference it): README → *CPP Inputs tab* and *GRP calculation*.

## Things to remember when editing here

- The "current week" the **Week of …** tab surfaces is derived from
  today's date in `America/New_York`, snapping to the Tuesday on or
  before now (media weeks run Tuesday → Monday). Manual `__main__` runs
  can override via `CURRENT_WEEK_DATE`. Do not compare date strings
  lexicographically — `'August' < 'July' < 'May'` and the report range
  collapses silently. Always go through `_parse_week`.
- Weekly spend cells are the source-of-truth and stay as raw values.
  Weekly GRP cells (Broadcast only) are live formulas referencing the
  CPP Inputs tab — do not overwrite them with raw values.
  Row totals (cols E/F) are `=SUM(...)` formulas so manual edits propagate.
  Subtotal/total formulas reference the formula cells below them, which
  Excel and Sheets evaluate transitively without issue.
- `header_utils.apply_header` must be called **last**, immediately before
  `wb.save()` — it clears prior fills, merges, and images in rows 1–2.
- `build_main_tab` returns `main_tab_row_index` — a dict mapping
  `("mkt_subtotal", candidate, market, type)` and `("cand_total", candidate)`
  to their Excel row numbers. Pass this into `build_summary_tab` so the
  Market Summary and Week of tabs emit cross-sheet GRP formulas rather
  than hardcoded values.
- CPP tab layout constants (`T1_DATA_START`, `GRID_DATA_START`, etc.) are
  pre-computed in `build()` before the workbook is created, then passed
  as `cpp_info` into `build_main_tab`. This avoids a double-build and the
  stale merged-cell state that would cause.
- Committee classification uses `" for "` (case-insensitive) as the
  Candidate signal. Staff can override via the Table 1 dropdown in the
  CPP Inputs tab; the GRP formulas respond immediately without re-running.
- The slackbots Docker image deploys these files at
  `/applications/python/compbot/`. The Go side resolves the interpreter
  via `COMPBOT_PYTHON_BIN` and the CLI path via `COMPBOT_PYTHON_CLI`.
- `--subtitle` has been removed from the CLI and `build()` signature.
  Coordinate with the Go side before deploying to ensure the binary no
  longer passes that flag.
