# compbot/python

The Python pipeline behind compbot's xlsx report rendering. The slackbots
Go binary shells out to `cli.py`; everything else here is colleague-owned
logic.

## Ownership

| File                | Owner     | What it is                                                          |
| ------------------- | --------- | ------------------------------------------------------------------- |
| `cli.py`            | Go side   | Stable CLI surface. Flags + JSON shape + exit codes are a contract. |
| `builder.py`        | Colleague | Reads AdImpact xlsx, renders the branded report. Iterate freely.    |
| `header_utils.py`   | Colleague | Brand header (logo + title).                                        |
| `gps_logo_dark.png` | Colleague | Logo asset baked into row 1 of every sheet.                         |
| `requirements.txt`  | Both      | Pinned versions. Bump together with what colleague is running.      |

**Do not edit `cli.py`** unless coordinating with the slackbots binary —
the Go side depends on its flag names, JSON output shape, and exit codes.

## The contract `cli.py` requires from `builder.py`

Two functions, importable from `builder`:

```python
def peek_current_week(input_path: str) -> str:
    """Return the rightmost populated row-1 date string verbatim."""

def build(input_path: str, output_path: str) -> str:
    """Render the xlsx at output_path. Return the derived current-week string."""
```

Plus two exception types both functions can raise:

```python
class InvalidSourceError(Exception): ...  # → exit 10 → Go ErrInvalidSourceFile
class NoCurrentWeekError(Exception): ...  # → exit 11 → Go ErrNoCurrentWeek
```

These signatures and exceptions are the only surface area Go cares about.
Rewrite the bodies however you want.

## Running locally

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt

# Peek the current week
python3 cli.py peek --input /path/to/source.xlsx

# Render the full report
python3 cli.py build \
    --input  /path/to/source.xlsx \
    --output /tmp/out.xlsx
```

## CLI surface

```
peek  --input <path> [--recorded <prior-week-string>]
    stdout: {"current_week": "<str>"}
            {"current_week": "<str>", "stale": <bool>}   # with --recorded

build --input <path> --output <path>
    stdout: {"current_week": "<str>"}
```

Exit codes: `0` success, `10` invalid source, `11` no current week, `1`
unexpected error, `2` argparse usage error (won't happen in production).

stderr is for diagnostics only; the Go side captures and logs it on
non-zero exit.

## Report structure

Each run produces a four-tab xlsx:

| Tab                    | Contents                                                       |
| ---------------------- | -------------------------------------------------------------- |
| Competitive TV Report  | Full detail: Candidate → Market → Type → Station, all weeks    |
| Market Summary         | Total spend & GRPs by market+type per candidate                |
| Week of [date]         | Same as Market Summary but for the current week only           |
| CPP Inputs             | Editable CPP grid; GRPs in the report reference this tab live  |

### CPP Inputs tab

Contains two tables staff fill in after the report is generated:

**Table 1 — Committee Classification**
One row per committee with a dropdown (Candidate / Issue Group).
The tool auto-classifies using `" for "` in the name as the signal
(e.g. "Smith for Michigan Governor" → Candidate). Staff can override
any misclassification via the dropdown and GRPs recalculate instantly.

**Table 2 — CPP Grid**
One Candidate CPP row + one Issue Group CPP row per broadcast market,
with one column per week. Pre-filled with $67 as a placeholder.
Cells highlighted in pale yellow = editable.

All GRP cells in the report are live Excel formulas referencing this
tab — no re-run needed after updating CPPs.

### GRP calculation

- **Broadcast rows**: `GRP = Spend / CPP`, where CPP is looked up from
  the CPP Inputs tab based on the committee's classification (Candidate
  or Issue Group) and the market + week.
- **Cable / Radio rows**: GRP cells are intentionally left blank.
  CPP is not a meaningful metric for these buy types.

## Manual runs

Two supported paths. Both produce the same xlsx; they differ in how the
"current week" is chosen for the **Week of …** tab.

### Path A — `cli.py build` (production code path)

```bash
python3 cli.py build \
    --input  /path/to/source.xlsx \
    --output /tmp/out.xlsx
```

- Auto-derives the current media week as the **Tuesday on or before today**
  in `America/New_York`. Media weeks run Tuesday → Monday.
- Byte-identical to what the slackbots binary runs.

### Path B — `python3 builder.py` (manual override)

Edit the three CONFIG lines near the top of `builder.py`:

```python
SOURCE_FILE       = '/path/to/source.xlsx'
OUTPUT_FILE       = '/tmp/out.xlsx'
CURRENT_WEEK_DATE = "May 12, 2026"
```

Then `python3 builder.py`. Use this path when:
- Pinning a historical week to regenerate a past report.
- Iterating on styling / formula logic with a stable known-week anchor.
- The wall-clock date doesn't fall in the media week you want surfaced.

### Choosing between them

| Need                                                | Path |
| --------------------------------------------------- | ---- |
| Match what Slack will post                          | A    |
| Lock to a specific week, ignore "today"             | B    |
| Iterate on styling / try a layout change            | B    |
| Sanity-check production behavior end-to-end         | A    |

## What's hard-coded vs. derived in the rendered file

- **Weekly spend cells**: raw values from the AdImpact source. Source of
  truth — the only cells expected to be hand-edited when AdImpact is wrong.
- **Weekly GRP cells (Broadcast)**: live formulas: `=IF(spend=0 OR cpp=0, "", spend/cpp)`,
  where cpp references the CPP Inputs tab.
- **Market subtotals, candidate totals, party totals, grand total**:
  `=SUM(...)` formulas — edits to spend or CPP flow up automatically.
- **CPP column**: computed at the Broadcast market-subtotal level as
  `=IF(grps=0, "", spend/grps)`. Blank at the station level by design.
- **Market Summary / Week of GRPs**: cross-sheet formulas referencing the
  corresponding subtotal rows in the Competitive TV Report tab.

## Logo aspect ratio

`header_utils.apply_header` reads the native dimensions of
`gps_logo_dark.png` via Pillow and derives the rendered height from the
file's aspect ratio (width fixed at `LOGO_WIDTH_PX = 260`, capped at
`LOGO_MAX_HEIGHT_PX = 45` to stay inside the 50px header row). The logo
background is transparent so it renders cleanly against the navy header.
Replacing the logo file with one of any reasonable aspect ratio works
without code changes.

## Adding a new party

Add the party name to each `PARTY_*` dict in `builder.py` with
appropriate hex colors:

```python
PARTY_BG    = {..., "Green": "E8F5E9"}
PARTY_MKT   = {..., "Green": "C8E6C9"}
PARTY_CAND  = {..., "Green": "A5D6A7"}
PARTY_TOTAL = {..., "Green": "2E7D32"}
PARTY_HDR   = {..., "Green": "2E7D32"}
PARTY_ALT   = {..., "Green": ("E8F5E9", "DCEDC8")}
```

## Deployed location

In the slackbots Docker image these files live at
`/applications/python/compbot/`. The Go binary resolves the CLI path via
`COMPBOT_PYTHON_CLI` (default `python3` for the interpreter, set via
`COMPBOT_PYTHON_BIN`).
