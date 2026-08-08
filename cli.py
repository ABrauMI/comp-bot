"""
Compbot CLI wrapper — owned by the Go side. Do not edit unless coordinating
with the slackbots binary; this file's flags, JSON shape, and exit codes are
the contract `core/cases/compbot/pyrunner` depends on.

Subcommands:
    peek  --input <path> [--recorded <str>]
        Prints {"current_week": "<str>"} on stdout, or
               {"current_week": "<str>", "stale": <bool>} when --recorded set.

    build --input <path> --output <path>
        Renders the report at --output. Prints {"current_week": "<str>"}.

Exit codes:
    0  — success
    10 — invalid source file        (Go maps to ErrInvalidSourceFile)
    11 — no current-week date       (Go maps to ErrNoCurrentWeek)
    1  — unexpected error           (Go treats as transient)
    2  — argparse usage error       (argparse default; should not happen in production)
"""

import argparse
import json
import os
import sys
import traceback
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import builder

EXIT_OK              = 0
EXIT_INVALID_SOURCE  = 10
EXIT_NO_CURRENT_WEEK = 11
EXIT_UNEXPECTED      = 1

# Date formats AdImpact's row-1 cells can hold. Long form is the actual
# observed format; short form is kept for back-compat with older fixtures.
DATE_FORMATS = ("%B %d, %Y", "%b %d, %Y")


def _parse_week(s):
    """Best-effort parse of a row-1 AdImpact week date. Returns datetime or
    None if no known format matches."""
    if not s:
        return None
    s = s.strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def _emit(payload):
    """Write payload as a single JSON line to stdout."""
    json.dump(payload, sys.stdout)
    sys.stdout.write("\n")
    sys.stdout.flush()


def _cmd_peek(args):
    current = builder.peek_current_week(args.input)
    out = {"current_week": current}
    if args.recorded:
        recorded_dt = _parse_week(args.recorded)
        current_dt  = _parse_week(current)
        if recorded_dt is not None and current_dt is not None:
            out["stale"] = current_dt < recorded_dt
        else:
            # Either side unparseable — don't block on it; let the user
            # decide whether to --force. Safer than refusing to render.
            out["stale"] = False
    _emit(out)
    return EXIT_OK


def _cmd_build(args):
    current = builder.build(args.input, args.output)
    _emit({"current_week": current})
    return EXIT_OK


def main(argv=None):
    parser = argparse.ArgumentParser(prog="compbot-cli", add_help=True)
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_peek = sub.add_parser("peek", help="derive the current week (and optionally compare to a recorded value)")
    p_peek.add_argument("--input", required=True, help="path to source xlsx")
    p_peek.add_argument("--recorded", default="", help="previously recorded week string; if set, the response includes a stale flag")
    p_peek.set_defaults(func=_cmd_peek)

    p_build = sub.add_parser("build", help="render the formatted report")
    p_build.add_argument("--input",    required=True, help="path to source xlsx")
    p_build.add_argument("--output",   required=True, help="path to write the formatted xlsx")
    p_build.set_defaults(func=_cmd_build)

    args = parser.parse_args(argv)

    try:
        return args.func(args)
    except builder.InvalidSourceError as exc:
        sys.stderr.write(f"invalid source: {exc}\n")
        return EXIT_INVALID_SOURCE
    except builder.NoCurrentWeekError as exc:
        sys.stderr.write(f"no current week: {exc}\n")
        return EXIT_NO_CURRENT_WEEK
    except Exception:
        traceback.print_exc()
        return EXIT_UNEXPECTED


if __name__ == "__main__":
    sys.exit(main())
