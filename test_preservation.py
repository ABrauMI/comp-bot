# Segovia-local test file — NOT part of the upstream compbot drop.
# Pins the CPP Inputs preservation behavior (memo 2026-06-11) plus the two
# SEGOVIA-LOCAL patches in builder.py: the grid stride bugfix and the
# datetime header normalization for the Google Sheets round-trip.
#
# Run:  python3 -m unittest test_preservation -v   (from this directory)

import os
import tempfile
import unittest
from datetime import datetime

from openpyxl import Workbook, load_workbook

from builder import (
    CPP_DEFAULT_CAND,
    CPP_DEFAULT_ISSUE,
    CPP_TAB,
    build_cpp_input_tab,
    read_existing_cpp_inputs,
)

CAND_ORDER = ["Smith for Senate", "Growth PAC"]
CLASSIFICATIONS = {"Smith for Senate": "Candidate", "Growth PAC": "Issue Group"}
MARKETS = ["Nashville", "Memphis"]
WEEK_DATES = ["May 27, 2026", "June 3, 2026"]


def build_workbook(markets=MARKETS, week_dates=WEEK_DATES,
                   saved_classifications=None, saved_cpp=None):
    wb = Workbook()
    cpp_info = build_cpp_input_tab(
        wb, CAND_ORDER, CLASSIFICATIONS, markets, week_dates,
        saved_classifications=saved_classifications, saved_cpp=saved_cpp,
    )
    return wb, cpp_info


def grid_cell(ws, cpp_info, market_idx, row_label, week_idx):
    row = cpp_info["grid_row_start"] + market_idx * 2
    if row_label == "Issue Group CPP":
        row += 1
    return ws.cell(row, cpp_info["grid_col_start"] + week_idx)


class TestGridStride(unittest.TestCase):
    """Regression guard for the upstream 061126 duplicated grid_row += 1."""

    def test_data_rows_are_adjacent(self):
        wb, cpp_info = build_workbook()
        ws = wb[CPP_TAB]
        start = cpp_info["grid_row_start"]
        self.assertEqual(ws.cell(start, 1).value, "Nashville  —  Candidate CPP")
        self.assertEqual(ws.cell(start + 1, 1).value, "Nashville  —  Issue Group CPP")
        self.assertEqual(ws.cell(start + 2, 1).value, "Memphis  —  Candidate CPP")
        self.assertEqual(ws.cell(start + 3, 1).value, "Memphis  —  Issue Group CPP")


class TestReadBack(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.path = os.path.join(self.tmp, "report.xlsx")

    def save_with_staff_edits(self):
        """Build, apply staff edits the way a human would, save, return cpp_info."""
        wb, cpp_info = build_workbook()
        ws = wb[CPP_TAB]
        # Staff bumps Nashville Candidate CPP for the first week to 95
        grid_cell(ws, cpp_info, 0, "Candidate CPP", 0).value = 95
        # Staff overrides Smith for Senate (auto: Candidate) to Issue Group
        ws.cell(cpp_info["class_row_start"] + 0, 2).value = "Issue Group"
        wb.save(self.path)
        return cpp_info

    def test_round_trip_captures_edits_and_placeholders(self):
        self.save_with_staff_edits()
        saved_cls, saved_cpp = read_existing_cpp_inputs(self.path)

        self.assertEqual(saved_cls["Smith for Senate"], "Issue Group")
        self.assertEqual(saved_cls["Growth PAC"], "Issue Group")

        self.assertEqual(saved_cpp[("Nashville", "Candidate CPP", "May 27, 2026")], 95.0)
        self.assertEqual(saved_cpp[("Nashville", "Candidate CPP", "June 3, 2026")],
                         float(CPP_DEFAULT_CAND))
        self.assertEqual(saved_cpp[("Memphis", "Issue Group CPP", "May 27, 2026")],
                         float(CPP_DEFAULT_ISSUE))

    def test_rebuild_preserves_edits_new_week_and_market_get_placeholders(self):
        self.save_with_staff_edits()
        saved_cls, saved_cpp = read_existing_cpp_inputs(self.path)

        wb, cpp_info = build_workbook(
            markets=MARKETS + ["Knoxville"],
            week_dates=WEEK_DATES + ["June 10, 2026"],
            saved_classifications=saved_cls,
            saved_cpp=saved_cpp,
        )
        ws = wb[CPP_TAB]

        # Staff edit preserved
        self.assertEqual(grid_cell(ws, cpp_info, 0, "Candidate CPP", 0).value, 95)
        # Untouched cell still the placeholder
        self.assertEqual(grid_cell(ws, cpp_info, 1, "Candidate CPP", 0).value,
                         CPP_DEFAULT_CAND)
        # New week column gets placeholders, even on edited rows
        self.assertEqual(grid_cell(ws, cpp_info, 0, "Candidate CPP", 2).value,
                         CPP_DEFAULT_CAND)
        # New market gets placeholders for all weeks
        self.assertEqual(grid_cell(ws, cpp_info, 2, "Issue Group CPP", 1).value,
                         CPP_DEFAULT_ISSUE)
        # Classification override sticks across the rebuild
        self.assertEqual(ws.cell(cpp_info["class_row_start"] + 0, 2).value, "Issue Group")

    def test_datetime_coerced_headers_still_match(self):
        """Simulate Google Sheets coercing the week-date header strings to dates."""
        cpp_info = self.save_with_staff_edits()
        wb = load_workbook(self.path)
        ws = wb[CPP_TAB]
        hdr_row = cpp_info["grid_row_start"] - 1
        ws.cell(hdr_row, 3).value = datetime(2026, 5, 27)
        ws.cell(hdr_row, 4).value = datetime(2026, 6, 3)
        wb.save(self.path)

        _, saved_cpp = read_existing_cpp_inputs(self.path)
        self.assertEqual(saved_cpp[("Nashville", "Candidate CPP", "May 27, 2026")], 95.0)
        self.assertEqual(saved_cpp[("Memphis", "Candidate CPP", "June 3, 2026")],
                         float(CPP_DEFAULT_CAND))

    def test_missing_file_returns_empty(self):
        self.assertEqual(read_existing_cpp_inputs(os.path.join(self.tmp, "nope.xlsx")),
                         ({}, {}))

    def test_zero_byte_file_returns_empty(self):
        # pyrunner pre-allocates an empty temp output file; first runs see this.
        open(self.path, "wb").close()
        self.assertEqual(read_existing_cpp_inputs(self.path), ({}, {}))

    def test_workbook_without_cpp_tab_returns_empty(self):
        Workbook().save(self.path)
        self.assertEqual(read_existing_cpp_inputs(self.path), ({}, {}))


if __name__ == "__main__":
    unittest.main()
