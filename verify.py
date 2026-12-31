#!/usr/bin/env python3
"""Recheck the statistical method stated in Supplementary Table 3 of Delaunay et al. (2022).

Dependencies: Python 3, openpyxl, numpy, scipy (see requirements.txt).
No network access is needed.

Claim in the workbook's A1 header:
  "Unpaired, two-sided Student's t test where P values were adjusted by
   Benjamini-Hochberg FDR correction is shown."

The workbook's P-value columns (N, P, R) contain T.TEST formulas.  In Excel's
T.TEST(array1, array2, tails, type), type=1 is a paired test and type=2/3 are
unpaired tests.  This script inspects the formulas, scans for any BH/FDR formula,
and recomputes every cached numeric P value with scipy to check which test produced it.
"""
from __future__ import annotations

import hashlib
import json
import math
from pathlib import Path

import numpy as np
import openpyxl
from scipy import stats

ROOT = Path(__file__).resolve().parent
XLSX = ROOT / "data" / "41586_2022_4898_MOESM5_ESM.xlsx"
EXPECTED_SHA256 = "4a71f8400387dc09099a539240597aa433d7ba3ca2a479fe5b35de633dc2713c"

# (cached P-value column, group-A columns, group-B columns), openpyxl 1-based indices.
COMPARISONS = (
    (14, (10, 11, 12), (4, 5, 6)),   # N: pos/pos vs neg/neg
    (16, (7, 8, 9), (4, 5, 6)),      # P: pos/neg vs neg/neg
    (18, (10, 11, 12), (7, 8, 9)),   # R: pos/pos vs pos/neg
)
P_COLUMNS = (14, 16, 18)


def main() -> None:
    raw = XLSX.read_bytes()
    assert hashlib.sha256(raw).hexdigest() == EXPECTED_SHA256
    assert len(raw) == 1865149

    wbf = openpyxl.load_workbook(XLSX, data_only=False)
    assert wbf.sheetnames == ["Sheet1"]
    ws = wbf["Sheet1"]
    assert ws.max_row == 5764 and ws.max_column == 18
    header = ws.cell(1, 1).value
    assert "Unpaired, two-sided Student" in header
    assert "Benjamini-Hochberg FDR correction" in header

    data_rows = range(3, 5765)
    assert len(data_rows) == 5762

    # --- the P-value formulas ------------------------------------------------
    ttest_formulas = []
    for row in ws.iter_rows(min_row=1):
        for cell in row:
            v = cell.value
            if isinstance(v, str) and "T.TEST" in v:
                ttest_formulas.append((cell.coordinate, v))
    assert len(ttest_formulas) == 17286
    paired_arg = sum(v.rstrip().endswith(",1)") for _, v in ttest_formulas)
    unpaired_arg = sum(v.rstrip().endswith(",2)") or v.rstrip().endswith(",3)")
                        for _, v in ttest_formulas)
    assert paired_arg == 17286 and unpaired_arg == 0
    # every P-value column cell in the data block carries one of these formulas
    pcol_formulas = sum(
        1 for r in data_rows for c in P_COLUMNS
        if isinstance(ws.cell(r, c).value, str) and "T.TEST" in ws.cell(r, c).value
    )
    assert pcol_formulas == 17286

    formula_cells = [c.value for row in ws.iter_rows() for c in row
                     if isinstance(c.value, str) and c.value.startswith("=")]
    fdr_formulas = [v for v in formula_cells
                    if "BENJ" in v.upper() or "FDR" in v.upper() or "FALSE_DISCOVERY" in v.upper()]

    # --- cached P-values vs. recomputed paired / unpaired tests -------------
    wbv = openpyxl.load_workbook(XLSX, data_only=True)["Sheet1"]
    numeric = 0
    paired_match = 0
    unpaired_match = 0
    max_paired_diff = 0.0
    max_unpaired_diff = 0.0
    diverged_examples = []
    for r in data_rows:
        for pcol, ac, bc in COMPARISONS:
            cached = wbv.cell(r, pcol).value
            if isinstance(cached, str) or cached is None:
                continue
            x = [wbv.cell(r, c).value for c in ac]
            y = [wbv.cell(r, c).value for c in bc]
            # scipy.stats.ttest_rel is the two-sided paired t-test; ttest_ind is unpaired.
            pp = float(stats.ttest_rel(x, y).pvalue)
            up = float(stats.ttest_ind(x, y).pvalue)
            numeric += 1
            d_paired = abs(pp - float(cached))
            d_unpaired = abs(up - float(cached))
            max_paired_diff = max(max_paired_diff, d_paired)
            max_unpaired_diff = max(max_unpaired_diff, d_unpaired)
            if d_paired < 1e-8:
                paired_match += 1
            if d_unpaired < 1e-8:
                unpaired_match += 1
            if r <= 10:
                diverged_examples.append({
                    "cell": wbv.cell(r, pcol).coordinate, "cached": float(cached),
                    "paired": pp, "unpaired": up,
                })

    # error cells per P column (cached workbook)
    error_cells = {}
    for c in P_COLUMNS:
        error_cells[openpyxl.utils.get_column_letter(c)] = sum(
            1 for r in data_rows
            if isinstance(wbv.cell(r, c).value, str) and wbv.cell(r, c).value.startswith("#")
        )

    out = {
        "workbook": {
            "file": "data/41586_2022_4898_MOESM5_ESM.xlsx",
            "sha256": EXPECTED_SHA256,
            "bytes": len(raw),
            "sheets": ["Sheet1"],
            "rows": ws.max_row,
            "columns": ws.max_column,
        },
        "header_claim": header.strip(),
        "data_rows": 5762,
        "p_value_columns": {"N": "pos/pos vs neg/neg", "P": "pos/neg vs neg/neg",
                             "R": "pos/pos vs pos/neg"},
        "ttest_formulas": {
            "total": len(ttest_formulas),
            "fourth_argument_1_paired": paired_arg,
            "fourth_argument_2_or_3_unpaired": unpaired_arg,
            "formula_cells_in_P_columns": pcol_formulas,
        },
        "fdr_or_benjamini_formula_cells": len(fdr_formulas),
        "cached_p_values": {
            "numeric": numeric,
            "equals_scipy_paired_ttest_within_1e-8": paired_match,
            "equals_scipy_unpaired_ttest_within_1e-8": unpaired_match,
            "max_abs_diff_vs_paired": max_paired_diff,
            "max_abs_diff_vs_unpaired": max_unpaired_diff,
        },
        "error_cells_in_p_columns": error_cells,
        "examples_full_precision": diverged_examples[:3],
    }

    assert numeric == 16759
    assert paired_match == 16759 and unpaired_match == 0
    assert max_paired_diff < 1e-9
    assert len(fdr_formulas) == 0
    assert error_cells == {"N": 169, "P": 183, "R": 175}

    print(json.dumps(out, indent=2))


if __name__ == "__main__":
    main()
