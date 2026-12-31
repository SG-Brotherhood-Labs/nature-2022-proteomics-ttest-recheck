# Recheck: paired t-tests and no FDR adjustment in a Nature 2022 proteomics workbook

**SG Brotherhood Labs — public verification note**  
Published 2026-12-31 · recheck of Supplementary Table 3 of Delaunay et al., *Nature* 607, 593–603 (2022)

## Target and claim

- **Article:** Delaunay et al., *Mitochondrial RNA modifications shape metabolic plasticity in metastasis*, Nature 607, 593–603 (2022), doi:10.1038/s41586-022-04898-5 (CC BY 4.0).
- **Workbook:** Supplementary Table 3, `41586_2022_4898_MOESM5_ESM.xlsx` (1,865,149 bytes; SHA-256 `4a71f840…`), from the publisher's supplementary files.
- **Claim in cell A1:** *"Unpaired, two-sided Student’s t test where P values were adjusted by Benjamini-Hochberg FDR correction is shown."*
- This workbook was flagged as item CNS-008 in a public error report ([Zenodo 24752563](https://zenodo.org/records/24752563)). The results below were re-derived from the workbook file itself.

## Result

| Check | Result |
|---|---:|
| Data rows (one sheet, 18 columns) | 5,762 |
| P-value columns | 3 (N, P, R) |
| `T.TEST` formulas | **17,286** = 5,762 × 3 |
| ... with 4th argument `1` (= paired) | **17,286** |
| ... with 4th argument `2` or `3` (= unpaired) | **0** |
| Cells with a Benjamini-Hochberg / FDR formula | **0** |
| Cached numeric P values | 16,759 |
| ... equal scipy paired t-test (within 1e-8) | **16,759 / 16,759** |
| ... equal scipy unpaired t-test (within 1e-8) | **0** |
| Max abs difference, paired vs cached | 4.1e-11 |
| `#DIV/0!` cells in P columns N / P / R | 169 / 183 / 175 |

Excel's `T.TEST(array1, array2, tails, type)` uses `type=1` for a paired test and `2`/`3` for two-sample tests. Every P-value cell in the table is `=_xlfn.T.TEST(<3 cells>,<3 cells>,2,1)`. The cached values agree with the paired test to floating-point precision; the unpaired test agrees with none. No cell formula computes a Benjamini-Hochberg adjustment, and there is no adjusted-P column.

Example (cell N3): cached P = 0.07692810615; scipy paired P = 0.07692810615; unpaired P = 0.10309452358.

## What this does and does not show

**Checked here:** workbook hash and size; the header's method claim; all 17,286 `T.TEST` formulas and their type argument; the absence of any BH/FDR formula; every cached numeric P value against paired and unpaired t-tests recomputed with scipy; the error-cell counts.

**Not checked:** whether a paired test is the appropriate design for these replicates (e.g. whether the samples are matched); the biology; the other supplementary tables or the figures built from these P values. This note checks only whether the workbook computes the method its header states.

## Reproduce

Requirements: Python 3, `openpyxl`, `numpy`, `scipy` (tested: Python 3.11.15, openpyxl 3.1.0, numpy 2.4.6, scipy 1.17.1).

```bash
python3 -m pip install -r requirements.txt
python3 verify.py
shasum -a 256 -c SHA256SUMS     # macOS
sha256sum -c SHA256SUMS         # Linux
```

`verify.py` prints `verify-output.json` and asserts every number in the table above.

## Inputs and hashes

| File | SHA-256 |
|---|---|
| `data/41586_2022_4898_MOESM5_ESM.xlsx` | `4a71f8400387dc09099a539240597aa433d7ba3ca2a479fe5b35de633dc2713c` |

Source: [article page](https://doi.org/10.1038/s41586-022-04898-5) · [the supplementary file](https://static-content.springer.com/esm/art%3A10.1038%2Fs41586-022-04898-5/MediaObjects/41586_2022_4898_MOESM5_ESM.xlsx) (downloaded 2026-12-31).

## License

The text is released under CC BY 4.0. The code is released under the MIT License. The workbook is CC BY 4.0 and is included unmodified; see `LICENSE.md`.
