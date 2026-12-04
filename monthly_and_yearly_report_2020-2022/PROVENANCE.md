# Provenance — monthly / yearly report scripts, 2020–2022

Frozen copies of the original recharge-report scripts, brought in **2026-08-17**.
Nothing here has been edited. Copied with `\cp -p`, so modification times are the
originals'; every copy was verified byte-identical (md5) against its source.

**Do not edit these files.** They are the historical record. The updated script
lives in the repository root and evolves there.

## Where each file came from

All originals are under
`~/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/`
— referred to below as `<NOTES>`.

| file | original path | modified | bytes |
|---|---|---|---|
| `Google_monthly_report_new_excel.R` | `<NOTES>/Metabolomics Report - samples run and income - script and output - circa 2020/` | 2020-11-30 22:07 | 1,950 |
| `Google_monthly_and_yearly_report_new_excel.R` | `<NOTES>/Metabolomics Report - samples run and income - script and output - circa 2020/` | 2020-12-18 14:28 | 3,787 |
| `Google_monthly_report_new_excel-with_debugging+3.R` | `<NOTES>/` (top level) | 2022-08-24 18:11 | 6,256 |

⚠️ **Two of the three came from the same source folder and one did not — and the
folder of origin was the only thing distinguishing them.** That is why this table
exists: flattened into one directory, the filenames alone no longer tell you.

## The lineage, oldest to newest

There is a fourth, earlier generation **not copied here**:
`<NOTES>/Google_monthly_report_new.R` (2020-10-31, 991 bytes). It reads the live
Google Sheet through the **retired** `googlesheets` package (`gs_title()` /
`gs_read()`) and is superseded in every respect. Left in place rather than copied.

1. **`Google_monthly_report_new_excel.R`** — same logic as the original, switched
   from the live sheet to `read_excel()` on a downloaded `DATASETS LOG.xlsx`.
   Carries two `##### NOTES` that were never closed:
   *"need to deal with sample prep cases"* and
   *"need to output not included lines, for manual double checking."*
2. **`Google_monthly_and_yearly_report_new_excel.R`** — adds `yearly_report_new()`
   and the per-year positional column block (`last_column_block_n`).
3. **`Google_monthly_report_new_excel-with_debugging+3.R`** — the newest, and the
   one to start from. Adds `prep.flag`, computed as `grepl("prep", Merge,
   ignore.case = TRUE)` over a `unite()` of every column — which answers note 1
   above. Note 2 was answered by the `Metabolomics Report-{cut,uncut} lines-*.csv`
   outputs that sit beside the originals.

## What every generation does

Reads one year-tab of the DATASETS LOG, keeps the rows whose
`sample run date (started)` falls in the requested month, and writes an 11-column
CSV:

    Lab · Contact · Date run · Samples Run · Runtime (h) ·
    Approved Rate ($/h) · Cost ($) · Recharge ID ·
    Fund Manager · Fund Manager's Email · Fund Manager's Address

## ⚠️ Known problems — read before reusing any of this

- **Row selection is out of date.** These scripts select by
  `month(sample run date (started))`. The DATASETS LOG now has a **Recharge Month**
  column (AU), which is what the current process uses. They are not the same set:
  a run started in late July can be recharged in August.
- **Column typing is positional and four years stale.** Each script hard-codes a
  per-year count of trailing columns to build `col_types` for `read_excel()`.
  Generations 2 and 3 **disagree on the same years** (2019: 10 vs 9; 2020: 12 vs 11)
  because a column was inserted mid-sheet and the two numbers were adjusted to
  compensate. On a current sheet this **mis-types columns rather than failing**.
  Any new version should resolve columns by header **name**.
- **The economics are 2020 constants.** `Runtime = Number.Samples * 36/60` (36 min
  per sample) and `Rate = 100` ($/h) are hard-coded. Meanwhile
  `LCMS.method.length` exists in the log and is never used — it is the obvious
  replacement for the constant 36.
- **The all-or-nothing row filter moved.** Generations 1–3 end with
  `filter(!(is.na(Runtime)))`, silently dropping rows whose `Number.Samples` is
  non-numeric. Generation 4 comments it out and notes *"may want to turn this back
  on"*. Either way it should be explicit, and the excluded rows should be written
  out for checking.
- **No instrument split.** None of these separate the Metabolomics Center sample
  sets from the sets run on the Exploris. That distinction is part of the current
  process and has to be designed, not ported.
- `library(xlsx)` is Java-backed and fragile on current macOS; `openxlsx` or
  `writexl` if the writer stays in R. The `setwd()` calls are scratch — one is a
  `Desktop` path that overrides the line above it.
