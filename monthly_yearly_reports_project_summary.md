# Monthly / yearly recharge reports — project summary

Orientation document for the recharge-report work. Written 2026-08-17.
Named after `maven_pipeline_base_summary.md`, the equivalent document for the
analysis pipeline.

**Read this first, then `monthly_and_yearly_report_2020-2022/PROVENANCE.md`.**
This file is the *why and what*; PROVENANCE is the *what exactly is in those old
files and what is wrong with them*.

---

## 1. The goal

Johanna currently builds the Center's monthly recharge sheet **by hand**, copying
columns and rows out of the DATASETS LOG into an Excel template. A script used to
generate it. The goal is to bring that script back into service against the
current log, and extend it to whatever the process needs today.

The deliverable is a single script in this repository's root:

    met_ctr_monthly_yearly_reports.R

built from the archived versions in `monthly_and_yearly_report_2020-2022/`.

### How the request arrived

Johanna, 2026-08-14, on the thread *"Line 145 error + more pipeline work"*:

> There used to be a script that would generate the monthly recharges sheet.
> I have been copying the relevant columns and rows into an excel template.
> It would be nice if this gets more automated as well. […] Let me know if you
> see a way for me to create these recharge sheets more easily using a script.

Tom, 2026-08-17: *"I still have the script. And it can be updated."*

### The specification, as Johanna gave it

Source of truth is the **DATASETS LOG**:

- **Row selection** — column **AU (Recharge Month)** says which rows belong to a
  given month.
- **Fields taken** — **Lab (B)**, **Contact (L)**, **AO–AS**, **AV–AZ**.
- **Two blocks, concatenated** — the Metabolomics Center sample sets, and
  separately the sets run by Eddy on the **Exploris**. For July 2026 these were
  rows 147–174 and 307–324 respectively.
- **Output** — an Excel template she currently fills in by hand.

> ⚠️ Those column **letters** and row numbers are a July 2026 snapshot. Letters
> shift the moment a column is inserted, and this log grows every year. Resolve
> them to **header names** before trusting them, and recover the Center/Exploris
> distinction as a **rule**, not as hard-coded row numbers.

⭐ **Measured 2026-08-17, and it is worse than "letters may shift".** In the 2022
DATASETS LOG, `Lab` is column **A** and `Person` (Contact) is column **G** — not B
and L. The 2022 tab has headers only through **AH**; Johanna's AO–AS and AV–AZ do
not exist there at all. So the letters are valid **only for the current sheet**, and
any code that hard-codes them is wrong for every other year.

---

## 1a. ⭐ Where this actually stands — read before anything else

**Sophia has already built a working version.** From her 2026-08-17 e-mail:

> I have been searching for it, but couldn't find it so I built my own version. It
> currently is able to take data from the DATASETS LOG to be pulled from the same
> columns you described (Lab, Contact, AO-AS, AV-AZ) and split rows into Met Center
> and Eddy/Exploris sections. I'm still testing it against July to see if it matches
> your real report.

⇒ **The archived 2020–2022 scripts are reference material, not the base to build
from.** Her version already does the Center/Exploris split, which none of them do.
The job is to reconcile the two — take from the archives what is still true (the
column contract, the cut/uncut idea, the prep flag) and keep what she has.

### ✅ Johanna's answers, 2026-08-17 — four open questions closed

| question | Johanna's answer |
|---|---|
| Rows use **`SFSA`** as a placeholder in Service Description — fix at data entry? | Yes — *"I can put in the Service Description instead of SFSA. That is better than the placeholder."* |
| Web interface like the pipeline's, or code? | *"It is used once a month just by me. An **R-script would suffice**."* |
| The July sheet has manual colour-highlighting — is there a rule? | No rule to encode. She highlights **after** the month's data is collected into the sheet. |
| 🔴 **Where do rates come from?** | *"The rate is taken from the DATASETS LOG (**table area BB44:BD55**) using a **vlookup** formula. When a rate change is due, I will update that table."* |

🔑 **The rate question is ANSWERED and the answer is good news.** Rates are not a
constant to hard-code and not a separate config file to invent — they are a lookup
table **inside the DATASETS LOG itself**, maintained by Johanna. The script should
read `BB44:BD55` and do the same lookup.

⚠️ **But that table is NOT in the frozen 2022 test file.** Verified: the 2022 tab
extends only to column **AX** and every column from AI onward is empty, so
`BB44:BD55` does not exist there. ⇒ **the rate-lookup path cannot be exercised
against the frozen fixture** — it needs a current-year export. Plan for two test
inputs, not one.

📌 Also answered without being asked: **Johanna runs this herself, once a month.**
That settles the "who runs it, does it need a one-command entry point" question —
one script she invokes, no UI.

### 🆕 `Service Description` is a field the old scripts never had

It appears in the current sheet and in Johanna's answer, and is absent from the
11-column 2020–2022 contract. ✅ Confirmed present in the 2026 sheet as column **D**
(§5).

---

## 2. Where the old script came from

Four generations survive. Three are archived here; the oldest was left in place
because it is superseded in every respect. Full detail, including original paths,
modification times and byte sizes, is in
`monthly_and_yearly_report_2020-2022/PROVENANCE.md`.

| gen | file | date | note |
|---|---|---|---|
| 1 | `Google_monthly_report_new.R` | 2020-10-31 | **not archived** — reads the live sheet via the retired `googlesheets` package |
| 2 | `Google_monthly_report_new_excel.R` | 2020-11-30 | switched to `read_excel()` on a downloaded log |
| 3 | `Google_monthly_and_yearly_report_new_excel.R` | 2020-12-18 | adds `yearly_report_new()` |
| 4 | `Google_monthly_report_new_excel-with_debugging+3.R` | 2022-08-24 | **the base to start from** |

All four originals live in
`~/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/`.
The archived copies here are unmodified and were verified byte-identical.

### What every generation produces

One year-tab of the log, filtered to one month, written out as an 11-column CSV:

    Lab · Contact · Date run · Samples Run · Runtime (h) ·
    Approved Rate ($/h) · Cost ($) · Recharge ID ·
    Fund Manager · Fund Manager's Email · Fund Manager's Address

✅ **The 2026 contract is 15 columns, not 11 or 12 — settled, see §5.** Do not use
the eleven above as the target; it is the *historical* contract, useful only for
reproducing the old reports as regression tests.

---

## 3. What has to change

Five things, in rough order of how much trouble they cause:

1. **Row selection has different semantics now.** The old script filters on
   `month(sample run date (started))`. The current process uses the **Recharge
   Month** column, which did not exist in 2022. These are not the same set — a
   run started in late July can be recharged in August.
2. **Column typing is positional and four years stale.** Each script hard-codes a
   per-year count of trailing columns to build `col_types` for `read_excel()`.
   Generations 3 and 4 **disagree on the same years** (2019: 10 vs 9; 2020: 12 vs
   11) because a column was inserted mid-sheet and two numbers were adjusted to
   compensate. On a current sheet this **mis-types columns rather than failing**.
   ⇒ resolve columns by **header name**.
3. 🔴 **The rate model is a single flat number, and the rate structure has since
   changed.** This is the largest item on the list. The code does:

       Runtime = as.numeric(Number.Samples) * 36/60     # 36 min per sample
       Rate    = 100                                    # $/h
       Cost    = Runtime * Rate

   ⭐ **Those are not two independent parameters.** The arithmetic collapses to a
   flat **$60 per sample**, and the old reports confirm it — every row of
   `Metabolomics Report-8-2020.csv` divides out to exactly $60.00/sample
   regardless of lab, method or run length. The runtime-times-rate presentation is
   decorative; there is one number in the model.

   ✅ **RESOLVED — see §1a for the source, §5 for the table itself.** Rates come
   from a **vlookup table inside the DATASETS LOG at `BB44:BD55`**, which Johanna
   maintains; there is no constant to hard-code and no config file to invent.
   ⭐ **The July 2026 sheet shows what that table contains**: 13 services × 3 tiers
   (breakeven internal / external OH / external OH+MU), with **4 of the 13 billing
   hourly** and the rest per sample. ⇒ a rate lookup takes **two** keys —
   `Service Description` **and** the customer class — not one.

   ⛔ **`LCMS.method.length` — retracted as the answer.** It exists in the **2021**
   tab (column AB) and is **gone by 2022**, replaced there by **`fee/sample`** (AB)
   and **`Notes regarding fee`** (AC). So the move away from a flat rate had already
   begun in 2022, and an earlier note in this document suggesting
   `LCMS.method.length` should drive runtime was wrong for any recent sheet.

   ⏭️ **Sequencing:** get the script running against **2021–2022 first**, where the
   flat rate is correct and output can be checked against what was actually
   produced at the time. Change the rate model **last**.
4. **No Center-vs-Exploris split in the archived scripts** — but ✅ **Sophia's
   version already implements one** (§1a). Compare hers against Johanna's July
   sheet rather than designing it again.
5. **A silent row filter moved between generations.** Gens 1–3 end with
   `filter(!(is.na(Runtime)))`, dropping every row whose `Number.Samples` is
   non-numeric. Gen 4 comments it out, noting *"may want to turn this back on"*.
   Either way it should be an explicit argument, and the excluded rows should be
   written out — see the unresolved 2020 note below.

### Two notes from 2020 that were never closed

Generation 2 carries these verbatim:

    # need to deal with sample prep cases
    # need to output not included lines, for manual double checking

The first was answered in gen 4 by `prep.flag`, computed as
`grepl("prep", Merge, ignore.case = TRUE)` over a `unite()` of every column. The
second was answered by the `Metabolomics Report-{cut,uncut} lines-<year>.csv`
outputs that sit beside the originals. **Both are worth keeping** — a billing
script should always be able to show you what it left out.

---

## 4. Input data

### The live source

The **DATASETS LOG is a Google Sheet with one tab per calendar year.** A working
reader already exists:

    ~/Dropbox/glab/perl/Rscripts/download googlesheet.R

25 lines — `googlesheets4::read_sheet()`, `as_sheets_id()` on the sheet URL,
`sheet = format(Sys.Date(), "%Y")`. Reuse it rather than writing another. The
`googlesheets` (`gs_`) package used by generation 1 is retired.

### The frozen test copy

    Box → Metabolomics Center Datasets / met_ctr_operations /
              archive_data / datasets_log / DATASETS LOG - Aug 23 2022.xlsx

Use this for development. Because it never changes, a test that passes today
still passes next month.

⚠️ **What it CANNOT test.** Verified 2026-08-18: the 2022 tabs stop at column **AX**
and everything from **AI** on is empty ⇒ **the `BB44:BD55` rate table is not in this
file**, and neither are the AO–AS / AV–AZ columns Johanna listed. It exercises the
reading, filtering and reporting path — **not** the rate lookup. Plan for a second,
current-year input.

> ⛔ **Neither the log nor any generated report may be committed to this
> repository.** The log carries fund-manager names, e-mail and postal addresses
> and Recharge IDs for every dataset. `.gitignore` is deny-by-default and
> re-excludes `*.xls*` and `*.csv` on top of that. Generated reports belong on Box
> under `met_ctr_operations/`, not in git.

### ⭐ Build the switch early

The script should read the log **either way — live from Google Sheets, or from a
local Excel file — chosen by a switch.** Both modes earn their keep: live for the
real monthly run, local for reproducible testing and for working offline. The
generations above went one way then the other; the new version should just do
both.

---

## 5. Example output — the historical reports, and the current target

Located 2026-08-17 and inspected. All live under
`~/Dropbox/glab/Metabolomics Center/Metabolomics Pipeline Scripts and Notes/`, in
two folders: `Metabolomics Report - samples run and income - script and output - circa 2020/`
(abbreviated **CIRCA2020** below) and
`Metabolomics Reports_______samples charges users/` (**REPORTS**).

### ⭐ The two reference examples

**Monthly — generation 2.** Exactly the output of that script's own example call,
`monthly_report_new(08, 2020)`:

    CIRCA2020/Metabolomics Report-8-2020.csv      2020-10-31   7 data rows
    CIRCA2020/Metabolomics Report-8-2020+.xlsx    the same, opened and saved

**Monthly + yearly — generation 3.** All three written in one run on 2020-12-18,
matching that script's `monthly_report_new(08,2020)` / `yearly_report_new(2019)` /
`yearly_report_new(2020)` calls:

    CIRCA2020/Metabolomics Report+1---8-2020.csv   monthly,   7 data rows
    CIRCA2020/Metabolomics Report+1---2020.csv     yearly,  111 data rows
    CIRCA2020/Metabolomics Report+1---2020.xlsx    yearly, as Excel

### Later examples, closer to what is wanted now

    REPORTS/archive/Metabolomics Report-8-2021.csv  + .xlsx      2021-11-08, monthly
    REPORTS/archive/Metabolomics Report-1-2022.csv               2022-02-05, monthly
    REPORTS/workspace-Aug22/workspace-Aug22 - set1/
        Metabolomics Report-2022.csv  + .xlsx                    2022-08-24, yearly

`REPORTS/archive/` also holds monthly reports for 9–12/2021 and yearly rollups for
2019, 2020, 2021 (two dated versions) and 2022.

### 🔑 What inspecting these revealed

**The column set has been stable since 2020.** Every CSV from 2020 through 2022
carries the same header:

    "" | Lab | Contact | Date run | Samples Run | Runtime (h) |
    Approved Rate ($/h) | Cost ($) | Recharge ID |
    Fund Manager | Fund Manager's Email | Fund Manager's Address

⚠️ **That leading empty column is a bug, not a field.** `write.csv()` is called
without `row.names = FALSE`, so every file carries a stray row-number column. Drop
it in the new version.

**⭐ The delivered artifact is not what the script produced.** `Metabolomics
Report-2022.xlsx` has **14 columns against the CSV's 12** — two were added by hand:

- **`SORT/EXCLUDE`** — a manual triage column
- **`Charge ($)`** — distinct from the script's computed `Cost ($)`

and cell A1 holds a formula (`=J126`), i.e. a total. So there is a **manual
post-processing layer** between the script's output and what actually gets used.
Understanding that layer matters as much as fixing the script: some of it probably
belongs in the code.

**⭐ The runtime filter has a measurable cost.** The pair

    Metabolomics Report-2022.xlsx                     126 rows
    Metabolomics Report-2022-2 w runtime filter.xlsx  108 rows

is the same year with and without `filter(!(is.na(Runtime)))` — **18 rows dropped**,
and someone cared enough to keep both. This is the §3 item 5 decision, already
tested once in 2022 and never settled.

**The cut/uncut idea was fully built.** `CIRCA2020/Metabolomics Report-{cut,uncut}
lines-<year>.csv` for 2017–2020, plus a whole folder
`Metabolomics Report-cut lines summary set with NOTES 2017-2020/`. That is the 2020
note *"need to output not included lines, for manual double checking"*, implemented.
Keep the idea.

### ⭐⭐ The July 2026 sheet — OBTAINED 2026-08-18, and it is the most important file here

    Box → …/example_reports/Metabolomics Center Recharges Report 2026-07.xlsx

⚠️ **Partly assembled by hand.** Read it as the **target**, not as something a script
produced. But it turns out to carry far more than an output format — it contains the
rate structure itself.

#### 🔑 The rate table, rows 1–13 of the `sheet` tab

Thirteen services, each with a unit and **three** rate tiers:

| | Per Unit | Breakeven Internal | External (OH) | External (OH + MU) |
|---|---|---|---|---|
| Sample Prep_Simple | Per Sample | 18 | 25 | 34 |
| Sample Prep_Complex | Per Sample | 24 | 34 | 45 |
| LC_MS Only | Per Sample | 58 | 80 | 109 |
| LC-MS+Analysis_Full_Unlabeled | Per Sample | 88 | 122 | 165 |
| LC-MS+Analysis_Full_Labeled | Per Sample | 99 | 137 | 185 |
| LC-MS+Analysis_Limited Panel | Per Sample | 81 | 112 | 151 |
| LC-MS_short+analysis | Per Sample | 64 | 89 | 120 |
| LC-MS_Nonstandard (Staff-Run) | **Hourly** | 82 | 113 | 153 |
| LC-MS_Nonstandard (User-Run) | **Hourly** | 59 | 81 | 110 |
| Analysis_Limited Panel | Per Sample | 18 | 25 | 33 |
| Consultation | **Hourly** | 118 | 164 | 222 |
| Custom Data Analysis | **Hourly** | 118 | 163 | 221 |

⇒ **This is what replaced the flat $60/sample.** Rate selection now needs **two**
inputs — the **Service Description** and the **customer class** — and the unit is
per-sample for most services but **hourly** for four of them.

#### 📐 The 2026 output contract — 15 columns, header on **row 16**

    A Lab · B Contact · C Service Date · D Service Description ·
    E UCLA/internal UC/external academic/industry · F # Samples ·
    G Approved rate/sample · H Cost ($) · I Recharge ·
    J Fund Manager · K Fund Manager's Email · L Fund Manager Address ·
    M Fund Manager Phone Number · N Alternative contact · O Alternative contact email

✅ **Settles the 11-vs-12 question — the answer is neither.** Against the 2020–2022
eleven, 2026 **adds** `Service Description`, the customer-class column, `Fund Manager
Phone Number`, `Alternative contact`, `Alternative contact email`, and **drops**
`Runtime (h)` and `Approved Rate ($/h)` in favour of `# Samples` +
`Approved rate/sample`.
⭐ **Billing moved from per-hour to per-sample.** The old script's whole
runtime-times-hourly-rate model is gone, not merely re-parameterised.
📌 `Cost ($)` is a formula, `=F*G` — samples × rate. Trivial once the rate is right.

#### 🔴 `[highlight-colour-is-semantic]` — the colours are NOT decoration

Row 15 of the sheet says, verbatim:

> Note: the recharges with the same highlight color have been summed in the
> **S&S Recharge_Bulk Import** sheet

⚠️ **This partly contradicts Johanna's answer** that highlighting is something she
does afterwards with no rule. It *is* done afterwards, but it encodes a **grouping
for summation** feeding a downstream **S&S Recharge_Bulk Import** sheet — an artifact
nobody has mentioned before and which is not in our possession. ⇒ **ask what the
grouping key is** (same fund? same recharge ID?), because if it is a rule, the script
can compute it and the colouring becomes presentation rather than data entry.

#### 📊 Shape of the July file

63 data rows (17–79): **39 UCLA**, **6 external**, and a section break at rows 48–49
carrying `July` / `2026` with counts `27 sample prep` and `597 LC-MS` — i.e. the
Center / Exploris split is expressed as an in-sheet subtotal break.
A second tab, `MISC info external users`, holds external-customer billing contacts.

### ⏭️ Still to obtain

- **Sophia's script.** She has a working version; it is not in the repo and has not
  been shared. Step 1 of §6 is to land it.
- The **S&S Recharge_Bulk Import** sheet referenced by row 15.

## 6. Suggested order of work

⚠️ **Revised 2026-08-17** after Sophia's e-mail — she already has a working version,
so this is no longer "build from the archives".

**Step 1 — land what exists.** Sophia puts her version into the repository root as
`met_ctr_monthly_yearly_reports.R`. That makes it visible, versioned and reviewable,
and gives everything below something concrete to talk about.

**Step 2 — reconcile against the archives and the old output.** The 2020–2022
scripts are reference, not a base. Worth taking from them: the exact column
contract, the **cut/uncut** listing of excluded rows, the **prep flag**, and the
`filter(!is.na(Runtime))` decision. Worth *not* taking: positional column indexing,
the hard-coded rate, the stray `write.csv` row-number column.

**Step 3 — validate.** Two checks, in this order:
1. against **Johanna's July 2026 sheet** — does it reproduce her real report?
2. against the **2021/2022** archived outputs, using the frozen Box copy — those
   have known-correct answers, and the flat $60/sample rate is *right* for them.
⚠️ The rate-lookup path can only be tested on a **current-year** export, since
`BB44:BD55` does not exist in the 2022 file (§1a).

**Step 4 — features from Johanna.** Highlighting stays manual, no UI is wanted, and
`SFSA` gets fixed at data entry rather than in code. What is left is whatever the
July sheet does that the script does not.

## 7. Repository conventions

- **Code only.** No data, no outputs. See the `.gitignore` and §4.
- `monthly_and_yearly_report_2020-2022/` is a **frozen archive — do not edit it.**
  It is the historical record.
- Tom edits in
  `~/Dropbox/glab/perl/Rscripts - metabolomics center/center-operations/` and
  copies to his clone before pushing, so his clone always equals the last pushed
  state. That is his workflow, not a requirement on anyone else — clone the repo
  and work however suits you.
- Copy with `\cp -p`, backslash-escaped: plain `cp` is aliased to `cp -i` and will
  hang waiting on an overwrite prompt.

---

## 8. Open questions

✅ **Closed 2026-08-17** (§1a): the rate source (vlookup on `BB44:BD55`), whether a
UI is wanted (no), the highlighting rule (none — manual, after the fact), the `SFSA`
placeholder (fixed at data entry), and who runs it (Johanna, monthly).

Still open:

- Which **header names** correspond to AU, AO–AS and AV–AZ on the *current* sheet?
  ⚠️ Not answerable from the 2022 file — those columns do not exist in it.
- What distinguishes the Center block from Eddy's Exploris block as a **rule**?
  Sophia has implemented something; it needs checking against July.
- Which field accounts for the **12 columns requested against the script's 11**?
  `Service Description` is the likeliest candidate (§1a).
- Does `fee/sample` (2022 column AB) still exist, and how does it relate to the
  `BB44:BD55` rate table?
- Which **tab** of the DATASETS LOG holds `BB44:BD55` — the current year's, or a
  separate one?
