# Metabolomics Center — Operations

Scripts for summarising Center use, accounting and billing. Separate from the
analysis pipeline: the pipeline turns raw data into customer deliverables, this
turns the **DATASETS LOG** into monthly recharge and usage reports.

⛔ **Code only. No data, no outputs.** These scripts emit fund-manager names,
e-mail addresses, postal addresses, Recharge IDs and dollar amounts. `.gitignore`
is deny-by-default with a source-extension allowlist, and generated `.csv` and
downloaded `.xlsx` are re-excluded on top of that. Do not widen it without
thinking about what becomes trackable.

## Layout

    monthly_and_yearly_report_2020-2022/   frozen originals — do not edit
                                           see its PROVENANCE.md
    (repo root)                            where the updated script will live

## The input

The **DATASETS LOG** is a Google Sheet with one tab per calendar year. A working
reader already exists at
`~/Dropbox/glab/perl/Rscripts/download googlesheet.R` — `googlesheets4`,
`as_sheets_id()` on the sheet URL, `sheet = format(Sys.Date(), "%Y")`. Reuse it
rather than writing another; the older `googlesheets` (`gs_`) package used by the
2020 scripts is retired.

## Where this is going

Johanna currently builds the monthly recharge sheet by hand, copying columns and
rows from the DATASETS LOG into an Excel template. The task is to bring the 2020–22
script back into service against the current sheet. What has changed since:

- rows are now chosen by the **Recharge Month** column, not by the run date
- columns must be resolved by **header name**; the old scripts index by position
  and their per-year offsets are four years stale
- rates and per-sample runtime are hard-coded 2020 constants and need to become
  inputs — `LCMS.method.length` is in the log and unused
- the report covers two blocks: Center sample sets and the sets run on the
  **Exploris**. The old scripts have no instrument split at all.

Full detail, including the four-generation lineage and the traps in each, is in
`monthly_and_yearly_report_2020-2022/PROVENANCE.md`.

## React + Plumber interface

The non-Shiny interface is split into `web/` (the React page Johanna opens)
and `api.R` (the Plumber service that runs the existing R report functions).
The page reads the live DATASETS LOG by default and accepts either a downloaded
Excel workbook or CSV as a backup. Excel uploads automatically use the tab named
for the selected year.

For local development, run `Rscript run_api.R`, then run `pnpm install` and
`pnpm dev` from `web/`. For monthly reports, choose the private monthly report
template and official S&S Bulk Import template in the browser. They are sent
with the request, used temporarily, and are not stored by the server.

For a private Google Sheet on a hosted server, set either
`GOOGLE_SERVICE_ACCOUNT_FILE` or `GOOGLE_SERVICE_ACCOUNT_JSON`, then share the
DATASETS LOG with that service account's email. Never commit the credential or
the templates. Set `RECHARGE_ALLOWED_ORIGIN` only when React is hosted on a
different origin from the API.

Production packaging and required secrets are documented in `DEPLOYMENT.md`.
The Docker build serves React and Plumber from one URL, so Johanna does not need
R or Node installed. It must be placed behind the lab/UCLA authentication layer.

Monthly charges are grouped by Lab + Service + Recharge ID + Affiliation +
Rate. The separate S&S download fills only columns B (service), C (quantity),
and H (Recharge ID) in the official template, exactly as Johanna described.
Internal charges missing a Recharge ID are listed on its `Needs review` tab rather
than silently inserted into the Finance upload grid.

## Working copy and clone

Edits happen in the Dropbox folder:

    ~/Dropbox/glab/perl/Rscripts - metabolomics center/center-operations/

and are copied to the clone before pushing:

    ~/Developer/GitHub/metabolomics-center-operations/

The clone therefore always equals the last pushed state, so a plain `diff` between
the two shows exactly what is unpushed. Copy with `\cp -p` (backslash-escaped:
plain `cp` is aliased to `cp -i` and will hang on an overwrite prompt).
