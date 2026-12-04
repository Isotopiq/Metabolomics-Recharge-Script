# met_ctr_monthly_yearly_reports.R
#
# Builds the Metabolomics Center's monthly and yearly recharge reports from
# the DATASETS LOG - replaces the manual copy-paste-into-Excel process and
# the 2020-2022 script archive (monthly_and_yearly_report_2020-2022/,
# PROVENANCE.md) with something that matches the current sheet layout.
#
# Reads DATASETS LOG either live from Google Sheets (load_datasets_log_live)
# or from a local CSV export (load_datasets_log) - build_report() and
# build_yearly_report() work the same either way. Three entry points:
#   build_report(source, template_path, month_name, year)   monthly
#   build_yearly_report(source, year)                        yearly rollup
#   repair_xlsx_drawing_refs(path)   post-save fixup, see its own docstring
#
# Shared by the Shiny app (app.R) and the CLI test script (test_generate.R).
#
# Column layout is referenced BY POSITION, not name, because "Service Date"
# appears twice in the header and name-only lookup would be ambiguous. This
# is fragile across years (confirmed: the 2022 tab has Lab at column A and
# Contact at column G, not B/L, and doesn't have the AO-AS/AV-AZ columns at
# all) - validate_headers() turns a layout mismatch into a loud, specific
# error instead of silently mis-mapped data. If a new year's tab has a
# different layout, update the COL_* constants below to match it.
#
# Deliberately NOT in this repo: DATASETS LOG exports, generated reports,
# and master_template.xlsx (it carries real external-user contact details
# in its "MISC info external users" sheet). Keep those on Box / local only -
# see the repo's own .gitignore and monthly_yearly_reports_project_summary.md.

suppressPackageStartupMessages({
  library(readr)
  library(dplyr)
  library(openxlsx)
})

# 1-based column positions in the DATASETS LOG CSV export
COL_LAB               <- 2
COL_SAMPLE_PREP_FLAG  <- 6
COL_CONTACT           <- 12
COL_MASS_SPEC         <- 16
COL_SERVICE_DATE_BILL <- 41   # the SECOND "Service Date" column (billing)
COL_SERVICE_DESC      <- 42
COL_AFFILIATION       <- 43
COL_QTY               <- 44
COL_FEE               <- 45
COL_NOTES             <- 46
COL_RECHARGE_MONTH    <- 47
COL_RECHARGE_ID       <- 48
COL_FUND_MANAGER      <- 49
COL_FUND_EMAIL        <- 50
COL_FUND_ADDRESS      <- 51
COL_FUND_PHONE        <- 52

MONTH_NAMES <- c("January", "February", "March", "April", "May", "June",
                  "July", "August", "September", "October", "November", "December")

EDDY_CONTACT      <- "Edmund Kapelczak"
EDDY_DISPLAY_NAME <- "Eddy Kapelczak"
EXTERNAL_LABEL    <- "external"

CURRENCY_FMT <- '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'

# ---- parsing helpers --------------------------------------------------

parse_money <- function(s) {
  s <- gsub("[$,]", "", trimws(s %||% ""))
  if (s == "") return(NA_real_)
  suppressWarnings(as.numeric(s))
}
`%||%` <- function(a, b) if (is.null(a) || is.na(a)) b else a

parse_date_safe <- function(s) {
  s <- trimws(s %||% "")
  if (s == "") return(as.Date(NA))
  d <- suppressWarnings(as.Date(s, format = "%m/%d/%Y"))
  if (is.na(d)) d <- suppressWarnings(as.Date(s, format = "%m/%d/%y"))
  if (is.na(d)) d <- suppressWarnings(as.Date(s, format = "%Y-%m-%d"))
  if (is.na(d) && grepl("^[0-9]+(\\.[0-9]+)?$", s)) {
    d <- suppressWarnings(as.Date(as.numeric(s), origin = "1899-12-30"))
  }
  d
}

col_at <- function(row, idx) {
  v <- row[[idx]]
  if (is.na(v)) "" else trimws(v)
}

# ---- DATASETS LOG loading ----------------------------------------------

# What header name must appear at each fixed column position. Columns are
# resolved by POSITION, not name, because "Service Date" appears twice in
# the real header - name-only lookup is ambiguous there. But per Tom's
# warning (confirmed against the 2022 tab, where Lab is column A and
# Contact is column G, not B and L), position drifts silently when a
# column is inserted. This check turns that silent drift into a loud,
# specific error instead of mis-mapped data.
EXPECTED_HEADERS <- c(
  "Lab" = COL_LAB,
  "Sample Prep" = COL_SAMPLE_PREP_FLAG,
  "Contact" = COL_CONTACT,
  "Mass Spec" = COL_MASS_SPEC,
  "Service Date" = COL_SERVICE_DATE_BILL,
  "Service Description" = COL_SERVICE_DESC,
  "Affiliation" = COL_AFFILIATION,
  "Notes" = COL_NOTES,
  "Recharge Month" = COL_RECHARGE_MONTH,
  "Recharge.ID" = COL_RECHARGE_ID,
  "Fund.Manager" = COL_FUND_MANAGER,
  "Fund.Manager.Phone" = COL_FUND_PHONE
)

validate_headers <- function(header) {
  problems <- character(0)
  for (name in names(EXPECTED_HEADERS)) {
    idx <- EXPECTED_HEADERS[[name]]
    actual <- trimws(if (idx <= length(header)) (header[idx] %||% "") else "")
    if (actual != name) {
      problems <- c(problems, sprintf("  - expected '%s' at column %d, found '%s'", name, idx, actual))
    }
  }
  if (length(problems) > 0) {
    stop(paste0(
      "DATASETS LOG column layout doesn't match what this script expects - ",
      "either this tab's layout has changed (a column was inserted/removed/",
      "renamed), or this is a different year's tab with a different layout ",
      "(confirmed true for 2022, where Lab is column A and Contact is column G).\n",
      paste(problems, collapse = "\n"),
      "\nColumns are resolved by fixed position (not name) because 'Service ",
      "Date' appears twice in the header, so name-only lookup would be ",
      "ambiguous. If the layout has genuinely changed, update the COL_* ",
      "constants at the top of this file to match."
    ))
  }
  invisible(TRUE)
}

# Older DATASETS LOG tabs have genuinely different schemas, not just shifted
# columns. Convert them into the current 52-column internal contract once at
# load time so the report builders can remain simple and the 2026 path stays
# unchanged. Legacy yearly reports use their service/run date because Recharge
# Month was only introduced in 2026.
normalize_legacy_layout <- function(header, raw, year) {
  clean <- trimws(ifelse(is.na(header), "", header))
  find_header <- function(candidates, occurrence = 1L, starts_with = FALSE) {
    for (candidate in candidates) {
      hits <- if (starts_with) which(startsWith(clean, candidate)) else which(clean == candidate)
      if (length(hits) >= occurrence) return(hits[occurrence])
    }
    NA_integer_
  }
  value <- function(i, idx) {
    if (is.na(idx) || idx > ncol(raw)) "" else col_at(raw[i, ], idx)
  }
  copy_col <- function(out, target, idx) {
    if (!is.na(idx) && idx <= ncol(raw)) out[[target]] <- as.character(raw[[idx]])
    out
  }

  idx_lab <- find_header(c("Lab", "PI Name"), starts_with = TRUE)
  idx_contact <- find_header(c("Contact", "Person"))
  idx_prep <- find_header("Sample Prep")
  idx_mass_spec <- find_header(c("Mass Spec", "Instrument"))
  service_dates <- which(clean == "Service Date")
  idx_date <- if (length(service_dates)) tail(service_dates, 1) else
    find_header("sample run date (started)")
  idx_desc <- find_header("Service Description")
  idx_code <- find_header("Recharge Code")
  idx_affiliation <- find_header("Affiliation")
  idx_external <- find_header("External")
  idx_qty <- find_header(c("# Samples/hours charged", "# Samples charged", "Number.Samples", "# samples"))
  idx_fee <- find_header(c("Fee/sample", "fee/sample"))
  idx_notes <- find_header(c("Reason for altered recharges", "Notes regarding fee", "Notes"))
  idx_recharge <- find_header(c("Recharge.ID", "Recharge ID"))
  idx_manager <- find_header(c("Fund.Manager", "Fund Manager"))
  idx_email <- find_header(c("Fund.Manager.Email", "Fund Manager Email"))
  idx_address <- find_header(c("Fund.Manager.Address", "Fund Manager Address"))
  idx_phone <- find_header(c("Fund.Manager.Phone", "Fund Manager Phone"))

  required <- c(Lab = idx_lab, Contact = idx_contact, `Service Date` = idx_date,
                Quantity = idx_qty, Recharge = idx_recharge)
  if (any(is.na(required))) {
    stop(sprintf("The %s DATASETS LOG tab is missing legacy fields needed for a yearly report: %s.",
                 year, paste(names(required)[is.na(required)], collapse = ", ")))
  }

  out <- as.data.frame(matrix("", nrow = nrow(raw), ncol = max(unname(EXPECTED_HEADERS))),
                       stringsAsFactors = FALSE)
  out <- copy_col(out, COL_LAB, idx_lab)
  out <- copy_col(out, COL_CONTACT, idx_contact)
  out <- copy_col(out, COL_SAMPLE_PREP_FLAG, idx_prep)
  out <- copy_col(out, COL_MASS_SPEC, idx_mass_spec)
  out <- copy_col(out, COL_SERVICE_DATE_BILL, idx_date)
  out <- copy_col(out, COL_SERVICE_DESC, idx_desc)
  out <- copy_col(out, COL_QTY, idx_qty)
  out <- copy_col(out, COL_NOTES, idx_notes)
  out <- copy_col(out, COL_RECHARGE_ID, idx_recharge)
  out <- copy_col(out, COL_FUND_MANAGER, idx_manager)
  out <- copy_col(out, COL_FUND_EMAIL, idx_email)
  out <- copy_col(out, COL_FUND_ADDRESS, idx_address)
  out <- copy_col(out, COL_FUND_PHONE, idx_phone)

  service_by_code <- c(
    SAMS = "Sample Prep_Simple", SAMC = "Sample Prep_Complex",
    LCMS = "LC_MS Only", UNLA = "LC-MS+Analysis_Full_Unlabeled",
    LABL = "LC-MS+Analysis_Full_Labeled", LIMI = "LC-MS+Analysis_Limited Panel",
    SHOR = "LC-MS_short+analysis", STAF = "LC-MS_Nonstandard (Staff-Run)",
    USER = "LC-MS_Nonstandard (User-Run)", ANLM = "Analysis_Limited Panel",
    CONS = "Consultation", CUST = "Custom Data Analysis"
  )
  for (i in seq_len(nrow(out))) {
    if (value(i, idx_desc) == "" && !is.na(idx_code)) {
      code <- toupper(value(i, idx_code))
      if (code %in% names(service_by_code)) out[i, COL_SERVICE_DESC] <- service_by_code[[code]]
    }
    if (!is.na(idx_affiliation)) {
      out[i, COL_AFFILIATION] <- value(i, idx_affiliation)
    } else if (!is.na(idx_external)) {
      ext <- tolower(value(i, idx_external))
      out[i, COL_AFFILIATION] <- if (ext %in% c("external", "yes", "y", "true", "1")) "external" else "UCLA"
    } else {
      out[i, COL_AFFILIATION] <- "UCLA"
    }
    if (!is.na(idx_fee)) out[i, COL_FEE] <- value(i, idx_fee)
    if (as.integer(year) <= 2022 && out[i, COL_FEE] == "" && value(i, idx_qty) != "") {
      # Exact historical model used by the archived scripts: 36 min/sample
      # times $100/hour, equivalent to $60 per sample.
      out[i, COL_FEE] <- "60"
      if (out[i, COL_SERVICE_DESC] == "") out[i, COL_SERVICE_DESC] <- "Legacy LC-MS recharge"
    }
  }
  attr(out, "legacy_layout") <- TRUE
  attr(out, "source_year") <- as.integer(year)
  canonical_header <- rep("", ncol(out))
  for (nm in names(EXPECTED_HEADERS)) canonical_header[EXPECTED_HEADERS[[nm]]] <- nm
  list(header = canonical_header, raw = out, legacy_layout = TRUE)
}

# Columns in the current (Recharge Month era) layout, found by header NAME.
# Positions drift whenever someone inserts a column (e.g. Nov 2026: a new
# Rscript column at AL pushed every billing column one to the right), so the
# fixed COL_* positions are only the internal contract. Billing columns are
# searched only to the right of "Service Description", which also resolves
# the duplicated "Service Date" header (the billing one is the last
# "Service Date" before "Service Description").
CURRENT_LAYOUT_ALIASES <- list(
  lab = c("Lab"), prep = c("Sample Prep"), contact = c("Contact"), mass_spec = c("Mass Spec"),
  affiliation = c("Affiliation"),
  qty = c("# Samples/hours charged", "# Samples/Hours charged", "# Samples charged", "# samples"),
  fee = c("Fee/sample"), notes = c("Notes"), month = c("Recharge Month"),
  recharge = c("Recharge.ID", "Recharge ID"), manager = c("Fund.Manager", "Fund Manager"),
  email = c("Fund.Manager.Email", "Fund Manager Email"),
  address = c("Fund.Manager.Address", "Fund Manager Address"),
  phone = c("Fund.Manager.Phone", "Fund Manager Phone")
)
CURRENT_LAYOUT_TARGET <- c(
  lab = COL_LAB, prep = COL_SAMPLE_PREP_FLAG, contact = COL_CONTACT, mass_spec = COL_MASS_SPEC,
  date = COL_SERVICE_DATE_BILL, desc = COL_SERVICE_DESC, affiliation = COL_AFFILIATION,
  qty = COL_QTY, fee = COL_FEE, notes = COL_NOTES, month = COL_RECHARGE_MONTH,
  recharge = COL_RECHARGE_ID, manager = COL_FUND_MANAGER, email = COL_FUND_EMAIL,
  address = COL_FUND_ADDRESS, phone = COL_FUND_PHONE
)

resolve_current_layout <- function(header) {
  norm <- function(x) tolower(gsub("[[:space:]]+", " ", trimws(ifelse(is.na(x), "", x))))
  h <- norm(header)
  first_match <- function(candidates, after = 0L) {
    for (candidate in norm(candidates)) {
      hits <- which(h == candidate)
      hits <- hits[hits > after]
      if (length(hits)) return(hits[1])
    }
    NA_integer_
  }
  idx <- integer(0)
  desc <- first_match("Service Description")
  idx["desc"] <- desc
  dates <- which(h == "service date")
  dates <- if (is.na(desc)) dates else dates[dates < desc]
  idx["date"] <- if (length(dates)) tail(dates, 1) else NA_integer_
  for (key in c("lab", "prep", "contact", "mass_spec")) idx[key] <- first_match(CURRENT_LAYOUT_ALIASES[[key]])
  anchor <- if (is.na(desc)) 0L else desc
  for (key in setdiff(names(CURRENT_LAYOUT_ALIASES), c("lab", "prep", "contact", "mass_spec"))) {
    idx[key] <- first_match(CURRENT_LAYOUT_ALIASES[[key]], after = anchor)
  }
  idx
}

# Rebuild the current-layout tab into the fixed internal column contract.
# The original columns are appended after it unchanged, so anything located
# by searching (the rate table near row 43) is still found.
remap_current_layout <- function(header, raw, idx) {
  width <- max(CURRENT_LAYOUT_TARGET)
  out <- as.data.frame(matrix("", nrow = nrow(raw), ncol = width), stringsAsFactors = FALSE)
  canonical_header <- rep("", width)
  for (nm in names(EXPECTED_HEADERS)) canonical_header[EXPECTED_HEADERS[[nm]]] <- nm
  for (key in names(CURRENT_LAYOUT_TARGET)) {
    source_col <- idx[[key]]
    if (!is.na(source_col) && source_col <= ncol(raw)) {
      out[[CURRENT_LAYOUT_TARGET[[key]]]] <- as.character(raw[[source_col]])
    }
  }
  out[is.na(out)] <- ""
  combined <- cbind(out, as.data.frame(raw, stringsAsFactors = FALSE))
  names(combined) <- NULL
  list(header = c(canonical_header, as.character(header)), raw = combined, legacy_layout = FALSE)
}

prepare_loaded_log <- function(header, raw, year = NA_integer_) {
  current <- tryCatch({ validate_headers(header); TRUE }, error = function(e) FALSE)
  if (current) return(list(header = header, raw = raw, legacy_layout = FALSE))
  # Current-era tab whose columns have moved: resolve by header name.
  idx <- resolve_current_layout(header)
  if (!is.na(idx[["month"]])) {
    required <- c(Lab = "lab", Contact = "contact", `Service Date` = "date",
                  `Service Description` = "desc", `# Samples/hours charged` = "qty",
                  `Fee/sample` = "fee", `Recharge Month` = "month", `Recharge.ID` = "recharge")
    missing <- names(required)[is.na(idx[unname(required)])]
    if (length(missing)) {
      stop(sprintf(paste0(
        "The DATASETS LOG tab has a Recharge Month column, but these billing columns ",
        "could not be found by name: %s. Check that their header text in row 1 has not ",
        "been renamed."), paste(missing, collapse = ", ")))
    }
    message("DATASETS LOG columns have moved since the script was written; ",
            "resolved them by header name.")
    return(remap_current_layout(header, raw, idx))
  }
  if (is.na(year)) validate_headers(header)
  normalize_legacy_layout(header, raw, year)
}

#' Load DATASETS LOG from a local CSV export.
#' @return list(header = character vector, raw = data frame with NO header
#'   row of its own, i.e. raw row i is CSV/sheet row i+1)
load_datasets_log <- function(csv_path) {
  header_row <- read_csv(csv_path, col_names = FALSE, col_types = cols(.default = "c"),
                          n_max = 1, na = character())
  header <- as.character(unlist(header_row[1, ]))
  raw <- read_csv(csv_path, col_names = FALSE, col_types = cols(.default = "c"),
                   skip = 1, na = character())
  prepare_loaded_log(header, raw)
}

#' Load a downloaded DATASETS LOG Excel workbook using its calendar-year tab.
load_datasets_log_excel <- function(xlsx_path, year) {
  sheet <- as.character(year)
  available <- openxlsx::getSheetNames(xlsx_path)
  if (!sheet %in% available) {
    stop(sprintf("The Excel backup has no tab named '%s'. Available tabs: %s",
                 sheet, paste(available, collapse = ", ")))
  }
  df <- openxlsx::read.xlsx(
    xlsx_path, sheet = sheet, colNames = FALSE,
    skipEmptyRows = FALSE, skipEmptyCols = FALSE, detectDates = TRUE
  )
  if (nrow(df) < 2) stop(sprintf("The '%s' tab in the Excel backup is empty.", sheet))
  header <- as.character(unlist(df[1, ], use.names = FALSE))
  raw <- as.data.frame(df[-1, , drop = FALSE], stringsAsFactors = FALSE)
  names(raw) <- NULL
  prepare_loaded_log(header, raw, as.integer(year))
}

#' Load DATASETS LOG live from Google Sheets - one tab per calendar year.
#' Requires one-time interactive auth the first time it's run on a machine
#' (googlesheets4::gs4_auth()); after that it's silent.
#' @param sheet_url the DATASETS LOG Google Sheet URL (or its ID)
#' @param year which year-tab to read, e.g. 2026
load_datasets_log_live <- function(sheet_url, year) {
  sheet_id <- sub(".*?/spreadsheets/d/([^/]+).*", "\\1", trimws(sheet_url))
  if (sheet_id == trimws(sheet_url) || sheet_id == "") {
    stop("The Google Sheet URL is not recognized. Paste the complete DATASETS LOG URL.")
  }
  service_account_file <- Sys.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", "")
  service_account_json <- Sys.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "")
  if (nzchar(service_account_file) || nzchar(service_account_json)) {
    if (!requireNamespace("googlesheets4", quietly = TRUE)) {
      stop("Package 'googlesheets4' is required for service-account access.")
    }
    auth_file <- service_account_file
    cleanup_auth <- FALSE
    if (!nzchar(auth_file)) {
      auth_file <- tempfile(fileext = ".json")
      writeLines(service_account_json, auth_file, useBytes = TRUE)
      cleanup_auth <- TRUE
    }
    if (cleanup_auth) on.exit(unlink(auth_file), add = TRUE)
    googlesheets4::gs4_auth(path = auth_file)
    df <- tryCatch(
      googlesheets4::read_sheet(
        googlesheets4::as_sheets_id(sheet_id), sheet = as.character(year),
        col_names = FALSE, col_types = "c", na = character()
      ),
      error = function(e) stop(
        "Could not read the selected year tab with the configured Google account. ",
        "Confirm the sheet is shared with the service-account email. Details: ",
        conditionMessage(e)
      )
    )
  } else {
    export_url <- sprintf(
      "https://docs.google.com/spreadsheets/d/%s/gviz/tq?tqx=out:csv&sheet=%s",
      sheet_id, utils::URLencode(as.character(year), reserved = TRUE)
    )
    df <- tryCatch(
      readr::read_csv(export_url, col_names = FALSE,
                      col_types = readr::cols(.default = "c"),
                      na = character(), show_col_types = FALSE),
      error = function(e) stop(
        "Could not read the selected year tab from DATASETS LOG. ",
        "For a private sheet, configure a Google service account and share the sheet with it. ",
        "Details: ", conditionMessage(e)
      )
    )
  }
  header <- as.character(unlist(df[1, ]))
  raw <- as.data.frame(df[-1, ], stringsAsFactors = FALSE)
  names(raw) <- NULL
  prepare_loaded_log(header, raw, as.integer(year))
}

# ---- rate table + description inference --------------------------------

# DATASETS LOG's own rate reference table (per Johanna: "the rate is taken
# from the DATASETS LOG (table area BB44:BD55) using a vlookup formula";
# in practice it's BB:BE - desc/unit/breakeven/external(OH) - one column
# further right than she said, columns auto-detected below rather than
# hardcoded so this keeps working if she adds/moves columns). This is the
# SOURCE OF TRUTH for rates going forward - whatever she edits there is
# picked up on the next report run, no template update needed.
RATE_TABLE_HEADER_ROW <- 43
RATE_TABLE_FIRST_ROW <- 44
RATE_TABLE_LAST_ROW <- 55

# "External Rate (OH+MU)" is NOT present in the DATASETS LOG live table -
# only shown in the printed reference block at the top of the report. No
# live source for it was identified, so it's carried forward from the last
# known template values, keyed by service description. If Johanna starts
# maintaining it somewhere, point this at that range instead.
EXT_OHMU_STATIC <- c(
  "Sample Prep_Simple" = 34, "Sample Prep_Complex" = 45, "LC_MS Only" = 109,
  "LC-MS+Analysis_Full_Unlabeled" = 165, "LC-MS+Analysis_Full_Labeled" = 185,
  "LC-MS+Analysis_Limited Panel" = 151, "LC-MS_short+analysis" = 120,
  "LC-MS_Nonstandard (Staff-Run)" = 153, "LC-MS_Nonstandard (User-Run)" = 110,
  "Analysis_Limited Panel" = 33, "Consultation" = 222, "Custom Data Analysis" = 221
)

default_rate_table <- function() {
  data.frame(
    desc = names(EXT_OHMU_STATIC),
    unit = c("Per Sample", "Per Sample", "Per Sample", "Per Sample", "Per Sample",
             "Per Sample", "Per Sample", "Hourly", "Hourly", "Per Sample",
             "Hourly", "Hourly"),
    breakeven = c(18, 24, 58, 88, 99, 81, 64, 82, 59, 18, 118, 118),
    ext_oh = c(25, 34, 80, 122, 137, 112, 89, 113, 81, 25, 164, 163),
    ext_ohmu = unname(EXT_OHMU_STATIC), stringsAsFactors = FALSE
  )
}

load_rate_table_live <- function(raw) {
  find_col <- function(target_header) {
    hdr_row <- raw[RATE_TABLE_HEADER_ROW - 1, ]  # -1: raw has no header row of its own
    hit <- which(sapply(hdr_row, function(x) trimws(x %||% "")) == target_header)
    if (length(hit) == 0) stop(sprintf("Could not find '%s' column near BB43 in DATASETS LOG - has the rate table moved?", target_header))
    hit[1]
  }
  col_desc <- find_col("Product/Service Description")
  col_unit <- col_desc + 1
  col_breakeven <- col_desc + 2
  col_extoh <- col_desc + 3

  n <- RATE_TABLE_LAST_ROW - RATE_TABLE_FIRST_ROW + 1
  desc <- character(n); unit <- character(n); breakeven <- numeric(n); ext_oh <- numeric(n)
  for (i in seq_len(n)) {
    sheet_row <- RATE_TABLE_FIRST_ROW + i - 1  # 44..55
    r <- sheet_row - 1  # raw has no header row of its own
    desc[i] <- col_at(raw[r, ], col_desc)
    unit[i] <- col_at(raw[r, ], col_unit)
    breakeven[i] <- parse_money(col_at(raw[r, ], col_breakeven))
    ext_oh[i] <- parse_money(col_at(raw[r, ], col_extoh))
  }
  # DATASETS LOG's live table suffixes hourly services with "_Hourly";
  # the printed report block traditionally shows the bare name, and
  # prefix-matching in canonical_description() still recognizes the
  # suffixed raw values fine either way, so strip it here once.
  desc <- sub("_Hourly$", "", desc)
  df <- data.frame(desc = desc, unit = unit, breakeven = breakeven, ext_oh = ext_oh,
                    stringsAsFactors = FALSE)
  df <- df[df$desc != "", ]
  df$ext_ohmu <- unname(EXT_OHMU_STATIC[df$desc])
  df
}

canonical_description <- function(raw_desc, fee, rate_table, sample_prep_marker = FALSE) {
  raw <- trimws(raw_desc %||% "")
  known_sorted <- rate_table$desc[order(-nchar(rate_table$desc))]
  for (nm in known_sorted) {
    if (raw == nm || startsWith(raw, nm)) {
      return(list(desc = raw, inferred = FALSE, ambiguous = FALSE))
    }
  }
  candidates <- character(0)
  if (!is.na(fee)) {
    for (i in seq_len(nrow(rate_table))) {
      for (col_val in c(rate_table$breakeven[i], rate_table$ext_oh[i], rate_table$ext_ohmu[i])) {
        if (!is.na(col_val) && abs(col_val - fee) < 0.005) {
          candidates <- c(candidates, rate_table$desc[i])
        }
      }
    }
  }
  candidates <- unique(candidates)
  if (length(candidates) > 1 && sample_prep_marker) {
    prep_only <- candidates[startsWith(candidates, "Sample Prep")]
    if (length(prep_only) > 0) candidates <- prep_only
  } else if (length(candidates) > 1 && !sample_prep_marker) {
    non_prep <- candidates[!startsWith(candidates, "Sample Prep")]
    if (length(non_prep) > 0) candidates <- non_prep
  }
  if (length(candidates) == 1) {
    return(list(desc = candidates[1], inferred = TRUE, ambiguous = FALSE))
  }
  list(desc = if (raw == "") "NEEDS REVIEW" else raw, inferred = TRUE, ambiguous = TRUE)
}

# ---- filtering / grouping ------------------------------------------------

#' DATASETS LOG's Recharge Month column mixes full names ("July") and
#' 3-letter abbreviations ("Jan", "Feb", "Mar") for different rows -
#' confirmed by inspection, not a hypothetical: the 2026 tab has both
#' "July" (45 rows) and "Jan"/"Feb"/"Mar" (33/43/32 rows). Matching against
#' only one form would silently return zero rows for whichever months use
#' the other. Normalizes either form to the canonical full name; returns NA
#' for anything that isn't a recognizable month (typos like "Fab", or
#' explicit non-month markers like "n.a." / "no charge" / "NA; already
#' charged in Feb" - all observed in the live data).
MONTH_ABBREV <- substr(MONTH_NAMES, 1, 3)
normalize_month <- function(s) {
  s <- tolower(trimws(s %||% ""))
  if (s == "") return(NA_character_)
  idx <- match(s, tolower(MONTH_NAMES))
  if (!is.na(idx)) return(MONTH_NAMES[idx])
  idx <- match(s, tolower(MONTH_ABBREV))
  if (!is.na(idx)) return(MONTH_NAMES[idx])
  NA_character_
}

filter_month <- function(raw, month_name, year) {
  target <- normalize_month(month_name)
  if (is.na(target)) stop(sprintf("'%s' is not a recognized month name.", month_name))
  keep <- rep(FALSE, nrow(raw))
  for (i in seq_len(nrow(raw))) {
    rm_val <- normalize_month(col_at(raw[i, ], COL_RECHARGE_MONTH))
    if (is.na(rm_val) || rm_val != target) next
    d <- parse_date_safe(col_at(raw[i, ], COL_SERVICE_DATE_BILL))
    if (!is.na(d) && format(d, "%Y") != as.character(year)) next
    keep[i] <- TRUE
  }
  raw[keep, , drop = FALSE]
}

split_sections <- function(month_rows) {
  contact <- sapply(seq_len(nrow(month_rows)), function(i) col_at(month_rows[i, ], COL_CONTACT))
  is_eddy <- contact == EDDY_CONTACT
  list(main = month_rows[!is_eddy, , drop = FALSE], expl = month_rows[is_eddy, , drop = FALSE])
}

group_by_lab_stable <- function(df) {
  if (nrow(df) == 0) return(df)
  labs <- sapply(seq_len(nrow(df)), function(i) col_at(df[i, ], COL_LAB))
  rnk <- match(labs, unique(labs))
  df[order(rnk), , drop = FALSE]
}

sort_by_pi_last_name <- function(df) {
  if (nrow(df) == 0) return(df)
  labs <- vapply(seq_len(nrow(df)), function(i) col_at(df[i, ], COL_LAB), character(1))
  dates <- vapply(seq_len(nrow(df)), function(i) {
    as.character(parse_date_safe(col_at(df[i, ], COL_SERVICE_DATE_BILL)))
  }, character(1))
  df[order(vapply(labs, pi_code, character(1)), labs, dates), , drop = FALSE]
}

sort_chronological <- function(df) {
  if (nrow(df) == 0) return(df)
  dates <- sapply(seq_len(nrow(df)), function(i) as.character(parse_date_safe(col_at(df[i, ], COL_SERVICE_DATE_BILL))))
  df[order(dates), , drop = FALSE]
}

# ---- workbook building ---------------------------------------------------

#' openxlsx has a known quirk: on some inputs it re-emits a relationship to
#' a drawing/vmlDrawing part it never actually writes, which makes the
#' saved file unreadable by other tools (Excel is often lenient about it,
#' but not everything is). This repairs a saved file in place by removing
#' any relationship that points at a part not actually present in the
#' archive, and the matching <drawing>/<legacyDrawing> reference in the
#' worksheet XML. Safe to call on any xlsx; it's a no-op if nothing is wrong.
repair_xlsx_drawing_refs <- function(path) {
  tmpdir <- tempfile("xlsxrepair")
  dir.create(tmpdir)
  on.exit(unlink(tmpdir, recursive = TRUE), add = TRUE)
  utils::unzip(path, exdir = tmpdir)
  # Store a computed value next to every formula we can evaluate, so totals
  # show in previews and viewers that do not recalculate (see below).
  changed <- fill_formula_values(tmpdir)
  rels_files <- list.files(file.path(tmpdir, "xl", "worksheets", "_rels"),
                            pattern = "\\.rels$", full.names = TRUE)
  for (full in rels_files) {
    content <- paste(readLines(full, warn = FALSE), collapse = "")
    rels <- regmatches(content, gregexpr('<Relationship [^>]*/>', content))[[1]]
    removed_ids <- character(0)
    for (rel in rels) {
      target <- sub('.*Target="([^"]+)".*', '\\1', rel)
      id <- sub('.*Id="([^"]+)".*', '\\1', rel)
      if (grepl("drawings/", target)) {
        resolved <- file.path(tmpdir, "xl", sub("^\\.\\./", "", target))
        if (!file.exists(resolved)) {
          removed_ids <- c(removed_ids, id)
          content <- sub(rel, "", content, fixed = TRUE)
          changed <- TRUE
        }
      }
    }
    if (length(removed_ids) > 0) {
      writeLines(content, full)
      sheet_xml <- sub("^(.*)_rels/(sheet[0-9]+)\\.xml\\.rels$", "\\1\\2.xml", full)
      if (file.exists(sheet_xml)) {
        sc <- paste(readLines(sheet_xml, warn = FALSE), collapse = "")
        for (rid in removed_ids) {
          sc <- gsub(sprintf('<drawing r:id="%s"\\s*/>', rid), '', sc)
          sc <- gsub(sprintf('<legacyDrawing r:id="%s"\\s*/>', rid), '', sc)
        }
        writeLines(sc, sheet_xml)
      }
    }
  }
  if (changed) {
    old_wd <- getwd()
    setwd(tmpdir)
    zip_out <- tempfile(fileext = ".xlsx")
    utils::zip(zip_out, files = list.files(".", recursive = TRUE, all.files = TRUE, no.. = TRUE),
               flags = "-rq")
    setwd(old_wd)
    file.copy(zip_out, path, overwrite = TRUE)
    unlink(zip_out)
  }
  invisible(changed)
}

# ---- cached formula values ------------------------------------------------
#
# openxlsx writes formulas without a stored result. Excel on a desktop
# recalculates them on open, but Gmail/Outlook attachment previews, macOS
# Quick Look, phones and some viewers show those cells as blank - which made
# the report's per-row Cost and the subtotal/total rows look missing. After
# saving, evaluate the formulas this script writes (products, SUM, SUMIF and
# +/- combinations of them on the same sheet) and store each result as the
# cell's cached value. Formulas we cannot evaluate (e.g. template lookups) are
# left exactly as they are. The workbook is also flagged so Excel
# recalculates everything on open.

.xml_unescape <- function(x) {
  x <- gsub("&lt;", "<", x, fixed = TRUE); x <- gsub("&gt;", ">", x, fixed = TRUE)
  x <- gsub("&quot;", "\"", x, fixed = TRUE); x <- gsub("&apos;", "'", x, fixed = TRUE)
  gsub("&amp;", "&", x, fixed = TRUE)
}

.col_to_num <- function(letters) {
  n <- 0
  for (ch in strsplit(letters, "")[[1]]) n <- n * 26 + (utf8ToInt(ch) - 64)
  n
}

.num_to_col <- function(n) {
  out <- ""
  while (n > 0) { m <- (n - 1) %% 26; out <- paste0(intToUtf8(65 + m), out); n <- (n - 1) %/% 26 }
  out
}

.read_shared_strings <- function(dir) {
  f <- file.path(dir, "xl", "sharedStrings.xml")
  if (!file.exists(f)) return(character(0))
  x <- paste(readLines(f, warn = FALSE, encoding = "UTF-8"), collapse = "")
  items <- regmatches(x, gregexpr("<si>.*?</si>", x))[[1]]
  vapply(items, function(si) {
    ts <- regmatches(si, gregexpr("<t[^>]*>(.*?)</t>", si))[[1]]
    .xml_unescape(paste(sub("<t[^>]*>(.*?)</t>", "\\1", ts), collapse = ""))
  }, character(1), USE.NAMES = FALSE)
}

# Evaluate one formula against a named list of cell values; NULL if the
# formula uses anything outside the supported subset or a referenced
# formula is not computed yet.
.eval_formula <- function(formula, cells) {
  ref_value <- function(ref) {
    ref <- gsub("$", "", ref, fixed = TRUE)
    v <- cells[[ref]]
    if (is.null(v)) return(0)              # empty cell
    if (is.list(v) && isTRUE(v$pending)) stop("pending")
    v
  }
  range_refs <- function(rng) {
    rng <- gsub("$", "", rng, fixed = TRUE)
    m <- regmatches(rng, regexec("^([A-Z]+)([0-9]+):([A-Z]+)([0-9]+)$", rng))[[1]]
    if (length(m) != 5) stop("unsupported range")
    cols <- .col_to_num(m[2]):.col_to_num(m[4]); rows <- as.integer(m[3]):as.integer(m[5])
    as.vector(outer(vapply(cols, .num_to_col, character(1)), rows, paste0))
  }
  as_num <- function(v) if (is.numeric(v)) v else 0   # text counts as 0, like SUM
  matches <- function(v, crit) {
    neg <- startsWith(crit, "<>"); if (neg) crit <- substring(crit, 3)
    text <- tolower(if (is.numeric(v)) format(v) else as.character(v))
    pattern <- paste0("^", gsub("\\*", ".*", gsub("([.|()^${}+?\\[\\]\\\\])", "\\\\\\1", tolower(crit))), "$")
    hit <- grepl(pattern, text)
    if (neg) !hit else hit
  }
  term_value <- function(term) {
    term <- trimws(term)
    if (grepl("^[0-9.]+$", term)) return(as.numeric(term))
    if (grepl("^\\$?[A-Z]+\\$?[0-9]+$", term)) {
      v <- ref_value(term)
      if (!is.numeric(v)) stop("text reference")   # e.g. =B5 copying a label
      return(v)
    }
    m <- regmatches(term, regexec("^SUM\\(([^,()]+)\\)$", term))[[1]]
    if (length(m) == 2) return(sum(vapply(range_refs(m[2]), function(r) as_num(ref_value(r)), numeric(1))))
    m <- regmatches(term, regexec('^SUMIF\\(([^,()]+),"([^"]*)",([^,()]+)\\)$', term))[[1]]
    if (length(m) == 4) {
      crit_cells <- range_refs(m[2]); sum_cells <- range_refs(m[4])
      if (length(crit_cells) != length(sum_cells)) stop("unsupported")
      total <- 0
      for (i in seq_along(crit_cells)) {
        cv <- ref_value(crit_cells[i])
        if (matches(cv, m[3])) total <- total + as_num(ref_value(sum_cells[i]))
      }
      return(total)
    }
    stop("unsupported")
  }
  # split on top-level + and - (outside quotes/parentheses), then on *
  split_top <- function(expr, ops) {
    parts <- character(0); signs <- character(0); depth <- 0; quote <- FALSE; cur <- ""; sign <- "+"
    for (ch in strsplit(expr, "")[[1]]) {
      if (ch == '"') quote <- !quote
      if (!quote && ch == "(") depth <- depth + 1
      if (!quote && ch == ")") depth <- depth - 1
      if (!quote && depth == 0 && ch %in% ops) {
        parts <- c(parts, cur); signs <- c(signs, sign); sign <- ch; cur <- ""
      } else cur <- paste0(cur, ch)
    }
    list(parts = c(parts, cur), signs = c(signs, sign))
  }
  tryCatch({
    sums <- split_top(sub("^=", "", formula), c("+", "-"))
    total <- 0
    for (i in seq_along(sums$parts)) {
      if (!nzchar(trimws(sums$parts[i]))) { if (i == 1) next else stop("unsupported") }
      prod <- split_top(sums$parts[i], "*")
      value <- prod(vapply(prod$parts, term_value, numeric(1)))
      total <- if (sums$signs[i] == "-") total - value else total + value
    }
    total
  }, error = function(e) NULL)
}

fill_formula_values <- function(dir) {
  wb_xml <- file.path(dir, "xl", "workbook.xml")
  # Only for workbooks whose formulas this script writes itself (the
  # recharge report). Templates with links to other workbooks (the S&S
  # Bulk Import) keep their own formulas and cached values untouched.
  if (file.exists(wb_xml) &&
      grepl("<externalReferences", paste(readLines(wb_xml, warn = FALSE), collapse = ""), fixed = TRUE)) {
    return(FALSE)
  }
  shared <- .read_shared_strings(dir)
  sheets <- list.files(file.path(dir, "xl", "worksheets"), pattern = "^sheet[0-9]+\\.xml$", full.names = TRUE)
  any_filled <- FALSE
  for (f in sheets) {
    x <- paste(readLines(f, warn = FALSE, encoding = "UTF-8"), collapse = "")
    cell_tags <- regmatches(x, gregexpr('<c r="[A-Z]+[0-9]+"[^>]*?(/>|>.*?</c>)', x))[[1]]
    if (!length(cell_tags) || !any(grepl("<f>", cell_tags, fixed = TRUE))) next
    cells <- list(); formulas <- list()
    for (tag in cell_tags) {
      ref <- sub('^<c r="([A-Z]+[0-9]+)".*$', "\\1", tag)
      fm <- regmatches(tag, regexec("<f>(.*?)</f>", tag))[[1]]
      if (length(fm) == 2) { formulas[[ref]] <- .xml_unescape(fm[2]); cells[[ref]] <- list(pending = TRUE); next }
      v <- regmatches(tag, regexec("<v>(.*?)</v>", tag))[[1]]
      is_text <- grepl(' t="s"', tag, fixed = TRUE)
      inline <- regmatches(tag, regexec("<is><t[^>]*>(.*?)</t></is>", tag))[[1]]
      if (length(v) == 2) {
        cells[[ref]] <- if (is_text) shared[as.integer(v[2]) + 1] else suppressWarnings(as.numeric(v[2]))
      } else if (length(inline) == 2) cells[[ref]] <- .xml_unescape(inline[2])
    }
    values <- list()
    for (pass in 1:20) {
      progress <- FALSE
      for (ref in setdiff(names(formulas), names(values))) {
        val <- .eval_formula(formulas[[ref]], cells)
        if (!is.null(val) && is.finite(val)) { values[[ref]] <- val; cells[[ref]] <- val; progress <- TRUE }
      }
      if (!progress) break
    }
    if (!length(values)) next
    for (ref in names(values)) {
      pattern <- sprintf('<c r="%s"([^>]*?)>(<f>.*?</f>)(<v>.*?</v>)?</c>', ref)
      val <- formatC(values[[ref]], digits = 15, format = "g")
      replacement <- sprintf('<c r="%s"\\1>\\2<v>%s</v></c>', ref, trimws(val))
      x <- sub(pattern, replacement, x, perl = TRUE)
      x <- sub(sprintf('<c r="%s"([^>]*?) t="(str|s|inlineStr)"', ref), sprintf('<c r="%s"\\1', ref), x, perl = TRUE)
    }
    writeLines(x, f, useBytes = TRUE)
    any_filled <- TRUE
  }
  if (any_filled && file.exists(wb_xml)) {
    w <- paste(readLines(wb_xml, warn = FALSE, encoding = "UTF-8"), collapse = "")
    if (!grepl("<externalReferences", w, fixed = TRUE)) {
      if (grepl("<calcPr", w, fixed = TRUE)) {
        if (!grepl("fullCalcOnLoad", w, fixed = TRUE)) w <- sub("<calcPr", '<calcPr fullCalcOnLoad="1"', w, fixed = TRUE)
      } else if (grepl("</definedNames>", w, fixed = TRUE)) {
        w <- sub("</definedNames>", '</definedNames><calcPr fullCalcOnLoad="1"/>', w, fixed = TRUE)
      } else {
        w <- sub("</sheets>", '</sheets><calcPr fullCalcOnLoad="1"/>', w, fixed = TRUE)
      }
      writeLines(w, wb_xml, useBytes = TRUE)
    }
  }
  any_filled
}

#' Split rows into (valid, excluded). A row is excluded - and reported, not
#' silently dropped - if its # Samples/hours or Fee/sample doesn't parse as
#' a number. Carrying an excluded row through as a $0 charge would be a
#' silent billing error; this is the current version of the 2020 note
#' "need to output not included lines, for manual double checking", and
#' the gen-3/4 "cut lines" / "uncut lines" pair of outputs.
partition_valid_rows <- function(month_rows) {
  if (nrow(month_rows) == 0) {
    return(list(valid = month_rows, excluded = month_rows[0, , drop = FALSE], reasons = character(0)))
  }
  reasons <- character(nrow(month_rows))
  ok <- rep(TRUE, nrow(month_rows))
  for (i in seq_len(nrow(month_rows))) {
    qty <- parse_money(col_at(month_rows[i, ], COL_QTY))
    fee <- parse_money(col_at(month_rows[i, ], COL_FEE))
    bad <- character(0)
    if (is.na(qty)) bad <- c(bad, sprintf("# Samples/hours ('%s') is not a number", col_at(month_rows[i, ], COL_QTY)))
    if (is.na(fee)) bad <- c(bad, sprintf("Fee/sample ('%s') is not a number", col_at(month_rows[i, ], COL_FEE)))
    if (length(bad) > 0) {
      ok[i] <- FALSE
      reasons[i] <- paste(bad, collapse = "; ")
    }
  }
  list(valid = month_rows[ok, , drop = FALSE],
       excluded = month_rows[!ok, , drop = FALSE],
       reasons = reasons[!ok])
}

#' Group rows for the S&S Recharge_Bulk Import sheet, per Johanna
#' (2026-08-18): "If there are multiple sample sets for a lab with the same
#' service (and thus the same $ charge), then I sum the number of samples
#' for that lab. This is what the highlighting indicates." Grouping key is
#' (Lab, resolved Service Description, Recharge ID, Affiliation, Rate).
#' Recharge ID is essential: Johanna confirmed on 2026-09-03 that one lab
#' may use two IDs and only rows sharing the same ID may be summed.
#' The official S&S template is filled separately below. Johanna confirmed
#' that only its columns B, C, and H are entered manually.
build_bulk_import_table <- function(rows_with_desc) {
  if (nrow(rows_with_desc) == 0) return(rows_with_desc)
  key <- paste(rows_with_desc$lab, rows_with_desc$desc, rows_with_desc$recharge_id,
               rows_with_desc$affiliation, rows_with_desc$fee, sep = "")
  agg <- data.frame(
    Lab = rows_with_desc$lab, Service = rows_with_desc$desc,
    Affiliation = rows_with_desc$affiliation, Samples = rows_with_desc$qty,
    Rate = rows_with_desc$fee, Cost = rows_with_desc$qty * rows_with_desc$fee,
    Notes = rows_with_desc$notes,
    Recharge = rows_with_desc$recharge_id, FundManager = rows_with_desc$fund_manager,
    FundManagerEmail = rows_with_desc$fund_email, key = key,
    stringsAsFactors = FALSE
  )
  out <- agg %>%
    group_by(key) %>%
    summarise(
      Lab = dplyr::first(Lab), Service = dplyr::first(Service),
      Affiliation = dplyr::first(Affiliation), Samples = sum(Samples),
      Rate = dplyr::first(Rate), Cost = sum(Cost),
      Notes = paste(unique(Notes[nzchar(trimws(Notes))]), collapse = "; "),
      Recharge = dplyr::first(Recharge), FundManager = dplyr::first(FundManager),
      FundManagerEmail = dplyr::first(FundManagerEmail),
      .groups = "drop"
    ) %>%
    select(-key)
  out <- as.data.frame(out)
  out$PI <- vapply(out$Lab, pi_code, character(1))
  out <- out[order(out$PI, out$Service, out$Recharge),
             c("Lab", "PI", "Service", "Affiliation", "Samples", "Rate", "Cost",
               "Notes", "Recharge", "FundManager", "FundManagerEmail"), drop = FALSE]
  rownames(out) <- NULL
  out
}

# First six letters of the PI's last name, as requested for the S&S template.
pi_code <- function(lab) {
  value <- trimws(sub(",.*$", "", lab %||% ""))
  words <- strsplit(value, "\\s+")[[1]]
  last <- if (length(words)) tail(words, 1) else ""
  substr(toupper(gsub("[^A-Za-z]", "", last)), 1, 6)
}

is_teslaa_lab <- function(lab) grepl("teslaa", lab %||% "", ignore.case = TRUE)

# Names in the Finance template differ slightly from the DATASETS LOG names.
# Keep this translation explicit so its INDEX/MATCH rate formulas resolve.
bulk_template_service_name <- function(service) {
  value <- sub("_Hourly$", "", service)
  value <- sub("^LC-MS_short\\+analysis", "LC_MS+Analysis_short+analysis", value)
  value <- sub("^LC-MS_Nonstandard", "LC_MS+Analysis_Nonstandard", value)
  sub("^LC-MS", "LC_MS", value)
}

#' Fill the official S&S Recharge_Bulk Import template from grouped rows.
#' Only non-external charges belong in this UCLA internal bulk import.
#' Per Johanna, only B (service), C (quantity), and H (Recharge ID) are filled.
#' Rows missing a Recharge ID remain visible in the grid and are also listed on
#' a review tab so no charge is silently omitted.
build_ss_bulk_import_workbook <- function(bulk_import, template_path, month_name, year,
                                          rate_table = NULL) {
  if (!file.exists(template_path)) stop("The S&S Bulk Import template is not configured on this server.")
  wb <- loadWorkbook(template_path)
  sheet <- "Recharge Template"
  internal <- bulk_import[tolower(trimws(bulk_import$Affiliation)) != EXTERNAL_LABEL, , drop = FALSE]
  upload <- internal
  recharge_values <- ifelse(is.na(upload$Recharge), "", as.character(upload$Recharge))
  missing_recharge <- !nzchar(trimws(gsub("\u00a0", " ", recharge_values)))
  review <- upload[missing_recharge, , drop = FALSE]
  max_rows <- 40L
  if (nrow(upload) > max_rows) stop(sprintf("The S&S template has room for %d charges, but this month needs %d.", max_rows, nrow(upload)))

  input_cols <- c(2, 3, 8)
  deleteData(wb, sheet, cols = input_cols, rows = 5:44, gridExpand = TRUE)
  if (nrow(upload) > 0) {
    for (i in seq_len(nrow(upload))) {
      row <- i + 4
      writeData(wb, sheet, bulk_template_service_name(upload$Service[i]), startCol = 2, startRow = row, colNames = FALSE)
      writeData(wb, sheet, upload$Samples[i], startCol = 3, startRow = row, colNames = FALSE)
      writeData(wb, sheet, pi_code(upload$Lab[i]), startCol = 8, startRow = row, colNames = FALSE)
    }
    addStyle(wb, sheet, createStyle(numFmt = "0.00"),
             rows = 5:(4 + nrow(upload)), cols = 3, gridExpand = TRUE, stack = TRUE)
  }

  if (!is.null(rate_table)) {
    template_services <- c(
      "Sample Prep_Simple", "Sample Prep_Complex", "LC_MS Only",
      "LC_MS+Analysis_Full_Unlabeled", "LC_MS+Analysis_Full_Labeled",
      "LC_MS+Analysis_Limited Panel", "LC_MS+Analysis_short+analysis",
      "LC_MS+Analysis_Nonstandard (Staff-Run)",
      "LC_MS+Analysis_Nonstandard (User-Run)", "Analysis_Limited Panel",
      "Consultation", "Custom Data Analysis", "Materials Pass Thru"
    )
    for (i in seq_len(nrow(rate_table))) {
      target <- match(bulk_template_service_name(rate_table$desc[i]), template_services)
      if (!is.na(target)) writeData(wb, sheet, rate_table$breakeven[i], startCol = 27, startRow = target + 6, colNames = FALSE)
    }
  }

  if ("Needs review" %in% names(wb)) removeWorksheet(wb, "Needs review")
  addWorksheet(wb, "Needs review")
  if (nrow(review) > 0) {
    review_df <- data.frame(
      Lab = review$Lab, Service = review$Service, Quantity = review$Samples,
      Rate = review$Rate, `Recharge ID` = review$Recharge,
      Reason = "Recharge ID is blank",
      check.names = FALSE, stringsAsFactors = FALSE
    )
    writeData(wb, "Needs review", review_df)
    addStyle(wb, "Needs review", createStyle(textDecoration = "bold", fgFill = "#FCE4D6"), rows = 1, cols = seq_len(ncol(review_df)), gridExpand = TRUE)
    setColWidths(wb, "Needs review", cols = 1:ncol(review_df), widths = "auto")
  } else {
    writeData(wb, "Needs review", "None - every internal grouped charge has a Recharge ID.")
  }
  list(workbook = wb, upload_rows = nrow(upload), review_rows = nrow(review),
       upload_total = sum(upload$Cost, na.rm = TRUE), review_total = sum(review$Cost, na.rm = TRUE))
}

#' Write a Bulk Import table (as built by build_bulk_import_table()) into a
#' worksheet starting at header_row, plus a bold total row summing Cost.
write_bulk_import_sheet <- function(wb, sheet_name, bulk_import, header_row = 1) {
  writeData(wb, sheet_name, bulk_import, startCol = 1, startRow = header_row)
  addStyle(wb, sheet_name, createStyle(textDecoration = "bold", fgFill = "#B6D7A8"),
           rows = header_row, cols = seq_len(ncol(bulk_import)), gridExpand = TRUE)
  cost_col <- which(names(bulk_import) == "Cost")
  data_first <- header_row + 1
  data_last <- header_row + nrow(bulk_import)
  addStyle(wb, sheet_name, createStyle(numFmt = CURRENCY_FMT),
           rows = data_first:data_last, cols = cost_col, gridExpand = TRUE, stack = TRUE)
  total_row <- data_last + 2
  writeData(wb, sheet_name, "Total:", startCol = cost_col - 1, startRow = total_row)
  writeFormula(wb, sheet_name,
               sprintf("SUM(%s%d:%s%d)", LETTERS[cost_col], data_first, LETTERS[cost_col], data_last),
               startCol = cost_col, startRow = total_row)
  addStyle(wb, sheet_name, createStyle(textDecoration = "bold", fgFill = "#FFFF00"),
           rows = total_row, cols = (cost_col - 1):cost_col, gridExpand = TRUE)
  addStyle(wb, sheet_name, createStyle(numFmt = CURRENCY_FMT, textDecoration = "bold"),
           rows = total_row, cols = cost_col, stack = TRUE)
  invisible(total_row)
}

#' Collect one row's resolved fields into the flat shape build_bulk_import_table()
#' and the excluded-rows CSV both want, so both can be built from the same pass.
resolved_row_record <- function(row, desc) {
  data.frame(
    lab = col_at(row, COL_LAB), contact = col_at(row, COL_CONTACT),
    service_date = as.character(parse_date_safe(col_at(row, COL_SERVICE_DATE_BILL))),
    desc = desc, affiliation = col_at(row, COL_AFFILIATION),
    qty = parse_money(col_at(row, COL_QTY)), fee = parse_money(col_at(row, COL_FEE)),
    notes = col_at(row, COL_NOTES),
    recharge_id = col_at(row, COL_RECHARGE_ID), fund_manager = col_at(row, COL_FUND_MANAGER),
    fund_email = col_at(row, COL_FUND_EMAIL), stringsAsFactors = FALSE
  )
}

#' Build one month's recharges report.
#' @param source list(header=, raw=) as returned by load_datasets_log() /
#'   load_datasets_log_live() - OR a path to a DATASETS LOG CSV export
#'   (kept for backward compatibility / simple scripted use).
#' @return list(workbook=, bulk_import=data.frame, excluded=data.frame,
#'   summary=list(main_n=, expl_n=, labs=, flags=data.frame))
#' Build a yearly rollup - every Recharge-Month-tagged row for the given
#' year, in one flat listing. Per Tom: "There's a whole second function for
#' this" in the gen-3 archive (yearly_report_new()); this is the current
#' equivalent, using Recharge Month + resolved header names instead of
#' sample-run-date + positional column counts.
#' @param source list(header=, raw=) or a path to a DATASETS LOG CSV export
#' @return list(workbook=, bulk_import=, excluded=, summary=)
build_yearly_report <- function(source, year) {
  if (is.character(source)) source <- load_datasets_log(source)
  raw <- source$raw
  legacy_layout <- isTRUE(source$legacy_layout) || isTRUE(attr(raw, "legacy_layout"))

  keep <- rep(FALSE, nrow(raw))
  unrecognized_idx <- integer(0)
  for (i in seq_len(nrow(raw))) {
    if (legacy_layout) {
      d <- parse_date_safe(col_at(raw[i, ], COL_SERVICE_DATE_BILL))
      keep[i] <- !is.na(d) && format(d, "%Y") == as.character(year)
      next
    }
    raw_val <- trimws(col_at(raw[i, ], COL_RECHARGE_MONTH))
    if (raw_val == "") next
    if (is.na(normalize_month(raw_val))) {
      # non-blank but not a recognized month name/abbreviation - a typo
      # ("Fab"), or a deliberate non-month marker ("n.a.", "no charge",
      # "NA; already charged in Feb"). Never silently dropped: surfaced in
      # its own list below rather than folded into "Excluded rows", since
      # these aren't parsing failures, they're rows that were never really
      # tagged for recharging in the first place.
      unrecognized_idx <- c(unrecognized_idx, i)
      next
    }
    d <- parse_date_safe(col_at(raw[i, ], COL_SERVICE_DATE_BILL))
    if (!is.na(d) && format(d, "%Y") != as.character(year)) next
    keep[i] <- TRUE
  }
  year_rows_all <- raw[keep, , drop = FALSE]
  unrecognized_rows <- raw[unrecognized_idx, , drop = FALSE]
  if (nrow(year_rows_all) == 0) {
    if (legacy_layout) {
      stop(sprintf("No DATASETS LOG rows with a service/run date in %s were found.", year))
    }
    stop(sprintf("No DATASETS LOG rows found with a Recharge Month set and year %s.", year))
  }
  partitioned <- partition_valid_rows(year_rows_all)
  year_rows <- partitioned$valid

  rate_table <- if (legacy_layout) default_rate_table() else load_rate_table_live(raw)
  sections <- split_sections(year_rows)
  # one flat, chronological listing for the whole year - a "Section" column
  # keeps the Center/Exploris distinction visible without the two-block
  # monthly layout, which doesn't read well at year scale.
  main_tagged <- sections$main
  main_tagged$.section <- rep("Metabolomics Center", nrow(main_tagged))
  expl_tagged <- sections$expl
  expl_tagged$.section <- rep("Exploris (Eddy)", nrow(expl_tagged))
  all_rows <- rbind(main_tagged, expl_tagged)
  all_rows <- all_rows[order(sapply(seq_len(nrow(all_rows)), function(i)
    as.character(parse_date_safe(col_at(all_rows[i, ], COL_SERVICE_DATE_BILL))))), , drop = FALSE]

  flags <- data.frame(row = integer(0), lab = character(0), message = character(0), stringsAsFactors = FALSE)
  records <- list()
  out_rows <- vector("list", nrow(all_rows))
  for (i in seq_len(nrow(all_rows))) {
    row <- all_rows[i, ]
    lab <- col_at(row, COL_LAB)
    fee <- parse_money(col_at(row, COL_FEE))
    prep_marker <- col_at(row, COL_SAMPLE_PREP_FLAG) != ""
    inf <- canonical_description(col_at(row, COL_SERVICE_DESC), fee, rate_table, prep_marker)
    if (inf$inferred) {
      flags <- rbind(flags, data.frame(row = i, lab = lab,
        message = sprintf("Service Description %sinferred as '%s' from fee $%s (raw value: '%s')",
                           if (inf$ambiguous) "ambiguous, " else "", inf$desc, fee, col_at(row, COL_SERVICE_DESC)),
        stringsAsFactors = FALSE))
    }
    records[[i]] <- resolved_row_record(row, inf$desc)
    contact <- col_at(row, COL_CONTACT)
    out_rows[[i]] <- data.frame(
      Section = row[[".section"]], Lab = lab,
      Contact = if (contact == EDDY_CONTACT) EDDY_DISPLAY_NAME else contact,
      `Service Date` = as.character(parse_date_safe(col_at(row, COL_SERVICE_DATE_BILL))),
      `Service Description` = inf$desc, Affiliation = col_at(row, COL_AFFILIATION),
      `# Samples` = parse_money(col_at(row, COL_QTY)), Rate = fee,
      `Cost ($)` = parse_money(col_at(row, COL_QTY)) * fee,
      Recharge = col_at(row, COL_RECHARGE_ID), `Fund Manager` = col_at(row, COL_FUND_MANAGER),
      `Fund Manager Email` = col_at(row, COL_FUND_EMAIL), check.names = FALSE, stringsAsFactors = FALSE
    )
  }
  out_df <- do.call(rbind, out_rows)

  wb <- createWorkbook()
  addWorksheet(wb, "Yearly")
  writeData(wb, "Yearly", out_df, startCol = 1, startRow = 1)
  addStyle(wb, "Yearly", createStyle(textDecoration = "bold", fgFill = "#CFE2F3"),
           rows = 1, cols = seq_len(ncol(out_df)), gridExpand = TRUE)
  cost_col <- which(names(out_df) == "Cost ($)")
  addStyle(wb, "Yearly", createStyle(numFmt = CURRENCY_FMT), rows = 2:(1 + nrow(out_df)),
           cols = cost_col, gridExpand = TRUE, stack = TRUE)
  total_row <- nrow(out_df) + 3
  writeData(wb, "Yearly", sprintf("Total Recharges %s:", year), startCol = 8, startRow = total_row)
  writeFormula(wb, "Yearly", sprintf("SUM(%s2:%s%d)", LETTERS[cost_col], LETTERS[cost_col], 1 + nrow(out_df)),
               startCol = cost_col, startRow = total_row)
  addStyle(wb, "Yearly", createStyle(textDecoration = "bold", fgFill = "#FFFF00"),
           rows = total_row, cols = c(8, cost_col), gridExpand = TRUE)
  addStyle(wb, "Yearly", createStyle(numFmt = CURRENCY_FMT, textDecoration = "bold"),
           rows = total_row, cols = cost_col, stack = TRUE)

  bulk_source <- do.call(rbind, records)
  bulk_import <- build_bulk_import_table(bulk_source)
  if ("Bulk Import (auto)" %in% names(wb)) removeWorksheet(wb, "Bulk Import (auto)")
  addWorksheet(wb, "Bulk Import (auto)")
  write_bulk_import_sheet(wb, "Bulk Import (auto)", bulk_import, header_row = 1)

  excluded <- partitioned$excluded
  if (nrow(excluded) > 0) {
    excluded_df <- data.frame(
      Lab = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_LAB)),
      `Recharge Month` = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_RECHARGE_MONTH)),
      `Service Description (raw)` = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_SERVICE_DESC)),
      `# Samples/hours (raw)` = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_QTY)),
      `Fee/sample (raw)` = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_FEE)),
      Reason = partitioned$reasons, check.names = FALSE, stringsAsFactors = FALSE
    )
  } else {
    excluded_df <- data.frame(Note = "None - every row with a Recharge Month set this year parsed cleanly.")
  }
  if ("Excluded rows" %in% names(wb)) removeWorksheet(wb, "Excluded rows")
  addWorksheet(wb, "Excluded rows")
  writeData(wb, "Excluded rows",
            "Rows with a Recharge Month set this year that were left OUT of the Yearly sheet because a required number didn't parse. Never silently dropped - fix in DATASETS LOG and rerun.",
            startCol = 1, startRow = 1)
  writeData(wb, "Excluded rows", excluded_df, startCol = 1, startRow = 3)
  addStyle(wb, "Excluded rows", createStyle(textDecoration = "bold", fgFill = "#FCE4D6"),
           rows = 3, cols = seq_len(ncol(excluded_df)), gridExpand = TRUE)

  if (legacy_layout) {
    unrecognized_df <- data.frame(Note = sprintf(
      "Not applicable - the %s DATASETS LOG tab predates Recharge Month; rows were selected by service/run date.",
      year))
  } else if (nrow(unrecognized_rows) > 0) {
    unrecognized_df <- data.frame(
      Lab = sapply(seq_len(nrow(unrecognized_rows)), function(i) col_at(unrecognized_rows[i, ], COL_LAB)),
      `Recharge Month (raw)` = sapply(seq_len(nrow(unrecognized_rows)), function(i) col_at(unrecognized_rows[i, ], COL_RECHARGE_MONTH)),
      `Service Description (raw)` = sapply(seq_len(nrow(unrecognized_rows)), function(i) col_at(unrecognized_rows[i, ], COL_SERVICE_DESC)),
      check.names = FALSE, stringsAsFactors = FALSE
    )
  } else {
    unrecognized_df <- data.frame(Note = "None - every non-blank Recharge Month value this year was a recognized month.")
  }
  addWorksheet(wb, "Unrecognized month tags")
  writeData(wb, "Unrecognized month tags",
            if (legacy_layout) sprintf("The %s tab predates Recharge Month, so this check does not apply.", year) else
              "Rows with a non-blank Recharge Month that isn't a recognized month name/abbreviation - a typo, or a deliberate marker like 'n.a.'/'no charge'/'already charged elsewhere'. Not included above; check whether each needs fixing in DATASETS LOG.",
            startCol = 1, startRow = 1)
  writeData(wb, "Unrecognized month tags", unrecognized_df, startCol = 1, startRow = 3)
  addStyle(wb, "Unrecognized month tags", createStyle(textDecoration = "bold", fgFill = "#FCE4D6"),
           rows = 3, cols = seq_len(ncol(unrecognized_df)), gridExpand = TRUE)

  list(
    workbook = wb, bulk_import = bulk_import, excluded = excluded_df,
    rate_table = rate_table,
    unrecognized_month_tags = unrecognized_df,
    summary = list(row_n = nrow(out_df), excluded_n = nrow(excluded),
                    unrecognized_n = nrow(unrecognized_rows), flags = flags)
  )
}

build_report <- function(source, template_path, month_name, year) {
  if (is.character(source)) source <- load_datasets_log(source)
  raw <- source$raw
  month_rows_all <- filter_month(raw, month_name, year)
  if (nrow(month_rows_all) == 0) {
    stop(sprintf("No DATASETS LOG rows found with Recharge Month == '%s' and year %s.",
                  month_name, year))
  }
  partitioned <- partition_valid_rows(month_rows_all)
  month_rows <- partitioned$valid
  if (nrow(month_rows) == 0) {
    stop(sprintf("All %d row(s) matching Recharge Month == '%s' %s had an unparseable # Samples/hours or Fee/sample - nothing left to report. See the excluded-rows list for details.",
                  nrow(month_rows_all), month_name, year))
  }
  sections <- split_sections(month_rows)
  main_rows <- sort_by_pi_last_name(sections$main)
  expl_rows <- sort_by_pi_last_name(sections$expl)

  wb <- loadWorkbook(template_path)
  rate_table <- load_rate_table_live(raw)

  # The template may contain a previously generated month's values. Clear the
  # report body before writing so blank source cells cannot leave stale data.
  deleteData(wb, "sheet", cols = 1:14, rows = 1:500, gridExpand = TRUE)

  # Approved rates now live on their own tab instead of above the report.
  deleteData(wb, "sheet", cols = 1:6, rows = 1:13, gridExpand = TRUE)
  if ("Approved rates" %in% names(wb)) removeWorksheet(wb, "Approved rates")
  addWorksheet(wb, "Approved rates")
  approved_rates <- data.frame(
    Service = rate_table$desc, Unit = rate_table$unit,
    `Breakeven Internal` = rate_table$breakeven,
    `External (OH)` = rate_table$ext_oh,
    `External (OH + MU)` = rate_table$ext_ohmu,
    check.names = FALSE, stringsAsFactors = FALSE
  )
  writeData(wb, "Approved rates", "New approved rates", startCol = 1, startRow = 1)
  writeData(wb, "Approved rates", approved_rates, startCol = 1, startRow = 3)
  addStyle(wb, "Approved rates", createStyle(textDecoration = "bold", fgFill = "#CFE2F3"),
           rows = 3, cols = 1:ncol(approved_rates), gridExpand = TRUE)
  addStyle(wb, "Approved rates", createStyle(numFmt = CURRENCY_FMT),
           rows = 4:(3 + nrow(approved_rates)), cols = 3:5, gridExpand = TRUE)
  setColWidths(wb, "Approved rates", cols = 1:5, widths = "auto")

  flags <- data.frame(row = integer(0), lab = character(0), message = character(0),
                       stringsAsFactors = FALSE)
  add_flag <- function(row, lab, msg) {
    flags <<- rbind(flags, data.frame(row = row, lab = lab, message = msg, stringsAsFactors = FALSE))
  }

  main_cols <- c("Lab", "Contact", "Service Date", "Service Description", "Affiliation",
                 "# Samples", "Rate", "Cost", "Notes", "Recharge", "Fund Manager",
                 "Fund Manager Email", "Fund Manager Address", "Fund Manager Phone")
  writeData(wb, "sheet",
            "Note: the recharges with the same highlight color have been summed in the S&S Recharge_Bulk Import sheet",
            startCol = 1, startRow = 1, colNames = FALSE)
  addStyle(wb, "sheet", createStyle(textDecoration = "bold", fgFill = "#FFFF00"),
           rows = 1, cols = 1, stack = TRUE)
  writeData(wb, "sheet", t(main_cols), startCol = 1, startRow = 2, colNames = FALSE)
  hdr_style <- createStyle(textDecoration = "bold", fgFill = "#CFE2F3")
  addStyle(wb, "sheet", hdr_style, rows = 2, cols = 1:14, gridExpand = TRUE)

  currency_style <- createStyle(numFmt = CURRENCY_FMT)
  date_style <- createStyle(numFmt = "m/d/yyyy")
  review_style <- createStyle(fgFill = "#FCE4D6")  # light orange: auto-inferred, please verify
  clean_data_style <- createStyle(fgFill = "#FFFFFF")
  sample_quantity_style <- createStyle(numFmt = "0")
  hour_quantity_style <- createStyle(numFmt = "0.00")
  rate_style <- createStyle(numFmt = CURRENCY_FMT)
  table_border_style <- createStyle(
    border = c("top", "bottom", "left", "right"),
    borderColour = "#D9D9D9", borderStyle = "thin"
  )

  bulk_records <- list()

  main_first_row <- 3
  main_planned_last <- main_first_row + nrow(main_rows) - 1
  if (nrow(main_rows) > 0) {
    addStyle(wb, "sheet", clean_data_style, rows = main_first_row:main_planned_last,
             cols = 1:14, gridExpand = TRUE, stack = FALSE)
  }
  r <- main_first_row
  for (i in seq_len(nrow(main_rows))) {
    row <- main_rows[i, ]
    lab <- col_at(row, COL_LAB)
    contact <- col_at(row, COL_CONTACT)
    svc_date <- parse_date_safe(col_at(row, COL_SERVICE_DATE_BILL))
    fee <- parse_money(col_at(row, COL_FEE))
    qty <- parse_money(col_at(row, COL_QTY))
    affiliation <- col_at(row, COL_AFFILIATION)
    prep_marker <- col_at(row, COL_SAMPLE_PREP_FLAG) != ""
    inf <- canonical_description(col_at(row, COL_SERVICE_DESC), fee, rate_table, prep_marker)
    if (inf$inferred) {
      add_flag(r, lab, sprintf("Service Description %sinferred as '%s' from fee $%s (raw value: '%s')",
                                if (inf$ambiguous) "ambiguous, " else "", inf$desc, fee,
                                col_at(row, COL_SERVICE_DESC)))
    }
    bulk_records[[length(bulk_records) + 1]] <- resolved_row_record(row, inf$desc)
    writeData(wb, "sheet", lab, startCol = 1, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", contact, startCol = 2, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", svc_date, startCol = 3, startRow = r, colNames = FALSE)
    addStyle(wb, "sheet", date_style, rows = r, cols = 3, stack = TRUE)
    writeData(wb, "sheet", inf$desc, startCol = 4, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", affiliation, startCol = 5, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", qty, startCol = 6, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", fee, startCol = 7, startRow = r, colNames = FALSE)
    addStyle(wb, "sheet", if (is_teslaa_lab(lab)) hour_quantity_style else sample_quantity_style,
             rows = r, cols = 6, stack = TRUE)
    addStyle(wb, "sheet", rate_style, rows = r, cols = 7, stack = TRUE)
    writeFormula(wb, "sheet", sprintf("F%d*G%d", r, r), startCol = 8, startRow = r)
    addStyle(wb, "sheet", currency_style, rows = r, cols = 8, stack = TRUE)
    writeData(wb, "sheet", col_at(row, COL_NOTES), startCol = 9, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", col_at(row, COL_RECHARGE_ID), startCol = 10, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", col_at(row, COL_FUND_MANAGER), startCol = 11, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", col_at(row, COL_FUND_EMAIL), startCol = 12, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", col_at(row, COL_FUND_ADDRESS), startCol = 13, startRow = r, colNames = FALSE)
    writeData(wb, "sheet", col_at(row, COL_FUND_PHONE), startCol = 14, startRow = r, colNames = FALSE)
    if (inf$inferred) {
      addStyle(wb, "sheet", review_style, rows = r, cols = 4, stack = TRUE)
    }
    r <- r + 1
  }
  main_last_row <- r - 1
  addStyle(wb, "sheet", table_border_style, rows = 2:main_last_row,
           cols = 1:14, gridExpand = TRUE, stack = TRUE)

  r <- r + 1
  writeData(wb, "sheet", "# samples", startCol = 6, startRow = r, colNames = FALSE)
  writeData(wb, "sheet", "service", startCol = 7, startRow = r, colNames = FALSE)
  writeData(wb, "sheet", "$total", startCol = 8, startRow = r, colNames = FALSE)
  r <- r + 1
  sample_prep_row <- r
  writeData(wb, "sheet", tools::toTitleCase(tolower(month_name)), startCol = 5, startRow = r, colNames = FALSE)
  writeFormula(wb, "sheet", sprintf('SUMIF(D%d:D%d,"Sample Prep*",F%d:F%d)', main_first_row, main_last_row, main_first_row, main_last_row),
               startCol = 6, startRow = r)
  writeData(wb, "sheet", "sample prep", startCol = 7, startRow = r, colNames = FALSE)
  writeFormula(wb, "sheet", sprintf('SUMIF(D%d:D%d,"Sample Prep*",H%d:H%d)', main_first_row, main_last_row, main_first_row, main_last_row),
               startCol = 8, startRow = r)
  r <- r + 1
  lcms_row <- r
  writeData(wb, "sheet", year, startCol = 5, startRow = r, colNames = FALSE)
  writeFormula(wb, "sheet", sprintf('SUM(F%d:F%d)-F%d', main_first_row, main_last_row, sample_prep_row),
               startCol = 6, startRow = r)
  writeData(wb, "sheet", "LC-MS", startCol = 7, startRow = r, colNames = FALSE)
  writeFormula(wb, "sheet", sprintf('SUM(H%d:H%d)-H%d', main_first_row, main_last_row, sample_prep_row),
               startCol = 8, startRow = r)
  r <- r + 1
  met_ctr_total_row <- r
  writeData(wb, "sheet", "Metabolomics Center Total:", startCol = 7, startRow = r, colNames = FALSE)
  writeFormula(wb, "sheet", sprintf('SUM(H%d:H%d)', sample_prep_row, lcms_row), startCol = 8, startRow = r)
  bold_style <- createStyle(textDecoration = "bold")
  addStyle(wb, "sheet", bold_style, rows = met_ctr_total_row, cols = 7:8, stack = TRUE)

  # Exploris / Eddy-run section - labs in first-seen (chronological) order
  labs_seen <- unique(sapply(seq_len(nrow(expl_rows)), function(i) col_at(expl_rows[i, ], COL_LAB)))
  n_labs <- length(labs_seen)

  lab_group_header_row <- met_ctr_total_row + 2
  lab_group_first_row  <- lab_group_header_row + 1
  lab_group_last_row   <- lab_group_first_row + n_labs - 1
  total_recharges_row  <- lab_group_last_row + 2
  bulk_row             <- total_recharges_row + 1
  detail_header_row    <- bulk_row + 4
  detail_first_row     <- detail_header_row + 1
  detail_last_row      <- detail_first_row + nrow(expl_rows) - 1

  writeData(wb, "sheet", "TeSlaa run totals (from below)", startCol = 1, startRow = lab_group_header_row, colNames = FALSE)
  writeData(wb, "sheet", t(c("# Hours/samples", "rate", "$total", "Notes", "Recharge", "Fund Manager", "Fund Manager's Email")),
            startCol = 6, startRow = lab_group_header_row, colNames = FALSE)
  green_style <- createStyle(textDecoration = "bold", fgFill = "#B6D7A8")
  addStyle(wb, "sheet", green_style, rows = lab_group_header_row, cols = 1:12, gridExpand = TRUE)

  writeData(wb, "sheet", "TeSlaa Run Samples", startCol = 1, startRow = detail_header_row, colNames = FALSE)
  writeData(wb, "sheet", t(c("Contact", "Service Date ", "Service Description")), startCol = 2, startRow = detail_header_row, colNames = FALSE)
  writeData(wb, "sheet", t(c("# Hours/# Samples", " Approved Rate", "Cost ($)", "Notes", "Recharge", "Fund Manager", "Fund Manager's Email")),
            startCol = 6, startRow = detail_header_row, colNames = FALSE)
  addStyle(wb, "sheet", green_style, rows = detail_header_row, cols = 1:12, gridExpand = TRUE)

  if (nrow(expl_rows) > 0) {
    addStyle(wb, "sheet", clean_data_style, rows = detail_first_row:detail_last_row,
             cols = 1:12, gridExpand = TRUE, stack = FALSE)
  }
  dr <- detail_first_row
  for (i in seq_len(nrow(expl_rows))) {
    row <- expl_rows[i, ]
    lab <- col_at(row, COL_LAB)
    contact <- col_at(row, COL_CONTACT)
    display_contact <- if (contact == EDDY_CONTACT) EDDY_DISPLAY_NAME else contact
    svc_date <- parse_date_safe(col_at(row, COL_SERVICE_DATE_BILL))
    fee <- parse_money(col_at(row, COL_FEE))
    qty <- parse_money(col_at(row, COL_QTY))
    affiliation <- col_at(row, COL_AFFILIATION)
    prep_marker <- col_at(row, COL_SAMPLE_PREP_FLAG) != ""
    inf <- canonical_description(col_at(row, COL_SERVICE_DESC), fee, rate_table, prep_marker)
    if (inf$inferred) {
      add_flag(dr, lab, sprintf("Service Description %sinferred as '%s' from fee $%s (raw value: '%s')",
                                 if (inf$ambiguous) "ambiguous, " else "", inf$desc, fee,
                                 col_at(row, COL_SERVICE_DESC)))
    }
    bulk_records[[length(bulk_records) + 1]] <- resolved_row_record(row, inf$desc)
    writeData(wb, "sheet", lab, startCol = 1, startRow = dr, colNames = FALSE)
    writeData(wb, "sheet", display_contact, startCol = 2, startRow = dr, colNames = FALSE)
    writeData(wb, "sheet", svc_date, startCol = 3, startRow = dr, colNames = FALSE)
    addStyle(wb, "sheet", date_style, rows = dr, cols = 3, stack = TRUE)
    writeData(wb, "sheet", inf$desc, startCol = 4, startRow = dr, colNames = FALSE)
    if (inf$inferred) {
      addStyle(wb, "sheet", review_style, rows = dr, cols = 4, stack = TRUE)
    }
    writeData(wb, "sheet", affiliation, startCol = 5, startRow = dr, colNames = FALSE)
    writeData(wb, "sheet", qty, startCol = 6, startRow = dr, colNames = FALSE)
    writeData(wb, "sheet", fee, startCol = 7, startRow = dr, colNames = FALSE)
    addStyle(wb, "sheet", if (is_teslaa_lab(lab)) hour_quantity_style else sample_quantity_style,
             rows = dr, cols = 6, stack = TRUE)
    addStyle(wb, "sheet", rate_style, rows = dr, cols = 7, stack = TRUE)
    writeFormula(wb, "sheet", sprintf("F%d*G%d", dr, dr), startCol = 8, startRow = dr)
    addStyle(wb, "sheet", currency_style, rows = dr, cols = 8, stack = TRUE)
    writeData(wb, "sheet", col_at(row, COL_NOTES), startCol = 9, startRow = dr, colNames = FALSE)
    writeData(wb, "sheet", col_at(row, COL_RECHARGE_ID), startCol = 10, startRow = dr, colNames = FALSE)
    writeData(wb, "sheet", col_at(row, COL_FUND_MANAGER), startCol = 11, startRow = dr, colNames = FALSE)
    writeData(wb, "sheet", col_at(row, COL_FUND_EMAIL), startCol = 12, startRow = dr, colNames = FALSE)
    dr <- dr + 1
  }

  if (n_labs > 0) {
    addStyle(wb, "sheet", clean_data_style, rows = lab_group_first_row:lab_group_last_row,
             cols = 1:12, gridExpand = TRUE, stack = FALSE)
  }
  lr <- lab_group_first_row
  for (lab in labs_seen) {
    idx <- which(sapply(seq_len(nrow(expl_rows)), function(i) col_at(expl_rows[i, ], COL_LAB)) == lab)
    first_row <- expl_rows[idx[1], ]
    fees <- sapply(idx, function(i) parse_money(col_at(expl_rows[i, ], COL_FEE)))
    uniq_fees <- unique(fees)
    rate_display <- if (length(uniq_fees) == 1) uniq_fees[1] else NA
    if (is.na(rate_display)) {
      add_flag(lr, lab, sprintf("Multiple different rates found within this lab's Exploris entries this month (%s); $total is still correct, but the single 'rate' cell may not represent every row.",
                                 paste(uniq_fees, collapse = ", ")))
    }
    writeData(wb, "sheet", lab, startCol = 1, startRow = lr, colNames = FALSE)
    writeData(wb, "sheet", EDDY_DISPLAY_NAME, startCol = 2, startRow = lr, colNames = FALSE)
    writeData(wb, "sheet", tools::toTitleCase(tolower(month_name)), startCol = 3, startRow = lr, colNames = FALSE)
    writeFormula(wb, "sheet", sprintf('SUMIF($A$%d:$A$%d,"%s",$F$%d:$F$%d)', detail_first_row, detail_last_row, lab, detail_first_row, detail_last_row),
                 startCol = 6, startRow = lr)
    writeData(wb, "sheet", if (is.na(rate_display)) "(mixed)" else rate_display, startCol = 7, startRow = lr, colNames = FALSE)
    addStyle(wb, "sheet", if (is_teslaa_lab(lab)) hour_quantity_style else sample_quantity_style,
             rows = lr, cols = 6, stack = TRUE)
    addStyle(wb, "sheet", rate_style, rows = lr, cols = 7, stack = TRUE)
    writeFormula(wb, "sheet", sprintf('SUMIF($A$%d:$A$%d,"%s",$H$%d:$H$%d)', detail_first_row, detail_last_row, lab, detail_first_row, detail_last_row),
                 startCol = 8, startRow = lr)
    addStyle(wb, "sheet", currency_style, rows = lr, cols = 8, stack = TRUE)
    notes <- unique(vapply(idx, function(i) col_at(expl_rows[i, ], COL_NOTES), character(1)))
    writeData(wb, "sheet", paste(notes[nzchar(notes)], collapse = "; "), startCol = 9, startRow = lr, colNames = FALSE)
    writeData(wb, "sheet", col_at(first_row, COL_RECHARGE_ID), startCol = 10, startRow = lr, colNames = FALSE)
    writeData(wb, "sheet", col_at(first_row, COL_FUND_MANAGER), startCol = 11, startRow = lr, colNames = FALSE)
    writeData(wb, "sheet", col_at(first_row, COL_FUND_EMAIL), startCol = 12, startRow = lr, colNames = FALSE)
    lr <- lr + 1
  }
  if (n_labs > 0) {
    addStyle(wb, "sheet", table_border_style,
             rows = lab_group_header_row:lab_group_last_row,
             cols = 1:12, gridExpand = TRUE, stack = TRUE)
  }
  if (nrow(expl_rows) > 0) {
    addStyle(wb, "sheet", table_border_style,
             rows = detail_header_row:detail_last_row,
             cols = 1:12, gridExpand = TRUE, stack = TRUE)

    teslaa_excluded_total_row <- detail_last_row + 1
    writeData(wb, "sheet", "TeSlaa-run sample sets excluding TeSlaa lab:",
              startCol = 7, startRow = teslaa_excluded_total_row, colNames = FALSE)
    writeFormula(wb, "sheet",
                 sprintf('SUMIF(A%d:A%d,"<>*TeSlaa*",H%d:H%d)',
                         detail_first_row, detail_last_row, detail_first_row, detail_last_row),
                 startCol = 8, startRow = teslaa_excluded_total_row)
    addStyle(wb, "sheet", createStyle(textDecoration = "bold"),
             rows = teslaa_excluded_total_row, cols = 7:8, gridExpand = TRUE, stack = TRUE)
    addStyle(wb, "sheet", currency_style,
             rows = teslaa_excluded_total_row, cols = 8, stack = TRUE)
  }

  month_title <- tools::toTitleCase(tolower(month_name))
  writeData(wb, "sheet", sprintf("Total Recharges %s %s", month_title, year), startCol = 7, startRow = total_recharges_row, colNames = FALSE)
  writeFormula(wb, "sheet", sprintf('SUM(H%d:H%d)', met_ctr_total_row, lab_group_last_row), startCol = 8, startRow = total_recharges_row)
  writeData(wb, "sheet", sprintf("S&S Recharge_Bulk Import-Metabolomics_62018_%s %s", month_title, year), startCol = 7, startRow = bulk_row, colNames = FALSE)
  bulk_formula <- sprintf(
    'SUMIF(E%d:E%d,"<>%s",H%d:H%d)+SUMIF(E%d:E%d,"<>%s",H%d:H%d)',
    main_first_row, main_last_row, EXTERNAL_LABEL, main_first_row, main_last_row,
    detail_first_row, detail_last_row, EXTERNAL_LABEL, detail_first_row, detail_last_row
  )
  writeFormula(wb, "sheet", bulk_formula, startCol = 8, startRow = bulk_row)
  yellow_style <- createStyle(textDecoration = "bold", fgFill = "#FFFF00")
  addStyle(wb, "sheet", yellow_style, rows = total_recharges_row, cols = 7:8, gridExpand = TRUE)
  addStyle(wb, "sheet", yellow_style, rows = bulk_row, cols = 7:8, gridExpand = TRUE)
  addStyle(wb, "sheet", currency_style, rows = c(total_recharges_row, bulk_row), cols = 8, stack = TRUE)

  # ---- Bulk Import sheet (rule per Johanna, 2026-08-18) -----------------
  bulk_source <- do.call(rbind, bulk_records)
  bulk_import <- build_bulk_import_table(bulk_source)
  if ("Bulk Import (auto)" %in% names(wb)) removeWorksheet(wb, "Bulk Import (auto)")
  addWorksheet(wb, "Bulk Import (auto)")
  writeData(wb, "Bulk Import (auto)",
            "Auto-grouped per Johanna's rule: same Lab + same Service + same Recharge ID summed into one line, ordered by PI last name.",
            startCol = 1, startRow = 1)
  write_bulk_import_sheet(wb, "Bulk Import (auto)", bulk_import, header_row = 3)

  # ---- excluded ("cut lines") rows - shown, never silently dropped ------
  excluded <- partitioned$excluded
  if (nrow(excluded) > 0) {
    excluded_df <- data.frame(
      Lab = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_LAB)),
      Contact = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_CONTACT)),
      `Service Description (raw)` = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_SERVICE_DESC)),
      `# Samples/hours (raw)` = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_QTY)),
      `Fee/sample (raw)` = sapply(seq_len(nrow(excluded)), function(i) col_at(excluded[i, ], COL_FEE)),
      Reason = partitioned$reasons,
      check.names = FALSE, stringsAsFactors = FALSE
    )
  } else {
    excluded_df <- data.frame(Note = "None - every row matching this month parsed cleanly.")
  }
  if ("Excluded rows" %in% names(wb)) removeWorksheet(wb, "Excluded rows")
  addWorksheet(wb, "Excluded rows")
  writeData(wb, "Excluded rows",
            "Rows matching this month's Recharge Month that were left OUT of the report because a required number didn't parse. Never silently dropped - fix in DATASETS LOG and rerun.",
            startCol = 1, startRow = 1)
  writeData(wb, "Excluded rows", excluded_df, startCol = 1, startRow = 3)
  addStyle(wb, "Excluded rows", createStyle(textDecoration = "bold", fgFill = "#FCE4D6"),
           rows = 3, cols = seq_len(ncol(excluded_df)), gridExpand = TRUE)

  # openxlsx sometimes leaves xWindow/yWindow/windowWidth/windowHeight as
  # empty strings, which is invalid per the OOXML schema (must be
  # integers) - most viewers tolerate it, but fix it so the file is
  # strictly valid everywhere.
  wb$workbook$bookViews <- gsub(
    '(xWindow|yWindow|windowWidth|windowHeight)=""',
    '\\1="0"',
    wb$workbook$bookViews
  )

  list(
    workbook = wb,
    bulk_import = bulk_import,
    excluded = excluded_df,
    rate_table = rate_table,
    summary = list(
      main_n = nrow(main_rows),
      expl_n = nrow(expl_rows),
      main_total = sum(vapply(seq_len(nrow(main_rows)), function(i) {
        parse_money(col_at(main_rows[i, ], COL_QTY)) * parse_money(col_at(main_rows[i, ], COL_FEE))
      }, numeric(1)), na.rm = TRUE),
      expl_total = sum(vapply(seq_len(nrow(expl_rows)), function(i) {
        parse_money(col_at(expl_rows[i, ], COL_QTY)) * parse_money(col_at(expl_rows[i, ], COL_FEE))
      }, numeric(1)), na.rm = TRUE),
      excluded_n = nrow(excluded),
      labs = labs_seen,
      flags = flags
    )
  )
}
