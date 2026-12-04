# CLI test/regression harness, not part of the deliverable Johanna uses
# (she uses app.R). Two modes:
#   Rscript test_generate.R monthly <csv> <Month> <Year> <out.xlsx>
#   Rscript test_generate.R yearly  <csv> <Year> <out.xlsx>
args <- commandArgs(trailingOnly = TRUE)
setwd(dirname(sub("--file=", "", grep("--file=", commandArgs(trailingOnly = FALSE), value = TRUE))))
source("met_ctr_monthly_yearly_reports.R")

print_flags <- function(flags) {
  if (nrow(flags) > 0) {
    cat(sprintf("\n  %d item(s) flagged for review:\n", nrow(flags)))
    for (i in seq_len(nrow(flags))) {
      f <- flags[i, ]
      cat(sprintf("    row %d (%s): %s\n", f$row, f$lab, f$message))
    }
  } else {
    cat("\n  No items flagged for review.\n")
  }
}

print_excluded <- function(excluded) {
  if ("Note" %in% names(excluded)) {
    cat(sprintf("  Excluded rows: %s\n", excluded$Note[1]))
  } else {
    cat(sprintf("  Excluded rows: %d (see 'excluded' sheet/object)\n", nrow(excluded)))
  }
}

mode <- args[1]

if (mode == "monthly") {
  csv_path <- args[2]; month <- args[3]; year <- as.integer(args[4]); out_path <- args[5]
  result <- build_report(csv_path, "master_template.xlsx", month, year)
  saveWorkbook(result$workbook, out_path, overwrite = TRUE)
  repair_xlsx_drawing_refs(out_path)
  cat(sprintf("Wrote %s\n", out_path))
  cat(sprintf("  Main table rows: %d\n", result$summary$main_n))
  cat(sprintf("  Exploris rows: %d, labs: %s\n", result$summary$expl_n, paste(result$summary$labs, collapse = ", ")))
  cat(sprintf("  Bulk Import rows: %d (grouped from %d source rows)\n", nrow(result$bulk_import),
              result$summary$main_n + result$summary$expl_n))
  print_excluded(result$excluded)
  print_flags(result$summary$flags)
} else if (mode == "yearly") {
  csv_path <- args[2]; year <- as.integer(args[3]); out_path <- args[4]
  result <- build_yearly_report(csv_path, year)
  saveWorkbook(result$workbook, out_path, overwrite = TRUE)
  repair_xlsx_drawing_refs(out_path)
  cat(sprintf("Wrote %s\n", out_path))
  cat(sprintf("  Rows: %d\n", result$summary$row_n))
  cat(sprintf("  Bulk Import rows: %d\n", nrow(result$bulk_import)))
  print_excluded(result$excluded)
  print_flags(result$summary$flags)
} else {
  stop("First argument must be 'monthly' or 'yearly'")
}
