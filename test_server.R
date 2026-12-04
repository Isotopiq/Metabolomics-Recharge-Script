suppressPackageStartupMessages(library(shiny))
source("app.R")

cat("=== Monthly, upload mode (July 2026) ===\n")
testServer(server, {
  session$setInputs(
    report_type = "monthly",
    source_mode = "upload",
    csv_file = data.frame(
      name = "DATASETS_LOG.csv",
      size = file.info("DATASETS_LOG.csv")$size,
      type = "text/csv",
      datapath = normalizePath("DATASETS_LOG.csv"),
      stringsAsFactors = FALSE
    ),
    month = "July",
    year = 2026
  )
  session$setInputs(go = 1)

  res <- result()
  stopifnot(!is.null(res))
  cat("main_n:", res$summary$main_n, "\n")
  cat("expl_n:", res$summary$expl_n, "\n")
  cat("labs:", paste(res$summary$labs, collapse=", "), "\n")
  cat("bulk_import rows:", nrow(res$bulk_import), "\n")
  cat("excluded rows:", res$summary$excluded_n, "\n")
  cat("flags:", nrow(res$summary$flags), "\n")
  cat("summary_text output:\n", output$summary_text, "\n")

  tmp <- tempfile(fileext = ".xlsx")
  saveWorkbook(res$workbook, tmp, overwrite = TRUE)
  repair_xlsx_drawing_refs(tmp)
  cat("saved test download to:", tmp, "file exists:", file.exists(tmp), "size:", file.info(tmp)$size, "\n")
})

cat("\n=== Monthly, upload mode (January 2026 - abbreviation regression check) ===\n")
testServer(server, {
  session$setInputs(
    report_type = "monthly",
    source_mode = "upload",
    csv_file = data.frame(
      name = "DATASETS_LOG.csv",
      size = file.info("DATASETS_LOG.csv")$size,
      type = "text/csv",
      datapath = normalizePath("DATASETS_LOG.csv"),
      stringsAsFactors = FALSE
    ),
    month = "January",
    year = 2026
  )
  session$setInputs(go = 1)
  res <- result()
  stopifnot(!is.null(res))
  cat("main_n:", res$summary$main_n, "expl_n:", res$summary$expl_n, "\n")
})

cat("\n=== Yearly, upload mode (2026) ===\n")
testServer(server, {
  session$setInputs(
    report_type = "yearly",
    source_mode = "upload",
    csv_file = data.frame(
      name = "DATASETS_LOG.csv",
      size = file.info("DATASETS_LOG.csv")$size,
      type = "text/csv",
      datapath = normalizePath("DATASETS_LOG.csv"),
      stringsAsFactors = FALSE
    ),
    year = 2026
  )
  session$setInputs(go = 1)
  res <- result()
  stopifnot(!is.null(res))
  cat("row_n:", res$summary$row_n, "\n")
  cat("bulk_import rows:", nrow(res$bulk_import), "\n")
  cat("excluded_n:", res$summary$excluded_n, "unrecognized_n:", res$summary$unrecognized_n, "\n")
  cat("summary_text output:\n", output$summary_text, "\n")

  tmp <- tempfile(fileext = ".xlsx")
  saveWorkbook(res$workbook, tmp, overwrite = TRUE)
  repair_xlsx_drawing_refs(tmp)
  cat("saved test download to:", tmp, "file exists:", file.exists(tmp), "size:", file.info(tmp)$size, "\n")
})

cat("\nALL SERVER TESTS PASSED\n")
