suppressPackageStartupMessages({
  library(plumber)
  library(jsonlite)
  library(openxlsx)
})
source("met_ctr_monthly_yearly_reports.R")

`%or%` <- function(x, fallback) if (is.null(x) || !nzchar(as.character(x))) fallback else x

allow_browser <- function(res) {
  res$setHeader("Access-Control-Allow-Origin", Sys.getenv("RECHARGE_ALLOWED_ORIGIN", "http://127.0.0.1:5603"))
  res$setHeader("Access-Control-Allow-Methods", "GET,POST,OPTIONS")
  res$setHeader("Access-Control-Allow-Headers", "Content-Type")
  res$setHeader("Access-Control-Expose-Headers", "Content-Disposition")
}

decode_browser_upload <- function(req, field, label, extension, required = TRUE) {
  encoded <- req$body[[field]] %or% ""
  if (!nzchar(encoded)) {
    if (required) stop(sprintf("Choose the %s in the website.", label))
    return("")
  }
  if (nchar(encoded) > 150 * 1024 * 1024) stop(sprintf("The uploaded %s is too large.", label))
  bytes <- tryCatch(jsonlite::base64_dec(encoded), error = function(e) raw(0))
  if (length(bytes) == 0) stop(sprintf("The uploaded %s could not be read.", label))
  path <- tempfile(fileext = extension)
  writeBin(bytes, path)
  path
}

# ---- saved templates -------------------------------------------------------
# The two Excel templates are uploaded once through the website and kept on
# the server, so they do not have to be chosen for every report. Uploading a
# new file replaces the saved one. They are NOT baked into the Docker image:
# the image is public and the recharge template contains external users'
# contact details. Mount a persistent volume at TEMPLATE_DIR (default
# /data/templates) so the saved templates survive redeploys.
TEMPLATE_DIR <- Sys.getenv("TEMPLATE_DIR", "/data/templates")
TEMPLATE_FILES <- c(recharge_template = "recharge_template.xlsx", bulk_template = "bulk_template.xlsx")
DEFAULT_TEMPLATE_DIR <- Sys.getenv("DEFAULT_TEMPLATE_DIR", "/app/default_templates")
DEFAULT_TEMPLATE_NAMES <- c(
  recharge_template = "Metabolomics Center Recharges Report 2026 TEMPLATE.xlsx",
  bulk_template = "S&S Recharge_Bulk Import-Metabolomics_62018_TEMPLATE.xlsx"
)

saved_template_info <- function(field) {
  path <- file.path(TEMPLATE_DIR, TEMPLATE_FILES[[field]])
  if (file.exists(path)) {
    name_file <- paste0(path, ".name")
    return(list(
      name = if (file.exists(name_file)) readLines(name_file, warn = FALSE)[1] else basename(path),
      saved_at = format(file.info(path)$mtime, "%Y-%m-%d"),
      source = "uploaded"
    ))
  }
  default <- file.path(DEFAULT_TEMPLATE_DIR, TEMPLATE_FILES[[field]])
  if (file.exists(default)) {
    return(list(name = DEFAULT_TEMPLATE_NAMES[[field]], saved_at = NA, source = "default"))
  }
  NA   # serialized as JSON null
}

resolve_template <- function(req, field, label) {
  uploaded <- decode_browser_upload(req, field, label, ".xlsx", required = FALSE)
  stored <- file.path(TEMPLATE_DIR, TEMPLATE_FILES[[field]])
  if (nzchar(uploaded)) {
    # Remember it for next time. A failure to save never blocks the report.
    try({
      dir.create(TEMPLATE_DIR, recursive = TRUE, showWarnings = FALSE)
      file.copy(uploaded, stored, overwrite = TRUE)
      writeLines(basename(req$body[[paste0(field, "_name")]] %or% TEMPLATE_FILES[[field]]), paste0(stored, ".name"))
    }, silent = TRUE)
    return(uploaded)
  }
  if (file.exists(stored)) {
    copy <- tempfile(fileext = ".xlsx")
    file.copy(stored, copy)
    return(copy)
  }
  default <- file.path(DEFAULT_TEMPLATE_DIR, TEMPLATE_FILES[[field]])
  if (file.exists(default)) {
    copy <- tempfile(fileext = ".xlsx")
    file.copy(default, copy)
    return(copy)
  }
  stop(sprintf("The built-in %s is missing. Upload a replacement in the website.", label))
}

read_request_source <- function(req, source_mode, sheet_url, year) {
  if (identical(source_mode, "live")) {
    if (!nzchar(sheet_url %or% "")) stop("Paste the DATASETS LOG Google Sheet URL.")
    return(load_datasets_log_live(sheet_url, year))
  }
  is_excel <- identical(source_mode, "excel")
  path <- decode_browser_upload(req, "dataset_file", "DATASETS LOG backup",
                                if (is_excel) ".xlsx" else ".csv")
  on.exit(unlink(path), add = TRUE)
  if (is_excel) load_datasets_log_excel(path, year) else load_datasets_log(path)
}

make_result <- function(req, source_mode, sheet_url, report_type, month, year) {
  year <- as.integer(year)
  if (is.na(year) || year < 2020 || year > 2100) stop("Choose a valid year.")
  src <- read_request_source(req, source_mode %or% "live", sheet_url %or% "", year)
  if (identical(report_type, "yearly")) return(build_yearly_report(src, year))
  template <- resolve_template(req, "recharge_template", "monthly recharge Excel template")
  bulk_template <- resolve_template(req, "bulk_template", "S&S Bulk Import Excel template")
  on.exit(unlink(c(template, bulk_template)), add = TRUE)
  result <- build_report(src, template, month %or% "", year)
  result$ss_bulk <- build_ss_bulk_import_workbook(
    result$bulk_import, bulk_template, month, year, result$rate_table
  )
  result
}

summary_payload <- function(result, report_type, month, year) {
  total <- sum(result$bulk_import$Cost, na.rm = TRUE)
  output <- list(
    report_type = report_type, year = as.integer(year),
    total = total, total_formatted = sprintf("$%s", formatC(total, format = "f", digits = 2, big.mark = ",")),
    bulk_import_rows = nrow(result$bulk_import), excluded_rows = result$summary$excluded_n,
    flagged_rows = nrow(result$summary$flags)
  )
  if (report_type == "monthly") {
    output$month <- month
    output$main_rows <- result$summary$main_n
    output$exploris_rows <- result$summary$expl_n
    output$exploris_labs <- result$summary$labs
    lab_totals <- result$bulk_import %>%
      dplyr::group_by(Lab) %>%
      dplyr::summarise(value = sum(Cost, na.rm = TRUE), .groups = "drop") %>%
      dplyr::arrange(dplyr::desc(value)) %>%
      utils::head(6)
    service_totals <- result$bulk_import %>%
      dplyr::group_by(Service) %>%
      dplyr::summarise(value = sum(Cost, na.rm = TRUE), rows = dplyr::n(), .groups = "drop") %>%
      dplyr::arrange(dplyr::desc(value))
    output$chart <- list(
      sections = list(
        list(label = "Metabolomics Center", value = result$summary$main_total),
        list(label = "Eddy / Exploris", value = result$summary$expl_total)
      ),
      labs = lapply(seq_len(nrow(lab_totals)), function(i) {
        list(label = lab_totals$Lab[i], value = lab_totals$value[i])
      }),
      services = lapply(seq_len(nrow(service_totals)), function(i) {
        list(label = service_totals$Service[i], value = service_totals$value[i],
             rows = service_totals$rows[i])
      })
    )
    if (!is.null(result$ss_bulk)) {
      output$ss_upload_rows <- result$ss_bulk$upload_rows
      output$ss_review_rows <- result$ss_bulk$review_rows
      output$ss_upload_total <- result$ss_bulk$upload_total
      output$ss_review_total <- result$ss_bulk$review_total
    }
  } else {
    output$rows <- result$summary$row_n
    output$unrecognized_month_tags <- result$summary$unrecognized_n
  }
  output
}

#* @post /api/bulk-import
#* @parser json
#* @serializer contentType list(type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
function(req, res, source_mode = "live", sheet_url = "", report_type = "monthly",
         month = "July", year = format(Sys.Date(), "%Y")) {
  tryCatch({
    if (report_type != "monthly") stop("The S&S Bulk Import is generated for one month at a time.")
    result <- make_result(req, source_mode, sheet_url, report_type, month, year)
    if (is.null(result$ss_bulk)) stop("Choose the S&S Bulk Import Excel template in the website.")
    path <- tempfile(fileext = ".xlsx")
    on.exit(unlink(path), add = TRUE)
    saveWorkbook(result$ss_bulk$workbook, path, overwrite = TRUE)
    repair_xlsx_drawing_refs(path)
    filename <- sprintf("S&S Recharge_Bulk Import-Metabolomics_62018_%s %s.xlsx", month, year)
    res$setHeader("Content-Disposition", sprintf('attachment; filename="%s"', filename))
    readBin(path, "raw", n = file.info(path)$size)
  }, error = function(e) {
    res$status <- 400
    res$setHeader("Content-Type", "application/json")
    charToRaw(jsonlite::toJSON(list(error = conditionMessage(e)), auto_unbox = TRUE))
  })
}

#* @filter cors
function(req, res) {
  allow_browser(res)
  if (identical(req$REQUEST_METHOD, "OPTIONS")) {
    res$status <- 204
    return(list())
  }
  plumber::forward()
}

#* @get /api/templates
#* @serializer unboxedJSON
function() {
  list(recharge_template = saved_template_info("recharge_template"),
       bulk_template = saved_template_info("bulk_template"))
}

#* @get /api/health
#* @serializer unboxedJSON
function() list(ok = TRUE, service = "metabolomics-recharges")

#* @post /api/preview
#* @parser json
#* @serializer unboxedJSON
function(req, res, source_mode = "live", sheet_url = "", report_type = "monthly",
         month = "July", year = format(Sys.Date(), "%Y")) {
  tryCatch({
    result <- make_result(req, source_mode, sheet_url, report_type, month, year)
    summary_payload(result, report_type, month, year)
  }, error = function(e) {
    res$status <- 400
    list(error = conditionMessage(e))
  })
}

#* @post /api/report
#* @parser json
#* @serializer contentType list(type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
function(req, res, source_mode = "live", sheet_url = "", report_type = "monthly",
         month = "July", year = format(Sys.Date(), "%Y")) {
  tryCatch({
    result <- make_result(req, source_mode, sheet_url, report_type, month, year)
    path <- tempfile(fileext = ".xlsx")
    on.exit(unlink(path), add = TRUE)
    saveWorkbook(result$workbook, path, overwrite = TRUE)
    repair_xlsx_drawing_refs(path)
    filename <- if (report_type == "yearly") sprintf("Metabolomics Center Yearly Report %s.xlsx", year) else sprintf("Metabolomics Center Recharges Report %s-%02d.xlsx", year, match(month, MONTH_NAMES))
    res$setHeader("Content-Disposition", sprintf('attachment; filename="%s"', filename))
    readBin(path, "raw", n = file.info(path)$size)
  }, error = function(e) {
    res$status <- 400
    res$setHeader("Content-Type", "application/json")
    charToRaw(jsonlite::toJSON(list(error = conditionMessage(e)), auto_unbox = TRUE))
  })
}
