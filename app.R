library(shiny)
source("met_ctr_monthly_yearly_reports.R")

MONTHS <- c("January","February","March","April","May","June",
            "July","August","September","October","November","December")

ui <- fluidPage(
  titlePanel("Metabolomics Center Recharges Report"),
  sidebarLayout(
    sidebarPanel(
      radioButtons("report_type", "Report type",
                   choices = c("Monthly recharges report" = "monthly",
                               "Yearly rollup" = "yearly"),
                   selected = "monthly"),

      radioButtons("source_mode", "Where to read DATASETS LOG from",
                   choices = c("Upload a CSV export" = "upload",
                               "Read live from Google Sheets" = "live"),
                   selected = "upload"),

      conditionalPanel(
        condition = "input.source_mode == 'upload'",
        p("In Google Sheets, open DATASETS LOG, then ",
          strong("File > Download > Comma Separated Values (.csv)"), "."),
        fileInput("csv_file", "Upload that CSV file", accept = ".csv")
      ),
      conditionalPanel(
        condition = "input.source_mode == 'live'",
        textInput("sheet_url", "DATASETS LOG Google Sheet URL",
                  placeholder = "https://docs.google.com/spreadsheets/d/..."),
        helpText("First use on a machine will open a browser window asking you to ",
                 "sign in and allow access - that's a one-time step.")
      ),

      conditionalPanel(
        condition = "input.report_type == 'monthly'",
        selectInput("month", "Month to generate", choices = MONTHS,
                    selected = format(Sys.Date() - 30, "%B"))
      ),
      numericInput("year", "Year", value = as.integer(format(Sys.Date(), "%Y")),
                   min = 2020, max = 2100, step = 1),

      actionButton("go", "Generate Report", class = "btn-primary"),
      br(), br(),
      uiOutput("download_ui")
    ),
    mainPanel(
      h4("Summary"),
      verbatimTextOutput("summary_text"),
      h4("Items to double-check"),
      p("These were auto-filled from a fee amount because DATASETS LOG didn't have a normal service description in that row. The dollar amounts are correct either way - only double-check the text label."),
      tableOutput("flags_table"),
      h4("Rows left out"),
      p("Rows that matched but had a # Samples/hours or Fee/sample that wasn't a number - never silently dropped from the total, shown here (and in the 'Excluded rows' sheet of the download) so they can be fixed and rerun."),
      tableOutput("excluded_table")
    )
  )
)

server <- function(input, output, session) {
  loaded_source <- eventReactive(input$go, {
    if (input$source_mode == "upload") {
      req(input$csv_file)
      load_datasets_log(input$csv_file$datapath)
    } else {
      req(input$sheet_url)
      load_datasets_log_live(input$sheet_url, input$year)
    }
  })

  result <- eventReactive(input$go, {
    tryCatch({
      src <- loaded_source()
      if (input$report_type == "monthly") {
        build_report(src, "master_template.xlsx", input$month, input$year)
      } else {
        build_yearly_report(src, input$year)
      }
    }, error = function(e) {
      showNotification(conditionMessage(e), type = "error", duration = NULL)
      NULL
    })
  })

  output$summary_text <- renderText({
    res <- result()
    req(res)
    total_dollars <- sum(res$bulk_import$Cost, na.rm = TRUE)
    total_str <- formatC(total_dollars, format = "f", digits = 2, big.mark = ",")
    if (input$report_type == "monthly") {
      sprintf(
        "Month: %s %d\nTotal Recharges: $%s\nMain table rows: %d\nEddy/Exploris rows: %d (labs: %s)\nBulk Import rows: %d\nRows left out: %d\nItems flagged for review: %d",
        input$month, input$year, total_str, res$summary$main_n, res$summary$expl_n,
        paste(res$summary$labs, collapse = ", "), nrow(res$bulk_import),
        res$summary$excluded_n, nrow(res$summary$flags)
      )
    } else {
      sprintf(
        "Year: %d\nTotal Recharges: $%s\nRows: %d\nBulk Import rows: %d\nRows left out: %d\nUnrecognized Recharge Month tags: %d\nItems flagged for review: %d",
        input$year, total_str, res$summary$row_n, nrow(res$bulk_import),
        res$summary$excluded_n, res$summary$unrecognized_n, nrow(res$summary$flags)
      )
    }
  })

  output$flags_table <- renderTable({
    res <- result()
    req(res)
    if (nrow(res$summary$flags) == 0) {
      data.frame(Note = "None - nothing needed manual review.")
    } else {
      res$summary$flags
    }
  })

  output$excluded_table <- renderTable({
    res <- result()
    req(res)
    res$excluded
  })

  output$download_ui <- renderUI({
    res <- result()
    req(res)
    downloadButton("download", "Download Report (.xlsx)", class = "btn-success")
  })

  output$download <- downloadHandler(
    filename = function() {
      if (input$report_type == "monthly") {
        sprintf("Metabolomics Center Recharges Report %d-%02d.xlsx",
                input$year, match(input$month, MONTHS))
      } else {
        sprintf("Metabolomics Center Yearly Report %d.xlsx", input$year)
      }
    },
    content = function(file) {
      res <- result()
      saveWorkbook(res$workbook, file, overwrite = TRUE)
      repair_xlsx_drawing_refs(file)
    }
  )
}

shinyApp(ui, server)
