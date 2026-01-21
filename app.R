# app.R --------------------------------------------------------------
# Ridership Allocation Explorer (simplified: SEGMENTOS needs **only one sheet**)
# -------------------------------------------------------------------

# ── packages ────────────────────────────────────────────────────────
library(shiny)
library(readxl)
library(dplyr)
library(tidyr)
library(purrr)
library(stringr)
library(DT)
library(writexl)

# ── helpers ─────────────────────────────────────────────────────────
apply_route_map <- function(df, map_path) {
  if (!"route_short_name" %in% names(df)) {
    if ("ROUTE" %in% names(df)) {
      df <- df %>% mutate(route_short_name = as.character(ROUTE))
    } else {
      stop("Need a `route_short_name` or `ROUTE` column in SEGMENTOS.")
    }
  }
  if (is.null(map_path) || !file.exists(map_path)) return(df)
  
  mapping <- read.csv(map_path, stringsAsFactors = FALSE, strip.white = TRUE)
  if (!all(c("old", "new") %in% names(mapping))) return(df)
  
  df %>%
    left_join(mapping, by = c("route_short_name" = "old")) %>%
    mutate(route_short_name = coalesce(new, route_short_name)) %>%
    select(-new)
}

# -------------------------------------------------------------------
# allocate_ridership() now assumes **SEGMENTOS workbooks have just ONE sheet**
# -------------------------------------------------------------------
allocate_ridership <- function(seg_path,
                               times_path,
                               route_map_path = NULL,
                               inbound_vals   = c("East", "North"),
                               outbound_vals  = c("South", "West"),
                               loop_vals      = c("Circular", "Loop"),
                               seg2_path      = NULL,
                               seg_sheet      = 1,      # <‑‑ NEW (index or name)
                               times_sheet    = 6) {    # keep existing TIMES logic
  
  # 1) Ingest ---------------------------------------------------------
  SEGMENTOS <- if (!is.null(seg2_path) && file.exists(seg2_path)) {
    read_xlsx(seg2_path, sheet = seg_sheet, .name_repair = "unique") %>%
      rename(SEGMENT2 = `APPROVED SEGMENTS`) %>%
      apply_route_map(route_map_path)
  } else {
    read_xlsx(seg_path, sheet = seg_sheet, .name_repair = "unique") %>%
      apply_route_map(route_map_path)
  }
  
  TIMES <- read_xlsx(times_path, sheet = times_sheet, .name_repair = "unique")
  
  # 2) Build TIME‑of‑day percentages ---------------------------------
  time_period_cols <- TIMES %>% select(-1, -2, -dplyr::last_col()) %>% names()
  TIMES <- TIMES %>%
    mutate(across(all_of(time_period_cols), as.numeric)) %>%
    mutate(across(all_of(time_period_cols), ~ .x / Total, .names = "{.col}_pct"))
  
  # 3) Parse LINE & DIRECTION from ETC_ROUTE_ID ----------------------
  data1 <- SEGMENTOS %>%
    mutate(
      temp      = str_split(ETC_ROUTE_ID, "_"),
      LINE_DIR  = map_chr(temp, ~ .x[3]),
      LINE_ID   = str_extract(LINE_DIR, "^[0-9]+"),
      DIRECTION = map_chr(temp, ~ .x[4]),
      LINE      = coalesce(LINE_ID, route_short_name)
    ) %>%
    select(-temp, -LINE_DIR, -LINE_ID) %>%
    mutate(across(
      -matches("^(Boarding|Alighting|TOTAL_ON|num_of_segments|TOTAL_OFF|TOTAL_OFF_adjusted|TOTAL_RIDERSHIP|CUMM_TOTAL|TOTAL_DIRECTOPM|%_OF_RIDERS)$"),
      as.character
    ))
  
  # 4) Munge TIMES and map directions to codes -----------------------
  inbound_vals  <- trimws(inbound_vals)
  outbound_vals <- trimws(outbound_vals)
  loop_vals     <- trimws(loop_vals)
  
  line_col <- names(TIMES)[1]
  dir_col  <- names(TIMES)[2]
  
  data2 <- TIMES %>%
    mutate(
      LINE      = as.character(.data[[line_col]]),
      DIRECTION = as.character(.data[[dir_col]])
    ) %>%
    mutate(
      DIRECTION = case_when(
        DIRECTION %in% inbound_vals  ~ "00",
        DIRECTION %in% outbound_vals ~ "01",
        DIRECTION %in% loop_vals     ~ "02",
        TRUE                         ~ DIRECTION
      )
    ) %>%
    select(-all_of(c(line_col, dir_col)))
  
  # 5) Merge & allocate ----------------------------------------------
  merged <- data1 %>% left_join(data2, by = c("LINE", "DIRECTION"))
  
  pct_cols <- names(merged)[grep("_pct$", names(merged))]
  for (i in seq_along(pct_cols)) {
    pct <- pct_cols[i]
    merged <- merged %>%
      mutate(!!paste0("X", i, "_ON")  := Boarding            * .data[[pct]],
             !!paste0("X", i, "_OFF") := TOTAL_OFF_adjusted * .data[[pct]])
  }
  
  # 6) Totals ---------------------------------------------------------
  add_totals <- function(df, by_cols, suffix) {
    for (i in seq_along(pct_cols)) {
      df <- df %>%
        group_by(across(all_of(by_cols))) %>%
        mutate(
          !!paste0("TOTAL_ON",  suffix, i) := sum(.data[[paste0("X", i, "_ON")]],  na.rm = TRUE),
          !!paste0("TOTAL_OFF", suffix, i) := sum(.data[[paste0("X", i, "_OFF")]], na.rm = TRUE)
        ) %>%
        ungroup()
    }
    df
  }
  merged <- merged |> add_totals("ETC_ROUTE_ID", "_")
  merged <- merged |> mutate(ETC_ROUTE = sub("_\\d+$", "", ETC_ROUTE_ID)) |>
    add_totals("ETC_ROUTE", "_ROUTE") |>
    add_totals(character(0), "_SYS_LEV")
  
  # 7) Assemble final dataset ----------------------------------------
  final <- merged %>%
    select(ETC_ROUTE_ID, ETC_STOP_ID, SEGMENT,
           matches("_ON$|_OFF$|^TOTAL_"))
  
  summary_tbl <- final %>%
    group_by(ETC_ROUTE_ID, SEGMENT) %>%
    summarise(across(where(is.numeric), sum, na.rm = TRUE), .groups = "drop")
  
  list(full = final, summary = summary_tbl)
}

# ── UI ──────────────────────────────────────────────────────────────
ui <- fluidPage(
  titlePanel("Ridership Allocation Explorer"),
  sidebarLayout(
    sidebarPanel(
      fileInput("segments",  "SEGMENTOS Excel (.xlsx)",            accept = c(".xlsx", ".xls")),
      fileInput("segments2", "Updated SEGMENTOS (optional .xlsx)", accept = c(".xlsx", ".xls")),
      fileInput("times",     "TIMES Excel (.xlsx)",                accept = c(".xlsx", ".xls")),
      fileInput("map",       "Route Rename CSV (optional)",        accept = ".csv"),
      textInput("d00", "Values → '00' (comma‑sep.)", value = "East,North"),
      textInput("d01", "Values → '01' (comma‑sep.)", value = "South,West"),
      textInput("d02", "Values → '02' (comma‑sep.)", value = "Circular,Loop"),
      actionButton("go", "Process & Display", class = "btn-primary"),
      downloadButton("download_xlsx", "Download Excel")
    ),
    mainPanel(
      tabsetPanel(type = "pills",
                  tabPanel("Final Data",    br(), DTOutput("tbl_final")),
                  tabPanel("Route Summary", br(), DTOutput("tbl_summary"))
      )
    )
  )
)

# ── server ─────────────────────────────────────────────────────────
server <- function(input, output, session) {
  processed <- eventReactive(input$go, {
    req(input$segments, input$times)
    allocate_ridership(
      seg_path        = input$segments$datapath,
      seg2_path       = if (is.null(input$segments2)) NULL else input$segments2$datapath,
      times_path      = input$times$datapath,
      route_map_path  = if (is.null(input$map)) NULL else input$map$datapath,
      inbound_vals    = unlist(strsplit(input$d00, ",")),
      outbound_vals   = unlist(strsplit(input$d01, ",")),
      loop_vals       = unlist(strsplit(input$d02, ",")),
      seg_sheet       = 1,          # <‑‑ read FIRST sheet only
      times_sheet     = 6           # keep existing TIMES sheet logic
    )
  })
  
  output$tbl_final   <- renderDT(processed()$full,
                                 options = list(pageLength = 25, scrollX = TRUE))
  output$tbl_summary <- renderDT(processed()$summary,
                                 options = list(pageLength = 25, scrollX = TRUE))
  
  output$download_xlsx <- downloadHandler(
    filename = function() paste0("ridership_allocation_", Sys.Date(), ".xlsx"),
    content  = function(file) {
      res <- processed(); req(res)
      write_xlsx(list(Full_Data = res$full, Route_Summary = res$summary), path = file)
    }
  )
}

# ── launch app ─────────────────────────────────────────────────────
shinyApp(ui, server)


