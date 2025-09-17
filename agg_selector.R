## --------------------------------
##
## FILE NAME: CSC AGGREGATE SELECTOR
## AUTHOR: Ariya Hagh
## MODIFIED: 2025-09-09
## EMAIL: ahagh@worldbank.org
##
## --------------------------------
## NOTES:  
##
## --------------------------------
## PREAMBLE:
##
setwd("C:/Users/wb519588/OneDrive - WBG/Documents/Scorecard Implementation/Reporting Cycle - FY25/FY25 Tables/Aggregate Selector/")
options(scipen = 4, digits = 4)     # Remove for Scientific Notation


## --------------------------------

# app.R — STEP 7 (Country Groups button-checkbox filter + final tweaks)
# - Cyborg theme + Helvetica font
# - Indicator multi-select (ind_print_code)
# - Aggregates toggle (REGION/ACW + T/F/Y)
# - Demographic switches (Female/Youth/Disability)
# - Institution, Income Groups, Regions, Country Groups as button-style checkboxes (2 columns)
# - Download current view to Excel
# - Global Reset button clears all filters and turns Aggregates OFF
# - NEW: "Push reset to begin." label above Reset
# - NEW: Youth & Female columns in table/export with requested mappings

# install.packages(c("shinyWidgets","writexl"))  # if not installed yet

library(shiny)
library(bslib)
library(readr)
library(dplyr)
library(DT)
library(shinyWidgets)  # switchInput, checkboxGroupButtons
library(writexl)       # write_xlsx for Excel export

DATA_PATH <- "csctables_bulkdata.csv"

# ---------- Module: Indicator Code Filter ----------
mod_indicator_filter_ui <- function(id) {
  ns <- NS(id)
  tagList(
    selectInput(
      ns("ind_codes"),
      label = "CTRL+Click to select multiple",
      choices = NULL, selected = NULL,
      multiple = TRUE, selectize = FALSE, size = 10
    ),
    actionButton(
      ns("btn_agg"),
      label  = "Aggregates",
      class  = "btn btn-outline-success btn-sm"
    )
  )
}

mod_indicator_filter_server <- function(id, data_r) {
  moduleServer(id, function(input, output, session) {
    observeEvent(data_r(), {
      df <- data_r()
      validate(need("ind_print_code" %in% names(df),
                    "Column 'ind_print_code' not found in csctables_bulkdata.csv"))
      codes <- df$ind_print_code |> as.character() |> unique()
      codes <- codes[!is.na(codes) & nzchar(codes)]
      codes <- sort(codes)
      updateSelectInput(session, "ind_codes", choices = codes)
    })
    reactive(input$ind_codes)  # vector of selected codes
  })
}

# ---------- Module: Demographic Filters (switches) ----------
mod_demo_filters_ui <- function(id) {
  ns <- NS(id)
  tagList(
    tags$h5("DEMOGRAPHICS"),
    switchInput(ns("sex_on"),   label = "Female",     value = FALSE, size = "small"),
    switchInput(ns("age_on"),   label = "Youth",      value = FALSE, size = "small"),
    switchInput(ns("disab_on"), label = "Disability", value = FALSE, size = "small")
  )
}

mod_demo_filters_server <- function(id) {
  moduleServer(id, function(input, output, session) {
    reactive(list(
      sex_val   = if (isTRUE(input$sex_on))   "F"       else "_T",
      age_val   = if (isTRUE(input$age_on))   "Y14T24"  else "_T",
      disab_val = if (isTRUE(input$disab_on)) "Yes"     else "_T"
    ))
  })
}

# ---------- Module: Institution Filter (button-style checkboxes, 2 columns) ----------
mod_institution_filter_ui <- function(id) {
  ns <- NS(id)
  org_choices <- c("WBG","WB","IFC","MIGA","IDA","IBRD")
  tagList(
    tags$h5("INSTITUTION"),
    div(
      class = "two-col-btns",
      checkboxGroupButtons(
        inputId   = ns("orgs"),
        label     = NULL,
        choices   = org_choices,
        selected  = org_choices,  # default: all on
        status    = "success",
        size      = "sm",
        checkIcon = list(yes = icon("check")),
        justified = FALSE
      )
    )
  )
}

mod_institution_filter_server <- function(id) {
  moduleServer(id, function(input, output, session) {
    reactive(input$orgs)
  })
}

# ---------- Module: Income Groups Filter (button-style checkboxes, 2 columns) ----------
mod_income_filter_ui <- function(id) {
  ns <- NS(id)
  income_choices <- c("LIC","LMC","UMC","HIC","NA")
  tagList(
    tags$h5("INCOME GROUPS"),
    div(
      class = "two-col-btns",
      checkboxGroupButtons(
        inputId   = ns("income"),
        label     = NULL,
        choices   = income_choices,
        selected  = income_choices,   # default: all on
        status    = "success",
        size      = "sm",
        checkIcon = list(yes = icon("check")),
        justified = FALSE
      )
    )
  )
}

mod_income_filter_server <- function(id) {
  moduleServer(id, function(input, output, session) {
    reactive(input$income)
  })
}

# ---------- Module: Regions Filter (button-style checkboxes, 2 columns) ----------
mod_region_filter_ui <- function(id) {
  ns <- NS(id)
  region_choices <- c("AFE","AFW","EAP","ECA","LCR","MNAP","SAR")
  region_values  <- c("AFE","AFW","EAP","ECA","LCR","MENAAP","SAR")
  names(region_values) <- region_choices  # display -> value
  tagList(
    tags$h5("REGIONS"),
    div(
      class = "two-col-btns",
      checkboxGroupButtons(
        inputId   = ns("regions"),
        label     = NULL,
        choices   = region_values,
        selected  = region_values,     # default: all on
        status    = "success",
        size      = "sm",
        checkIcon = list(yes = icon("check")),
        justified = FALSE
      )
    )
  )
}

mod_region_filter_server <- function(id) {
  moduleServer(id, function(input, output, session) {
    reactive(input$regions)  # vector of region codes (e.g., "AFE","MENAAP")
  })
}

# ---------- Module: Country Groups Filter (button-style checkboxes, 2 columns) ----------
mod_country_filter_ui <- function(id) {
  ns <- NS(id)
  country_choices <- c("FCS","LDC","SIDS","SS")
  tagList(
    tags$h5("COUNTRY GROUPS"),
    div(
      class = "two-col-btns",
      checkboxGroupButtons(
        inputId   = ns("country"),
        label     = NULL,
        choices   = country_choices,
        selected  = country_choices,   # default: all on
        status    = "success",
        size      = "sm",
        checkIcon = list(yes = icon("check")),
        justified = FALSE
      )
    )
  )
}

mod_country_filter_server <- function(id) {
  moduleServer(id, function(input, output, session) {
    reactive(input$country)  # vector of selected ref_area_type_code values
  })
}

# ---------- Module: Preview Panel (with Download) ----------
mod_preview_ui <- function(id) {
  ns <- NS(id)
  tagList(
    div(
      class = "mb-2 d-flex flex-wrap align-items-center gap-2",
      strong("Filtered rows: "), textOutput(ns("n_rows"), inline = TRUE),
      span("  |  "), strong("Selected code(s): "), textOutput(ns("sel_codes"), inline = TRUE),
      span("  |  "), strong("Aggregates: "), textOutput(ns("agg_state"), inline = TRUE),
      div(style = "flex: 1 1 auto;"),
      downloadButton(ns("download_xlsx"), "Download Excel", class = "btn btn-success btn-sm")
    ),
    DTOutput(ns("tbl"))
  )
}

mod_preview_server <- function(id, data_r, selected_codes_r, agg_on_r,
                               demo_vals_r, selected_orgs_r, selected_income_r,
                               selected_regions_r, selected_country_r) {
  moduleServer(id, function(input, output, session) {
    
    filtered_r <- reactive({
      df        <- data_r()
      sel       <- selected_codes_r()
      orgs      <- selected_orgs_r()
      demo      <- demo_vals_r()
      agg       <- agg_on_r()
      incomes   <- selected_income_r()
      regions   <- selected_regions_r()
      countries <- selected_country_r()
      
      # Ensure required columns exist
      need_cols <- c(
        "sex_disaggregate_code","age_disaggregate_code","disability_disaggregate_code",
        "org_code","ref_area_type_code","ref_area_code"
      )
      validate(need(all(need_cols %in% names(df)),
                    "CSV is missing one or more required columns for filtering."))
      
      # Indicator filter
      if (!is.null(sel) && length(sel) > 0) {
        df <- df %>% filter(ind_print_code %in% sel)
      }
      
      # Institution filter
      if (!is.null(orgs) && length(orgs) > 0) {
        df <- df %>% filter(org_code %in% orgs)
      }
      
      # Aggregates ON: restrict to REGION/ACW + T/F/Y triplets
      if (isTRUE(agg)) {
        df <- df %>%
          filter(
            ref_area_type_code == "REGION",
            ref_area_code      == "ACW"
          ) %>%
          filter(
            (sex_disaggregate_code == "_T" & age_disaggregate_code == "_T"     & disability_disaggregate_code == "_T") |
              (sex_disaggregate_code == "F"  & age_disaggregate_code == "_T"     & disability_disaggregate_code == "_T") |
              (sex_disaggregate_code == "_T" & age_disaggregate_code == "Y14T24" & disability_disaggregate_code == "_T")
          )
      } else {
        # Aggregates OFF: use the three switches (single combo)
        df <- df %>%
          filter(
            sex_disaggregate_code        == demo$sex_val,
            age_disaggregate_code        == demo$age_val,
            disability_disaggregate_code == demo$disab_val
          )
      }
      
      # Income Groups filter (INCOME type + selected codes; keeps literal "NA" option)
      df <- df %>% mutate(ref_area_code_fix = if_else(is.na(ref_area_code), "NA", as.character(ref_area_code)))
      if (!is.null(incomes) && length(incomes) > 0) {
        df <- df %>%
          filter(
            ref_area_type_code == "INCOME",
            ref_area_code_fix %in% incomes
          )
      }
      
      # Regions filter (REGION type + selected region codes)
      if (!is.null(regions) && length(regions) > 0) {
        df <- df %>%
          filter(
            ref_area_type_code == "REGION",
            ref_area_code %in% regions
          )
      }
      
      # Country Groups filter (ref_area_type_code ∈ {FCS, LDC, SIDS, SS})
      if (!is.null(countries) && length(countries) > 0) {
        df <- df %>%
          filter(ref_area_type_code %in% countries)
      }
      
      df
    })
    
    view_r <- reactive({
      df <- filtered_r()
      validate(need(all(c(
        "ind_print_name","org_code","ref_area_name",
        "ind_achieved_val","achieved_uom_display_code",
        "ind_expected_val","expected_uom_display_code",
        "age_disaggregate_code","sex_disaggregate_code"
      ) %in% names(df)), "One or more required columns are missing in the CSV for preview."))
      
      df %>%
        transmute(
          Indicator       = ind_print_name,
          Youth           = dplyr::case_when(
            age_disaggregate_code == "_T"     ~ "TOT",
            age_disaggregate_code == "Y14T24" ~ "YTH",
            TRUE ~ as.character(age_disaggregate_code)
          ),
          Female          = dplyr::case_when(
            sex_disaggregate_code == "_T" ~ "TOT",
            sex_disaggregate_code == "F"  ~ "FEM",
            TRUE ~ as.character(sex_disaggregate_code)
          ),
          Institution     = org_code,
          `Ref. Area`     = ref_area_name,
          `Res. Achieved` = ind_achieved_val,
          `Ach. UoM`      = achieved_uom_display_code,
          `Res. Expected` = ind_expected_val,
          `Exp. UoM`      = expected_uom_display_code
        )
    })
    
    output$n_rows <- renderText(nrow(view_r()))
    output$sel_codes <- renderText({
      sel <- selected_codes_r()
      if (is.null(sel) || !length(sel)) "All" else paste(sel, collapse = ", ")
    })
    output$agg_state <- renderText(if (isTRUE(agg_on_r())) "ON" else "OFF")
    
    output$tbl <- renderDT({
      datatable(
        view_r(),
        rownames = FALSE,
        options = list(pageLength = 25, scrollX = TRUE)
      )
    })
    
    # Download current view to Excel
    output$download_xlsx <- downloadHandler(
      filename = function() paste0("scorecard_filtered_", Sys.Date(), ".xlsx"),
      content  = function(file) {
        write_xlsx(view_r(), path = file)
      }
    )
  })
}

# ---------- UI ----------
ui <- page_sidebar(
  title = "Scorecard Aggregates Explorer",
  theme = bs_theme(version = 5, bootswatch = "cyborg"),
  tags$head(tags$style(HTML("
    body, .dataTables_wrapper, table.dataTable, .navbar, .nav-link {
      font-family: 'Helvetica', Helvetica, monospace !important;
      font-size: 13px;
    }
    .sidebar, .sidebar * { font-size: 12px !important; }
    .guide-text { color: #ffffff !important; } /* guidance text in white */
    /* Two-column layout for button-style checkbox groups */
    .two-col-btns .btn-group { display: flex; flex-wrap: wrap; gap: 6px 8px; }
    .two-col-btns .btn-group .btn { flex: 0 0 calc(50% - 8px); } /* 2 columns */
  "))),
  sidebar = sidebar(
    div(class = "guide-text mb-1", "Push reset to begin."),
    actionButton("reset", "Reset", class = "btn btn-warning btn-sm mb-2"),
    h4("FILTERS"),
    mod_indicator_filter_ui("pick_indicator"),
    tags$hr(),
    mod_demo_filters_ui("demo"),
    tags$hr(),
    mod_institution_filter_ui("orgs"),
    tags$hr(),
    mod_income_filter_ui("income"),
    tags$hr(),
    mod_region_filter_ui("regions"),
    tags$hr(),
    mod_country_filter_ui("country")
  ),
  mod_preview_ui("preview")
)

# ---------- Server ----------
server <- function(input, output, session) {
  data_r <- reactive({
    validate(need(file.exists(DATA_PATH),
                  paste0("File not found: ", DATA_PATH)))
    df <- read_csv(DATA_PATH, show_col_types = FALSE)
    validate(need(all(c(
      "ind_print_code","ind_print_name",
      "sex_disaggregate_code","age_disaggregate_code","disability_disaggregate_code",
      "org_code","ref_area_name",
      "ind_achieved_val","achieved_uom_display_code",
      "ind_expected_val","expected_uom_display_code",
      "ref_area_type_code","ref_area_code"
    ) %in% names(df)), "CSV is missing one or more required columns."))
    df
  })
  
  # Indicator codes
  selected_codes_r <- mod_indicator_filter_server("pick_indicator", data_r)
  
  # Aggregates state (toggle via button clicks)
  agg_on <- reactiveVal(FALSE)
  observeEvent(input[["pick_indicator-btn_agg"]], {
    agg_on(!agg_on())
  })
  
  # Modules: Demographics, Institution, Income, Regions, Country Groups
  demo_vals_r <- mod_demo_filters_server("demo")
  orgs_r      <- mod_institution_filter_server("orgs")
  incomes_r   <- mod_income_filter_server("income")
  regions_r   <- mod_region_filter_server("regions")
  country_r   <- mod_country_filter_server("country")
  
  # Reset: clear all selections and set Aggregates OFF
  observeEvent(input$reset, {
    updateSelectInput(session, "pick_indicator-ind_codes", selected = character(0))
    updateSwitchInput(session, "demo-sex_on",   value = FALSE)
    updateSwitchInput(session, "demo-age_on",   value = FALSE)
    updateSwitchInput(session, "demo-disab_on", value = FALSE)
    updateCheckboxGroupButtons(session, "orgs-orgs",       selected = character(0))
    updateCheckboxGroupButtons(session, "income-income",   selected = character(0))
    updateCheckboxGroupButtons(session, "regions-regions", selected = character(0))
    updateCheckboxGroupButtons(session, "country-country", selected = character(0))
    agg_on(FALSE)
  })
  
  mod_preview_server(
    "preview",
    data_r,
    selected_codes_r,
    agg_on,
    demo_vals_r,
    orgs_r,
    incomes_r,
    regions_r,
    country_r
  )
}

shinyApp(ui, server)
