#################
# LOAD PACKAGES
#################

library(openxlsx)
library(dplyr)
library(stringr)
library(purrr)
library(tibble)

#################
# 1. FILE PATHS AND OUTPUT SHEET NAMES
# This R project must be in the same folder location as the QA species data first!
#################

input_path <- "QA 2026 Species data.xlsx" # Edit the year/file name accordingly

if (!file.exists(input_path)) {
  stop(
    paste("Input file not found:", input_path),
    call. = FALSE
  )
}

output_path <- paste0(
  tools::file_path_sans_ext(input_path),
  " - species comparison output.xlsx"
)

# set the sheets which will be added onto the output file
combined_sheet <- "Species comparison combined"
summary_sheet <- "Species plot summary"
species_audit_sheet <- "Species audit"


#################
# 2. DEFINE WHICH SOURCE SHEETS TO PROCESS
#################

# source_mode:
# "separate" = QA and OS are stored in separate worksheets (i.e., for bryos, vasc)
# "combined" = QA and OS are identified by a Recorded at column 

sheet_config <- tribble(
  ~source_mode, ~qa_sheet,         ~os_sheet,         ~combined_source_sheet, ~species_type,          ~name_column,      ~cover_column,                                         ~recorded_at_column,
  
  "separate",   "QA V Plot vasc",  "OS V Plot vasc",  NA_character_,          "Vascular plant",       "Species present", "Cover %",                                             NA_character_, 
  
  "separate",   "QA V Plot Bryos", "OS V Plot Bryos", NA_character_,          "Bryophyte",            "Species present", "Cover %",                                             NA_character_,  
  
  "combined",   NA_character_,     NA_character_,      "H30 Woody",            "Woody",                 "Species present", "Cover %",                                             "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "H30 Invasives",        "Invasive",              "Species present", "Cover %",                                             "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "H30 Bioindicators",    "Bioindicator",          "Genus",           NA_character_,                                          "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "H2 Bryos",             "Bryophyte",             "Species present", "Cover %",                                             "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "R Vasc",               "Vascular plant",        "Species present", "Cover %",                                             "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "R Bryos",              "Bryophyte",             "Species present", "Cover %",                                             "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "R Invasives",          "Invasive",              "Species present", "Cover %",                                             "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "H2 Vasc",              "Vascular plant",        "Species present", "Cover %",                                             "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "P Vegetation",         "Pond vegetation",       "Species present", NA_character_,                                          "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "P Invasives",          "Invasive",              "Species present", NA_character_,                                          "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "P Trees within",       "Tree within pond",      "Species present", "% of trees within pond that are this species",         "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "P Trees outside",      "Tree surrounding pond", "Species present", "% of trees surrounding pond that are this species",    "Recorded at",
  
  "combined",   NA_character_,     NA_character_,      "T Bioindicators",      "Bioindicator",          "Genus",           "% Cover in lichen plot (50-150cm above ground)",        "Recorded at"
)


#################
# 3. HELPER FUNCTIONS
#################

# Standardise species names in case of mismatch
standardise_species_name <- function(value) {
  
  value <- as.character(value)
  value[is.na(value)] <- NA_character_ #ensure species data is character strings
  
  # Standardise casing
  value <- str_trim(value)
  value <- str_to_lower(value)
  
  # Standardise apostrophes
  value <- str_replace_all(value, "\u2019", "'")
  
  # Standardise hyphens
  value <- str_replace_all(value, "[\u2013\u2014]", "-")
  value <- str_replace_all(value, "-", "")
  
  # Replace multiple spaces with one
  value <- str_squish(value)
  
  # Standardise spacing around brackets
  value <- str_replace_all(value, "\\s*\\(\\s*", " (")
  value <- str_replace_all(value, "\\s*\\)\\s*", ")")
  
  # Remove blank and <null> names
  value[value == ""] <- NA_character_
  value[value == "<null>"] <- NA_character_
  
  value
}


first_non_empty <- function(values) {
  
  values <- as.character(values)
  
  valid_values <- values[
    !is.na(values) &
      str_trim(values) != "" &
      str_to_lower(str_trim(values)) != "<null>"
  ]
  
  if (length(valid_values) == 0) {
    return(NA_character_)
  }
  
  str_trim(valid_values[[1]])
}


first_non_missing_number <- function(values) {
  
  values <- as.numeric(values)
  valid_values <- values[!is.na(values)]
  if (length(valid_values) == 0) {
    return(NA_real_)
  }
  valid_values[[1]]
}


# join source sheets 
join_unique <- function(values) {
  
  values <- as.character(values)
  
  values <- values[
    !is.na(values) &
      str_trim(values) != "" &
      str_to_lower(str_trim(values)) != "<null>"
  ]
  values <- unique(str_trim(values))
  paste(values, collapse = " | ")
}


# convert cover values into text, to inspect duplicate records
format_cover_values <- function(values) {
  map_chr(
    values,
    function(value) {
      
      if (is.na(value)) {
        return("")
      }
      format(
        value,
        scientific = FALSE,
        trim = TRUE,
        digits = 15
      )
    }
  ) |>
    paste(collapse = " | ")
}


# standardise column titles to ensure matching across sheets
normalise_column_name <- function(value) {
  value |>
    str_trim() |>
    str_to_lower() |>
    str_replace_all("[^a-z0-9]+", "")
}


find_column <- function(
    df,
    requested_name,
    required = TRUE
) {
  
  if (
    is.null(requested_name) ||
    is.na(requested_name) ||
    requested_name == ""
  ) {
    return(NA_character_)
  }
  
  available_names <- names(df)
  
  normalised_available_names <- normalise_column_name(
    available_names
  )
  
  requested_key <- normalise_column_name(
    requested_name
  )
  
  match_position <- match(
    requested_key,
    normalised_available_names
  )
  
  # Validation check to make sure expected columns are present
  if (is.na(match_position)) {
    
    if (required) {
      stop(
        paste0(
          "Could not find column '",
          requested_name,
          "'. Available columns are: ",
          paste(available_names, collapse = ", ")
        ),
        call. = FALSE
      )
    }
    
    return(NA_character_)
  }
  
  available_names[[match_position]]
}



# Automatically detect whether cover percentages need conversion
detect_cover_format <- function(values, sheet_name) {
  
  valid_values <- values[!is.na(values)]
  
  if (length(valid_values) == 0) { # if all values are missing, continue without conversion
    return("missing")
  }
  
  # Check for invalid percentages
  if (any(valid_values < 0 | valid_values > 100)) {
    stop(
      paste(
        "Invalid cover percentages in:",
        sheet_name,
        "- values must be between 0 and 100."
      ),
      call. = FALSE
    )
  }
  
  has_decimals <- any(
    valid_values > 0 & valid_values < 1 # checks for cover data recorded as decimals, e.g., 0.2
  )
  
  has_whole_percentages <- any(
    valid_values > 1 # checks for data recorded as whole percentages, e.g., 20% - this is later transformed into 0.2
  )
  
  # Validation check: what if a sheet has mixed formats..? Error warning
  if (has_decimals && has_whole_percentages) {
    stop(
      paste(
        "Mixed percentage formats detected in:",
        sheet_name,
        "Please review the source data."
      ),
      call. = FALSE
    )
  }
  
  # Decimal percentages, e.g. 0.20 = 20%
  if (has_decimals) {
    return("decimal")
  }
  
  # Whole percentages, e.g. 20 = 20%
  if (has_whole_percentages) {
    return("whole")
  }
  
  
  
  # If the only values are 0 and/or 1, treat them as whole percentages.
  # Under this dataset convention, 1 means 1%, not 100%.
  if (all(valid_values %in% c(0, 1))) {
    
    message(
      sheet_name,
      ": only 0/1 cover values found; treating these as whole percentages."
    )
    
    return("whole")
  }
  
  stop(
    paste(
      "Unable to determine cover percentage format in:",
      sheet_name
    ),
    call. = FALSE
  )
}

#################
# 4. VALIDATE SOURCE WORKBOOK AGAINST SHEET CONFIG
#################

# let's check that the actual workbook matches the instructions in sheet_config, which we set in step 2
validate_sheet_config <- function() {
  
  available_sheets <- getSheetNames(input_path)
  
  validation_results <- list()
  
  # Check each configured worksheet
  for (i in seq_len(nrow(sheet_config))) {
    
    config <- sheet_config[i, ]
    
    # Identify which worksheets should exist
    if (config$source_mode == "separate") {
      
      sheets_to_check <- c(
        config$qa_sheet,
        config$os_sheet
      )
      
    } else if (config$source_mode == "combined") {
      
      sheets_to_check <- config$combined_source_sheet
      
    } else {
      
      stop(
        paste(
          "Invalid source_mode:", # will error if any source sheets aren't set as combined or separate QA and OS
          config$source_mode
        )
      )
    }
    
    # Check each worksheet
    for (sheet_name in sheets_to_check) {
      
      if (is.na(sheet_name) || sheet_name == "") {
        stop("A configured worksheet name is missing.")
      }
      
      # Check whether the worksheet exists
      if (!sheet_name %in% available_sheets) {
        
        validation_results[[length(validation_results) + 1]] <-
          tibble(
            sheet = sheet_name,
            check = "Worksheet exists",
            status = "FAIL",
            details = "Worksheet not found"
          )
        
        next
      }
      
      # Read only the column headers
      df_headers <- read.xlsx(
        input_path,
        sheet = sheet_name,
        rows = 1,
        check.names = FALSE
      )
      
      # Define expected columns
      expected_columns <- c(
        "Plot reference",
        config$name_column
      )
      
      if (!is.na(config$cover_column)) {
        expected_columns <- c(
          expected_columns,
          config$cover_column
        )
      }
      
      if (config$source_mode == "combined") {
        expected_columns <- c(
          expected_columns,
          config$recorded_at_column
        )
      }
      
      # Check each expected column
      for (expected_col in expected_columns) {
        
        actual_col <- find_column(
          df_headers,
          expected_col,
          required = FALSE
        )
        
        if (is.na(actual_col)) {
          
          validation_results[[length(validation_results) + 1]] <-
            tibble(
              sheet = sheet_name,
              check = expected_col,
              status = "FAIL",
              details = paste(
                "Expected column not found.",
                "Available:",
                paste(names(df_headers), collapse = " | ")
              )
            )
          
        } else {
          
          validation_results[[length(validation_results) + 1]] <-
            tibble(
              sheet = sheet_name,
              check = expected_col,
              status = "PASS",
              details = paste(
                "Matched column:",
                actual_col
              )
            )
        }
      }
    }
  }
  
  validation_report <- bind_rows(validation_results)
  
  cat("\nSOURCE WORKBOOK VALIDATION RESULTS\n")
  
  print(validation_report, n = Inf)
  
  # Stop if anything failed
  failed_checks <- validation_report |>
    filter(status == "FAIL")
  
  if (nrow(failed_checks) > 0) {
    
    stop(
      paste(
        nrow(failed_checks),
        "validation checks failed.",
        "Review the sheet names and column headings in the above table; look for any 'FAIL's - this data may be missing"
      ),
      call. = FALSE
    )
  }
  
  cat(
    "\nAll configured worksheets and columns passed validation.\n"
  )
  
  invisible(validation_report)
}


# Run validation before loading data
# This is to ensure that column titles are as expected
validation_report <- validate_sheet_config()


# Validation check to see if percentage cover columns are formatted as expected



#################
# 5. LOAD AND STANDARDISE ONE SOURCE SHEET
#################

# Store any invalid/non-numeric cover records found during loading
invalid_cover_records <- list()


load_source <- function(
    sheet_name,
    species_type,
    name_column,
    cover_column = NA_character_,
    recorded_at_column = NA_character_,
    fixed_source = NULL
) {
  
  df <- read.xlsx(
    input_path,
    sheet = sheet_name,
    check.names = FALSE,
    detectDates = TRUE
  )
  
  plot_col <- find_column(
    df,
    "Plot reference",
    required = TRUE
  )
  
  species_col <- find_column(
    df,
    name_column,
    required = TRUE
  )
  
  cover_col <- find_column(
    df,
    cover_column,
    required = !is.na(cover_column)
  )
  
  recorded_col <- find_column(
    df,
    recorded_at_column,
    required = is.null(fixed_source) &&
      !is.na(recorded_at_column)
  )
  
  # create the initial output
  output <- tibble(
    plot_reference = str_trim(
      as.character(df[[plot_col]])
    ),
    
    species_raw = str_trim(
      as.character(df[[species_col]])
    )
  )
  
  # Load cover when the sheet contains a cover column.
  # Otherwise, use missing numeric values.
  if (!is.na(cover_col)) {
    
    raw_cover <- as.character(
      df[[cover_col]]
    )
    
    raw_cover[
      str_to_lower(str_trim(raw_cover)) %in%
        c("", "<null>", "null", "#value!") #make these all mean NA
    ] <- NA_character_
    
    output$cover_pct <- suppressWarnings(
      as.numeric(raw_cover)
    )
    
    #################
    # CHECK FOR INVALID COVER VALUES
    # this finds values that were not recognised as missing, but still
    # couldn't be converted to numbers. e.g., saying 'approximately 5', '?', etc.
    #################
    
    invalid_cover <- !is.na(raw_cover) &
      is.na(output$cover_pct)
    
    if (any(invalid_cover)) {
      
      # Warn user, but continue and treat invalid cover as NA
      warning(
        paste(
          sum(invalid_cover),
          "non-numeric cover values found in:",
          sheet_name
        )
      )
      
      # Save details of the affected records for the Excel report
      invalid_cover_records[[length(invalid_cover_records) + 1]] <<-
        tibble(
          source_sheet = sheet_name,
          species_type = species_type,
          plot_reference = output$plot_reference[invalid_cover],
          species_or_genus = output$species_raw[invalid_cover],
          invalid_cover_value = raw_cover[invalid_cover]
        )
    }
    
    
    # Detect percentage format automatically
    cover_format <- detect_cover_format(
      output$cover_pct,
      sheet_name
    )
    if (cover_format == "whole") {
      output$cover_pct <- output$cover_pct / 100 # whole numbers are converted to decimals
    }
    message(
      sheet_name,
      ": cover percentage format detected as ",
      cover_format
    )
  } else {
    output$cover_pct <- NA_real_
  }
  
  
  # Set QA/OS source
  if (!is.null(fixed_source)) {
    output$source <- fixed_source
    
  } else if (!is.na(recorded_col)) {
    output$source <- str_to_upper(
      str_trim(
        as.character(df[[recorded_col]])
      )
    )
    
  } else {
    
    stop(
      paste0(
        "No QA/OS source is available for sheet: ",
        sheet_name
      ),
      call. = FALSE
    )
  }
  
  
  #################
  # CHECK FOR UNEXPECTED SOURCE LABELS
  #################
  
  unexpected_sources <- unique(
    output$source[
      !is.na(output$source) &
        !output$source %in% c("QA", "OS")
    ]
  )
  
  if (length(unexpected_sources) > 0) {
    
    warning(
      paste(
        "Unexpected source values in",
        sheet_name,
        ":",
        paste(unexpected_sources, collapse = ", ")
      )
    )
  }
  
  output <- output |>
    mutate(
      species_type = species_type,
      source_sheet = sheet_name,
      cover_applicable = !is.na(cover_column),
      
      plot_reference = na_if(
        plot_reference,
        ""
      ),
      
      species_raw = case_when(
        is.na(species_raw) ~ NA_character_,
        str_to_lower(str_trim(species_raw)) %in% c("<null>", "null", "") ~ NA_character_,
        TRUE ~ str_trim(species_raw)
      ),
      
      source = case_when(
        source == "QA" ~ "QA",
        source == "OS" ~ "OS",
        TRUE ~ NA_character_
      ),
      
      species_standardised_key =
        standardise_species_name(species_raw)
    ) |>
    filter(
      !is.na(plot_reference),
      !is.na(species_standardised_key),
      !is.na(source)
    ) |>
    select(
      species_type,
      source_sheet,
      source,
      plot_reference,
      species_raw,
      cover_pct,
      cover_applicable,
      species_standardised_key
    )
  
  
  output
}


#################
# 6. LOAD ALL CONFIGURED SOURCE SHEETS
#################

source_tables <- list()

for (i in seq_len(nrow(sheet_config))) {
  
  config <- sheet_config[i, ]
  
  if (config$source_mode == "separate") {
    
    qa_data <- load_source(
      sheet_name = config$qa_sheet,
      species_type = config$species_type,
      name_column = config$name_column,
      cover_column = config$cover_column,
      recorded_at_column = NA_character_,
      fixed_source = "QA"
    )
    
    os_data <- load_source(
      sheet_name = config$os_sheet,
      species_type = config$species_type,
      name_column = config$name_column,
      cover_column = config$cover_column,
      recorded_at_column = NA_character_,
      fixed_source = "OS"
    )
    
    source_tables[[length(source_tables) + 1]] <- qa_data
    source_tables[[length(source_tables) + 1]] <- os_data
    
  } else {
    
    combined_source_data <- load_source(
      sheet_name = config$combined_source_sheet,
      species_type = config$species_type,
      name_column = config$name_column,
      cover_column = config$cover_column,
      recorded_at_column = config$recorded_at_column,
      fixed_source = NULL
    )
    
    source_tables[[length(source_tables) + 1]] <-
      combined_source_data
  }
}


all_data <- bind_rows(
  source_tables
)

#################
# COMBINE INVALID COVER VALUE RECORDS
#################

if (length(invalid_cover_records) > 0) {
  
  invalid_cover_report <- bind_rows(
    invalid_cover_records
  )
  
  cat(
    "Invalid/non-numeric cover records found:",
    nrow(invalid_cover_report),
    "\n"
  )
  
  print(invalid_cover_report)
  
} else {
  
  invalid_cover_report <- NULL
  
  cat(
    "No invalid/non-numeric cover values found.\n"
  )
}

cat(
  "Total source rows loaded:",
  format(nrow(all_data), big.mark = ","),
  "\n"
)

cat(
  "Species types loaded:",
  paste(
    sort(unique(all_data$species_type)),
    collapse = ", "
  ),
  "\n"
)


#################
# 7. REMOVE EXACT DUPLICATE ROWS
#################

# define which columns have to be the exact same for it to be considered a duplicate
exact_duplicate_columns <- c(
  "species_type",
  "source",
  "plot_reference",
  "species_raw",
  "cover_pct",
  "cover_applicable",
  "species_standardised_key"
)

# find the duplicates
exact_duplicate_mask <- duplicated(
  all_data[exact_duplicate_columns]
)

# store the removed duplicates in auto_removed_exact_duplicates
auto_removed_exact_duplicates <- all_data[
  exact_duplicate_mask,
  ,
  drop = FALSE
]

# now drop the duplicates
all_data_resolved <- all_data[
  !exact_duplicate_mask,
  ,
  drop = FALSE
]

row.names(all_data_resolved) <- NULL

cat(
  "Exact duplicate rows removed automatically:",
  format(
    nrow(auto_removed_exact_duplicates),
    big.mark = ","
  ),
  "\n"
)

if (nrow(auto_removed_exact_duplicates) > 0) {
  print(auto_removed_exact_duplicates)
}


#################
# 8. REPORT REMAINING REPEATED RECORDS
#################

# Some of the source sheets contain repeated records for the
# same species, plot, type and source, but not cover %; this is likely due to a data cleaning error

# These groups are reported here but do not stop the script.
# record_count in the comparison output shows how many source
# records were found.

# Repeated records with conflicting non-missing cover values are
# checked below. If any are found, the script stops before the
# comparison is created.

duplicate_report <- all_data_resolved |>
  group_by(
    species_type,
    source,
    plot_reference,
    species_standardised_key
  ) |>
  summarise(
    species_standardised =
      first_non_empty(species_raw),
    
    raw_names =
      join_unique(species_raw),
    
    record_count = n(),
    
    cover_values =
      format_cover_values(cover_pct),
    
    source_sheets =
      join_unique(source_sheet),
    
    .groups = "drop"
  ) |>
  filter(record_count > 1) |>
  arrange(
    species_type,
    plot_reference,
    source,
    species_standardised_key
  )

cat(
  "Repeated plot/species/source groups retained and counted:",
  format(nrow(duplicate_report), big.mark = ","),
  "\n"
)

if (nrow(duplicate_report) > 0) {
  print(duplicate_report)
}

#################
# CHECK FOR CONFLICTING COVER VALUES
#################

conflicting_cover <- all_data_resolved |>
  group_by(
    species_type,
    source,
    plot_reference,
    species_standardised_key
  ) |>
  summarise(
    species_standardised =
      first_non_empty(species_raw),
    
    source_sheet =
      join_unique(source_sheet),
    
    record_count = n(),
    
    distinct_cover_values = n_distinct(
      cover_pct,
      na.rm = TRUE
    ),
    
    cover_values =
      format_cover_values(cover_pct),
    
    .groups = "drop"
  ) |>
  filter(
    record_count > 1,
    distinct_cover_values > 1
  ) |>
  arrange(
    species_type,
    source_sheet,
    plot_reference,
    source,
    species_standardised
  )


if (nrow(conflicting_cover) > 0) {
  
  cat(
    "\nERROR: CONFLICTING DUPLICATE SPECIES RECORDS FOUND\n\n"
  )
  
  print(
    conflicting_cover,
    n = Inf
  )
  
  View(conflicting_cover)
  
  stop(
    paste0(
      nrow(conflicting_cover),
      " plot/species/source groups contain repeated species records ",
      "with different cover percentages. ",
      "Repeated species records are not permitted in the SWEET app ",
      "as of December 2026, so these records are likely to have been ",
      "introduced during data cleaning. ",
      "Review and correct the source data before rerunning the comparison."
    ),
    call. = FALSE
  )
}

cat(
  "No conflicting duplicate species/cover records found.\n"
)

#################
# 9. COLLAPSE EACH SOURCE TO ONE ROW PER TYPE/PLOT/SPECIES
#################

collapse_source <- function(df, prefix) {
  
  collapsed <- df |>
    group_by(
      species_type,
      plot_reference,
      species_standardised_key
    ) |>
    summarise(
      species_name =
        first_non_empty(species_raw),
      
      record_count = n(),
      
      cover_pct =
        first_non_missing_number(cover_pct),
      
      cover_applicable =
        all(cover_applicable),
      
      cover_values =
        format_cover_values(cover_pct),
      
      source_sheets =
        join_unique(source_sheet),
      
      .groups = "drop"
    )
  
  names(collapsed)[
    names(collapsed) == "species_name"
  ] <- paste0(prefix, "_species_name")
  
  names(collapsed)[
    names(collapsed) == "record_count"
  ] <- paste0(prefix, "_record_count")
  
  names(collapsed)[
    names(collapsed) == "cover_pct"
  ] <- paste0(prefix, "_cover_pct")
  
  names(collapsed)[
    names(collapsed) == "cover_applicable"
  ] <- paste0(prefix, "_cover_applicable")
  
  names(collapsed)[
    names(collapsed) == "cover_values"
  ] <- paste0(prefix, "_cover_values")
  
  names(collapsed)[
    names(collapsed) == "source_sheets"
  ] <- paste0(prefix, "_source_sheets")
  
  collapsed
}


#################
# 10. BUILD SPECIES COMPARISON COMBINED
#################

build_combined <- function(all_data) {
  
  os_unique <- all_data |>
    filter(source == "OS") |>
    collapse_source("os")
  
  qa_unique <- all_data |>
    filter(source == "QA") |>
    collapse_source("qa")
  
  combined <- full_join(
    os_unique,
    qa_unique,
    by = c(
      "species_type",
      "plot_reference",
      "species_standardised_key"
    )
  ) |>
    mutate(
      species_standardised = coalesce(
        os_species_name,
        qa_species_name
      ),
      
      status = case_when(
        !is.na(os_species_name) &
          !is.na(qa_species_name) ~ "Both",
        
        !is.na(os_species_name) ~ "OS only",
        
        !is.na(qa_species_name) ~ "QA only",
        
        TRUE ~ "Review"
      ),
      
      # Difference is OS minus QA.
      cover_pct_difference = case_when(
        
        # Cover is not collected for this survey/species type
        (!is.na(os_record_count) & !os_cover_applicable) |
          (!is.na(qa_record_count) & !qa_cover_applicable) ~ NA_real_,
        
        # OS record exists and cover should exist, but is missing
        !is.na(os_record_count) &
          os_cover_applicable &
          is.na(os_cover_pct) ~ NA_real_,
        
        # QA record exists and cover should exist, but is missing
        !is.na(qa_record_count) &
          qa_cover_applicable &
          is.na(qa_cover_pct) ~ NA_real_,
        
        # Otherwise absent species contributes 0%
        TRUE ~
          coalesce(os_cover_pct, 0) -
          coalesce(qa_cover_pct, 0)
      ),
      
      source_sheet = case_when(
        !is.na(os_source_sheets) &
          !is.na(qa_source_sheets) &
          os_source_sheets != qa_source_sheets ~
          paste(
            os_source_sheets,
            qa_source_sheets,
            sep = " | "
          ),
        
        !is.na(os_source_sheets) ~ os_source_sheets,
        TRUE ~ qa_source_sheets
      )
    ) |>
    arrange(
      species_type,
      plot_reference,
      species_standardised_key
    ) |>
    select(
      plot_reference,
      species_type,
      species_standardised,
      status,
      os_record_count,
      os_cover_pct,
      qa_record_count,
      qa_cover_pct,
      cover_pct_difference,
      source_sheet,
      os_cover_applicable,
      qa_cover_applicable
    )
  
  combined
}


combined <- build_combined(
  all_data_resolved
)

#################
# VALIDATE COMBINED ROW COUNT
#################

expected_combined_rows <- all_data_resolved |>
  distinct(
    species_type,
    plot_reference,
    species_standardised_key
  ) |>
  nrow()

if (nrow(combined) != expected_combined_rows) {
  
  stop(
    paste(
      "Combined row-count validation failed.",
      "Expected:",
      expected_combined_rows,
      "Actual:",
      nrow(combined)
    ),
    call. = FALSE
  )
}

cat(
  "Combined row-count validation passed:",
  nrow(combined),
  "unique plot/species-type/species combinations.\n"
)

#################
# VALIDATE COMPARISON STATUSES
#################

expected_statuses <- c(
  "Both",
  "OS only",
  "QA only",
  "Review"
)

unexpected_statuses <- setdiff(
  unique(combined$status),
  expected_statuses
)

if (length(unexpected_statuses) > 0) {
  
  stop(
    paste(
      "Unexpected comparison statuses:",
      paste(unexpected_statuses, collapse = ", ")
    ),
    call. = FALSE
  )
}

#################
# VALIDATE COVER DIFFERENCE CALCULATIONS
#################

expected_difference <- ifelse(
  
  # Cover not collected for the species type
  (!is.na(combined$os_record_count) &
     !combined$os_cover_applicable) |
    (!is.na(combined$qa_record_count) &
       !combined$qa_cover_applicable) |
    
    # Cover expected but missing
    (!is.na(combined$os_record_count) &
       combined$os_cover_applicable &
       is.na(combined$os_cover_pct)) |
    (!is.na(combined$qa_record_count) &
       combined$qa_cover_applicable &
       is.na(combined$qa_cover_pct)),
  
  NA_real_,
  
  coalesce(combined$os_cover_pct, 0) -
    coalesce(combined$qa_cover_pct, 0)
)

difference_matches <-
  (is.na(expected_difference) &
     is.na(combined$cover_pct_difference)) |
  (!is.na(expected_difference) &
     !is.na(combined$cover_pct_difference) &
     abs(
       expected_difference -
         combined$cover_pct_difference
     ) < 1e-10)

if (!all(difference_matches)) {
  
  stop(
    "Cover percentage difference validation failed.",
    call. = FALSE
  )
}



cat(
  "Combined comparison rows:",
  format(nrow(combined), big.mark = ","),
  "\n"
)

View(combined)


#################
# 11. BUILD SPECIES PLOT SUMMARY
#################

build_summary <- function(combined) {
  
  summary <- combined |>
    group_by(
      plot_reference,
      species_type
    ) |>
    summarise(
      os_unique_species = sum(
        status %in% c("Both", "OS only")
      ),
      
      qa_unique_species = sum(
        status %in% c("Both", "QA only")
      ),
      
      species_in_both = sum(
        status == "Both"
      ),
      
      os_only = sum(
        status == "OS only"
      ),
      
      qa_only = sum(
        status == "QA only"
      ),
      
      .groups = "drop"
    ) |>
    mutate(
      union_count =
        species_in_both +
        os_only +
        qa_only,
      
      jaccard_similarity = if_else(
        union_count > 0,
        species_in_both / union_count,
        NA_real_
      )
    ) |>
    select(
      plot_reference,
      species_type,
      os_unique_species,
      qa_unique_species,
      species_in_both,
      os_only,
      qa_only,
      jaccard_similarity
    ) |>
    arrange(
      species_type,
      plot_reference
    )
  
  summary
}


summary <- build_summary(
  combined
)

cat(
  "Plot/type combinations summarised:",
  format(nrow(summary), big.mark = ","),
  "\n"
)

View(summary)


#################
# 12. BUILD SPECIES AUDIT
#################

build_species_audit <- function(all_data) {
  
  audit <- all_data |>
    group_by(
      species_type,
      species_standardised_key
    ) |>
    summarise(
      species_standardised = {
        
        os_values <- species_raw[source == "OS"]
        qa_values <- species_raw[source == "QA"]
        
        os_first <- first_non_empty(os_values)
        
        if (!is.na(os_first)) {
          os_first
        } else {
          first_non_empty(qa_values)
        }
      },
      
      os_variants =
        join_unique(
          species_raw[source == "OS"]
        ),
      
      qa_variants =
        join_unique(
          species_raw[source == "QA"]
        ),
      
      variant_count =
        n_distinct(
          species_raw,
          na.rm = TRUE
        ),
      
      source_sheets =
        join_unique(source_sheet),
      
      .groups = "drop"
    ) |>
    mutate(
      format_review_flag = if_else(
        os_variants != "" &
          qa_variants != "" &
          os_variants != qa_variants,
        
        paste(
          "QA and OS text differ after standardisation;",
          "check punctuation / capitalisation / wording"
        ),
        
        ""
      )
    ) |>
    arrange(
      species_type,
      species_standardised
    ) |>
    select(
      species_type,
      species_standardised,
      os_variants,
      qa_variants,
      variant_count,
      source_sheets,
      format_review_flag
    )
  
  audit
}


species_audit <- build_species_audit(
  all_data_resolved
)

cat(
  "Species audit rows:",
  format(nrow(species_audit), big.mark = ","),
  "\n"
)

View(species_audit)

combined_excel <- combined |>
  select(
    -os_cover_applicable,
    -qa_cover_applicable
  )

#################
# 13. COPY THE ORIGINAL WORKBOOK
#################

if (file.exists(output_path)) {
  file.remove(output_path)
}

copy_success <- file.copy(
  from = input_path,
  to = output_path,
  overwrite = TRUE,
  copy.mode = TRUE,
  copy.date = TRUE
)

if (!copy_success) {
  
  stop(
    paste(
      "The original workbook could not be copied to:",
      output_path
    ),
    call. = FALSE
  )
}


#################
# 14. OPEN THE COPY AND CREATE/REPLACE OUTPUT SHEETS
#################

workbook <- loadWorkbook(
  output_path
)


replace_sheet <- function(
    workbook,
    sheet_name,
    data
) {
  
  existing_sheets <- names(workbook)
  
  if (sheet_name %in% existing_sheets) {
    
    removeWorksheet(
      workbook,
      sheet_name
    )
  }
  
  addWorksheet(
    workbook,
    sheet_name
  )
  
  writeData(
    workbook,
    sheet = sheet_name,
    x = data,
    startRow = 1,
    startCol = 1,
    colNames = TRUE,
    rowNames = FALSE,
    keepNA = FALSE
  )
  
  freezePane(
    workbook,
    sheet = sheet_name,
    firstActiveRow = 2
  )
  
  addFilter(
    workbook,
    sheet = sheet_name,
    rows = 1,
    cols = seq_len(ncol(data))
  )
  
  invisible(workbook)
}


replace_sheet(
  workbook,
  combined_sheet,
  combined_excel
)

replace_sheet(
  workbook,
  summary_sheet,
  summary
)

replace_sheet(
  workbook,
  species_audit_sheet,
  species_audit
)

if (!is.null(invalid_cover_report) &&
    nrow(invalid_cover_report) > 0) {
  
  replace_sheet(
    workbook,
    "Invalid cover values",
    invalid_cover_report
  )
}

#################
# 15. ADD EXCEL FORMULAS
#################

# Combined sheet columns:
#
# A plot_reference
# B species_type
# C species_standardised
# D status
# E os_record_count
# F os_cover_pct
# G qa_record_count
# H qa_cover_pct
# I cover_pct_difference
# J source_sheet

if (nrow(combined) > 0) {
  
  combined_formula_rows <- 2:(nrow(combined) + 1)
  
  combined_formulas <- map_chr(
    combined_formula_rows,
    function(r) {
      
      i <- r - 1
      
      # Cover is fundamentally not collected for this species type
      if (
        (!is.na(combined$os_record_count[i]) &&
         !combined$os_cover_applicable[i]) ||
        (!is.na(combined$qa_record_count[i]) &&
         !combined$qa_cover_applicable[i])
      ) {
        
        return(
          '="N/A - cover not collected for this species type"'
        )
      }
      
      paste0(
        '=IF(OR(AND(E',
        r,
        '<>"",F',
        r,
        '=""),AND(G',
        r,
        '<>"",H',
        r,
        '="")),"N/A - missing cover data",IF(F',
        r,
        '="",0,F',
        r,
        ')-IF(H',
        r,
        '="",0,H',
        r,
        "))"
      )
    }
  )
  
  writeFormula(
    workbook,
    sheet = combined_sheet,
    x = combined_formulas,
    startCol = 9,
    startRow = 2
  )
}


# Summary sheet columns:
#
# A plot_reference
# B species_type
# C os_unique_species
# D qa_unique_species
# E species_in_both
# F os_only
# G qa_only
# H jaccard_similarity

if (nrow(summary) > 0) {
  
  summary_formula_rows <- 2:(nrow(summary) + 1)
  
  summary_formulas <- paste0(
    '=IF((E',
    summary_formula_rows,
    "+F",
    summary_formula_rows,
    "+G",
    summary_formula_rows,
    ')=0,"",E',
    summary_formula_rows,
    "/(E",
    summary_formula_rows,
    "+F",
    summary_formula_rows,
    "+G",
    summary_formula_rows,
    "))"
  )
  
  writeFormula(
    workbook,
    sheet = summary_sheet,
    x = summary_formulas,
    startCol = 8,
    startRow = 2
  )
}


#################
# 16. FORMAT THE OUTPUT SHEETS
#################

header_style <- createStyle(
  textDecoration = "bold",
  fgFill = "#D9EAD3",
  border = "Bottom",
  halign = "center",
  valign = "center",
  wrapText = TRUE
)


output_sheet_data <- list(
  combined_excel,
  summary,
  species_audit
)

names(output_sheet_data) <- c(
  combined_sheet,
  summary_sheet,
  species_audit_sheet
)


for (sheet_name in names(output_sheet_data)) {
  
  sheet_data <- output_sheet_data[[sheet_name]]
  
  addStyle(
    workbook,
    sheet = sheet_name,
    style = header_style,
    rows = 1,
    cols = seq_len(ncol(sheet_data)),
    gridExpand = TRUE,
    stack = TRUE
  )
  
  setColWidths(
    workbook,
    sheet = sheet_name,
    cols = seq_len(ncol(sheet_data)),
    widths = "auto"
  )
}


# Prevent long text columns becoming excessively wide

setColWidths(
  workbook,
  sheet = combined_sheet,
  cols = c(3, 10),
  widths = c(45, 28)
)

setColWidths(
  workbook,
  sheet = species_audit_sheet,
  cols = c(2, 3, 4, 6, 7),
  widths = c(45, 40, 40, 30, 55)
)


# Percentage format

percentage_style <- createStyle(
  numFmt = "0%"
)

if (nrow(combined) > 0) {
  
  addStyle(
    workbook,
    sheet = combined_sheet,
    style = percentage_style,
    rows = 2:(nrow(combined) + 1),
    cols = c(6, 8, 9),
    gridExpand = TRUE,
    stack = TRUE
  )
}

if (nrow(summary) > 0) {
  
  addStyle(
    workbook,
    sheet = summary_sheet,
    style = percentage_style,
    rows = 2:(nrow(summary) + 1),
    cols = 8,
    gridExpand = TRUE,
    stack = TRUE
  )
}

if (!is.null(invalid_cover_report) &&
    nrow(invalid_cover_report) > 0) {
  
  addStyle(
    workbook,
    sheet = "Invalid cover values",
    style = header_style,
    rows = 1,
    cols = seq_len(ncol(invalid_cover_report)),
    gridExpand = TRUE,
    stack = TRUE
  )
  
  setColWidths(
    workbook,
    sheet = "Invalid cover values",
    cols = seq_len(ncol(invalid_cover_report)),
    widths = "auto"
  )
}
#################
# 17. HIGHLIGHT MISSING COVER VALUES IN RED
# Only where the source record itself exists
#################

missing_cover_style <- createStyle(
  fgFill = "#FF0000"
)

if (nrow(combined) > 0) {
  
  # OS record exists, but OS cover is missing
  os_missing_rows <- which(
    !is.na(combined$os_record_count) &
      combined$os_cover_applicable &
      is.na(combined$os_cover_pct)
  ) + 1
  
  # QA record exists, but QA cover is missing
  qa_missing_rows <- which(
    !is.na(combined$qa_record_count) &
      combined$qa_cover_applicable &
      is.na(combined$qa_cover_pct)
  ) + 1
  
  if (length(os_missing_rows) > 0) {
    
    addStyle(
      workbook,
      sheet = combined_sheet,
      style = missing_cover_style,
      rows = os_missing_rows,
      cols = 6,
      gridExpand = TRUE,
      stack = TRUE
    )
  }
  
  if (length(qa_missing_rows) > 0) {
    
    addStyle(
      workbook,
      sheet = combined_sheet,
      style = missing_cover_style,
      rows = qa_missing_rows,
      cols = 8,
      gridExpand = TRUE,
      stack = TRUE
    )
  }
}


# HIGHLIGHT COVER NOT COLLECTED IN ORANGE
not_applicable_cover_style <- createStyle(
  fgFill = "#FFA500"
)

if (nrow(combined) > 0) {
  
  # OS record exists but cover is not collected for this species type
  os_not_applicable_rows <- which(
    !is.na(combined$os_record_count) &
      !combined$os_cover_applicable
  ) + 1
  
  # QA record exists but cover is not collected for this species type
  qa_not_applicable_rows <- which(
    !is.na(combined$qa_record_count) &
      !combined$qa_cover_applicable
  ) + 1
  
  if (length(os_not_applicable_rows) > 0) {
    
    addStyle(
      workbook,
      sheet = combined_sheet,
      style = not_applicable_cover_style,
      rows = os_not_applicable_rows,
      cols = 6,
      gridExpand = TRUE,
      stack = TRUE
    )
  }
  
  if (length(qa_not_applicable_rows) > 0) {
    
    addStyle(
      workbook,
      sheet = combined_sheet,
      style = not_applicable_cover_style,
      rows = qa_not_applicable_rows,
      cols = 8,
      gridExpand = TRUE,
      stack = TRUE
    )
  }
}


#################
# 18. SAVE THE OUTPUT WORKBOOK
#################

saveWorkbook(
  workbook,
  output_path,
  overwrite = TRUE
)

if (!is.null(invalid_cover_report) &&
    nrow(invalid_cover_report) > 0) {
  
  cat(
    "Also created output sheet: Invalid cover values\n"
  )
}

cat(
  "Output workbook written to:",
  output_path,
  "\n"
)

cat(
  "Created output sheets:",
  combined_sheet,
  ",",
  summary_sheet,
  "and",
  species_audit_sheet,
  "\n"
)