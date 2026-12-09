# Arc-GIS-Survey-123-Data-Flatner-
# Script used to pull and transform data from ESRI Arc GIS Survey 123 application. Creates an easy to read spread sheet to enhance project management.** 
# =============================================================================
#  SURVEY123 DATA FLATTENER  -  WQM Sonde Maintenance Form
#
#  HOW TO RUN:
#    1. Open "Survey123 Data Flattener.Rproj" (double-click it).
#    2. Open this file and click "Source" (or press Ctrl + Shift + S).
#    3. LIVE MODE (default): a browser tab opens to the SFWMD sign-in page.
#       Sign in, copy the code it shows, paste it into the RStudio Console
#       and press Enter. (After that you stay signed in for up to 2 weeks.)
#       EXCEL MODE: set data_source <- "excel" below and pick an export file
#       in the pop-up window instead.
#    4. The combined workbook is saved (live mode: in this project folder as
#       Sonde_Maintenance_Combined.xlsx) and opens automatically.
#
#  How the sheets link:
#    WQM_Sonde_Maintenance_Form$uniquerowid --> formrepeat$parentrowid
#    formrepeat$uniquerowid                 --> <probe sheet>$parentrowid
# =============================================================================
<img width="2497" height="1248" alt="{9C2D4991-EB84-4347-9501-A26A5093C3D3}" src="https://github.com/user-attachments/assets/0c01b925-7d58-475c-b799-3d63f5f68078" />


# ---- SETTINGS (optional) ----------------------------------------------------
# Where the data comes from:
#   "arcgis" = pull the latest data live from the SFWMD geoportal (sign-in needed)
#   "excel"  = pick a Survey123 Excel export in a pop-up window
data_source <- "arcgis"

# Live connection details (the client ID is not a secret - it just identifies this app)
portal_url  <- "https://geoportal.sfwmd.gov/portal"
service_url <- "https://geoportal.sfwmd.gov/hosted/rest/services/Hosted/survey123_83903f84088f4f24988097a39ba270eb_results/FeatureServer"
client_id   <- "ClientID"

# Stay signed in between runs (up to 2 weeks) so you aren't asked every time.
# The sign-in is saved privately in your Windows user profile, not in this folder.
remember_sign_in <- TRUE

# Output file name for live mode (saved in this project folder)
live_output_file <- "Sonde_Maintenance_Combined.xlsx"

# Order the probe sections appear in, right after the ID columns
probe_order <- c("ph", "dissolvedoxygen", "turbidity", "bga", "chl",
                 "conductivity", "temperature")

# Remove columns that are blank for every row (Survey123 "note" fields)
drop_empty_columns <- TRUE

# Open the combined file when finished (Windows)
open_when_done <- TRUE

# Test entries: any Sonde ID containing test_id_pattern (any capitalization),
# or exactly matching one of test_ids, is moved to a "Removed Test Entries" tab.
remove_test_entries <- TRUE
test_id_pattern     <- "test"
test_ids            <- c("1234", "t123")


# ---- 1. Make sure the needed packages are installed -------------------------
needed  <- c("readxl", "dplyr", "openxlsx", "jsonlite")
missing <- needed[!vapply(needed, requireNamespace, logical(1), quietly = TRUE)]

if (length(missing) > 0) {
  message("Installing packages: ", paste(missing, collapse = ", "))
  # Try the normal way first
  try(install.packages(missing, repos = "https://cloud.r-project.org"), silent = TRUE)
  missing <- needed[!vapply(needed, requireNamespace, logical(1), quietly = TRUE)]
  
  # If the firewall blocked it, fall back to the workplace installer
  if (length(missing) > 0 && file.exists("smartPackageInstall.R")) {
    message("Normal install blocked - using smartPackageInstall.R")
    source("smartPackageInstall.R")
    for (attempt in 1:2) {             # 2nd pass catches dependency-order misses
      smart_install(missing)
      missing <- needed[!vapply(needed, requireNamespace, logical(1), quietly = TRUE)]
      if (length(missing) == 0) break
    }
  }
  if (length(missing) > 0) {
    stop("Could not install: ", paste(missing, collapse = ", "),
         ". Ask IT for help, or see the README.")
  }
}

library(readxl)
suppressPackageStartupMessages(library(dplyr))
library(openxlsx)


# ---- 2. Get the data --------------------------------------------------------
# Both options end with the same thing: `dat`, a list of tables named
# WQM_Sonde_Maintenance_Form, formrepeat, conductivity, ph, ... (one per sheet)

if (data_source == "excel") {
  
  # ---- 2a. Excel export (pop-up window) ----
  args <- commandArgs(trailingOnly = TRUE)
  if (length(args) >= 1) {
    in_file <- args[1]                  # e.g. Rscript Combine_Survey123.R export.xlsx
  } else if (interactive()) {
    message("Choose the Survey123 Excel export in the pop-up window...")
    in_file <- tryCatch(file.choose(), error = function(e) stop("No file selected."))
  } else {
    stop("Give the Excel file path, e.g. Rscript Combine_Survey123.R export.xlsx")
  }
  message("Using export: ", basename(in_file))
  
  sheets <- excel_sheets(in_file)
  dat <- lapply(setNames(sheets, sheets), function(s)
    read_excel(in_file, sheet = s, guess_max = 100000))
  # guess_max: check every row when guessing column types
  
  out_file     <- file.path(dirname(in_file),
                            paste0(tools::file_path_sans_ext(basename(in_file)), "_COMBINED.xlsx"))
  source_label <- basename(in_file)
  source_time  <- file.mtime(in_file)
  
} else {
  
  # ---- 2b. Live from the SFWMD geoportal ----
  redirect_uri <- "urn:ietf:wg:oauth:2.0:oob"   # makes the sign-in page show a code
  token_file   <- file.path(tools::R_user_dir("Survey123Flattener", "config"), "signin.rds")
  
  # Ask the server for JSON and turn it into R data
  get_json <- function(address, params = list()) {
    if (length(params) > 0) {
      enc <- vapply(params, function(v) utils::URLencode(as.character(v), reserved = TRUE), "")
      address <- paste0(address, "?", paste0(names(params), "=", enc, collapse = "&"))
    }
    con <- url(address, method = "libcurl")
    on.exit(close(con))
    txt <- paste(readLines(con, warn = FALSE, encoding = "UTF-8"), collapse = "\n")
    res <- jsonlite::fromJSON(txt)
    if (!is.null(res$error)) {
      msg <- res$error$message
      if (!is.null(res$error$error_description)) msg <- res$error$error_description
      stop("ArcGIS said: ", msg, call. = FALSE)
    }
    res
  }
  
  token_url <- paste0(portal_url, "/sharing/rest/oauth2/token")
  
  # Sign in through the browser (SSO) and get a token
  browser_sign_in <- function() {
    if (!interactive()) stop("Sign-in is needed - run this from RStudio, not on a schedule.")
    auth_url <- paste0(portal_url, "/sharing/rest/oauth2/authorize",
                       "?client_id=", client_id,
                       "&response_type=code",
                       "&expiration=20160",              # stay signed in up to 2 weeks
                       "&redirect_uri=", utils::URLencode(redirect_uri, reserved = TRUE))
    message("\nOpening the SFWMD sign-in page in your browser...")
    message("If it doesn't open, copy this link into your browser:\n", auth_url, "\n")
    utils::browseURL(auth_url)
    code <- trimws(readline("After signing in, paste the code shown on the page here and press Enter: "))
    if (code == "") stop("No code entered - sign-in cancelled.")
    get_json(token_url, list(client_id = client_id, grant_type = "authorization_code",
                             code = code, redirect_uri = redirect_uri, f = "json"))
  }
  
  # Reuse a saved sign-in if it's still good, otherwise sign in again
  tok <- NULL
  if (remember_sign_in && file.exists(token_file)) {
    saved <- tryCatch(readRDS(token_file), error = function(e) NULL)
    if (!is.null(saved) && Sys.time() < saved$expires) {
      tok <- tryCatch(
        get_json(token_url, list(client_id = client_id, grant_type = "refresh_token",
                                 refresh_token = saved$refresh_token, f = "json")),
        error = function(e) NULL)
      if (!is.null(tok)) {
        message("Using saved sign-in", if (!is.null(saved$username)) paste0(" (", saved$username, ")"), ".")
        tok$refresh_token <- saved$refresh_token     # keep the original 2-week sign-in
        tok$refresh_token_expires_in <- as.numeric(difftime(saved$expires, Sys.time(), units = "secs"))
      }
    }
  }
  if (is.null(tok)) tok <- browser_sign_in()
  token <- tok$access_token
  if (is.null(token)) stop("Sign-in didn't return a token. Try again.")
  
  if (remember_sign_in && !is.null(tok$refresh_token)) {
    dir.create(dirname(token_file), recursive = TRUE, showWarnings = FALSE)
    saveRDS(list(refresh_token = tok$refresh_token,
                 username      = tok$username,
                 expires       = Sys.time() + as.numeric(tok$refresh_token_expires_in) - 300),
            token_file)
  }
  
  # Download one layer/table, 1000 rows at a time (the server's limit per request)
  fetch_table <- function(id, with_xy = FALSE) {
    info  <- get_json(paste0(service_url, "/", id), list(f = "json", token = token))
    oid   <- if (!is.null(info$objectIdField)) info$objectIdField else "objectid"
    pages <- list()
    offset <- 0
    repeat {
      res <- get_json(paste0(service_url, "/", id, "/query"),
                      list(where = "1=1", outFields = "*", orderByFields = oid,
                           returnGeometry = tolower(with_xy), outSR = 4326,
                           resultOffset = offset, resultRecordCount = 1000,
                           f = "json", token = token))
      feats <- res$features
      if (is.null(feats) || NROW(feats) == 0) break
      page <- as.data.frame(feats$attributes)
      if (with_xy && !is.null(feats$geometry)) {
        page$x <- feats$geometry$x
        page$y <- feats$geometry$y
      }
      pages[[length(pages) + 1]] <- page
      offset <- offset + NROW(page)
      if (!isTRUE(res$exceededTransferLimit) && NROW(page) < 1000) break
    }
    
    flds <- info$fields
    if (length(pages) == 0) {                 # empty table: keep its columns
      df <- as.data.frame(setNames(replicate(length(flds$name), character(0), simplify = FALSE),
                                   flds$name))
    } else {
      df <- dplyr::bind_rows(pages)
    }
    # ArcGIS sends dates as milliseconds since 1970 - turn them into real dates
    for (f in flds$name[flds$type == "esriFieldTypeDate"]) {
      if (f %in% names(df)) df[[f]] <- as.POSIXct(as.numeric(df[[f]]) / 1000,
                                                  origin = "1970-01-01", tz = "UTC")
    }
    dplyr::as_tibble(df)
  }
  
  message("Connecting to the geoportal...")
  svc   <- get_json(service_url, list(f = "json", token = token))
  items <- rbind(
    if (length(svc$layers)) data.frame(id = svc$layers$id, name = svc$layers$name, layer = TRUE),
    if (length(svc$tables)) data.frame(id = svc$tables$id, name = svc$tables$name, layer = FALSE)
  )
  
  dat <- list()
  for (i in seq_len(nrow(items))) {
    message("  Downloading ", items$name[i], "...")
    dat[[items$name[i]]] <- fetch_table(items$id[i], with_xy = items$layer[i])
  }
  sheets <- names(dat)
  
  out_file     <- live_output_file
  source_label <- "Live from geoportal.sfwmd.gov"
  source_time  <- Sys.time()
}


# ---- 3. Check the tables are the ones we expect -------------------------------
main_sheet   <- "WQM_Sonde_Maintenance_Form"
repeat_sheet <- "formrepeat"
if (!all(c(main_sheet, repeat_sheet) %in% sheets)) {
  stop("This doesn't look like the Sonde Maintenance export - expected sheets '",
       main_sheet, "' and '", repeat_sheet, "'.")
}
probe_sheets <- setdiff(sheets, c(main_sheet, repeat_sheet))

sys_cols <- c("objectid", "globalid", "created_date", "created_user",
              "last_edited_date", "last_edited_user")

add_prefix <- function(df, prefix, keep) {
  names(df) <- ifelse(names(df) %in% keep, names(df), paste0(prefix, "_", names(df)))
  df
}


# ---- 4. Main form + sonde repeat --------------------------------------------
main <- dat[[main_sheet]] %>%
  select(-any_of(c("objectid", "username", "date"))) %>%
  add_prefix("form", keep = "uniquerowid")

rep <- dat[[repeat_sheet]] %>%
  select(-any_of(c("objectid", "created_user", "last_edited_user"))) %>%
  rename(sonde_rowid = uniquerowid, form_rowid = parentrowid)

combined <- rep %>%
  left_join(main, by = c("form_rowid" = "uniquerowid"))


# ---- 5. Probe sheets: number records per sonde, then line them up -----------
probes <- lapply(probe_sheets, function(s) {
  dat[[s]] %>%
    select(-any_of(sys_cols)) %>%
    rename(sonde_rowid = parentrowid) %>%
    group_by(sonde_rowid) %>%
    mutate(record_no = row_number()) %>%
    ungroup() %>%
    add_prefix(s, keep = c("sonde_rowid", "record_no"))
})

probe_wide <- Reduce(function(a, b) full_join(a, b, by = c("sonde_rowid", "record_no")),
                     probes)

combined <- combined %>%
  left_join(probe_wide, by = "sonde_rowid", relationship = "one-to-many") %>%
  mutate(record_no = coalesce(record_no, 1L),
         # The form's own date field is usually blank, so fall back to the
         # date the sonde entry was created
         date = as.Date(coalesce(as.POSIXct(date), as.POSIXct(created_date)))) %>%
  # Newest first; same-day entries by time entered (latest first); a sonde's records stay together
  arrange(desc(date), desc(created_date), form_rowid, sonde_rowid, record_no)


# ---- 5b. Remove test entries ------------------------------------------------
is_test <- function(id) {
  id <- trimws(as.character(id))
  !is.na(id) & (grepl(test_id_pattern, id, ignore.case = TRUE) | id %in% test_ids)
}

if (remove_test_entries) {
  test_rows <- combined %>% filter(is_test(sondeid))
  combined  <- combined %>% filter(!is_test(sondeid))
  message("Removed ", n_distinct(test_rows$sonde_rowid), " test entries (see 'Removed Test Entries' tab)")
} else {
  test_rows <- combined[0, ]
}


# ---- 6. Tidy up and order the columns ---------------------------------------
if (drop_empty_columns) {
  combined <- combined %>% select(where(~ !all(is.na(.x))))
}

# Column order:  front_cols -> probe data -> summary_cols -> everything else -> back_cols
front_cols <- c("form_created_date", "sondeid", "date", "initials",
                "instrument_type", "service_type")

# Final readings, cleaning checks, repairs and comments for each sonde
summary_cols <- c("probe_list", "solutionsetid", "tempcheck_yn", "clean_yn",
                  "restored_yn", "backinrotation", "finalcond", "finalph",
                  "finaldo", "finalturb", "finalbga", "finalchl",
                  "itemsrepairedreplaced", "externalrepaircontractor", "comments")

# Behind-the-scenes linking columns - kept, but moved to the very end
back_cols <- c("record_no", "form_rowid", "sonde_rowid", "form_created_user")

# Probe columns in the order set at the top; any probe sheet not listed goes last
probe_prefixes <- c(intersect(probe_order, probe_sheets), setdiff(probe_sheets, probe_order))
probe_blocks <- lapply(setNames(probe_prefixes, probe_prefixes), function(p)
  grep(paste0("^", p, "_"), names(combined), value = TRUE))

combined <- combined %>%
  select(any_of(front_cols), all_of(unname(unlist(probe_blocks))), any_of(summary_cols),
         everything(), any_of(back_cols)) %>%
  relocate(any_of(back_cols), .after = last_col())

# Remember which columns belong to which section (used for collapsible groups)
sections <- c(
  list(front = intersect(front_cols, names(combined))),
  probe_blocks,
  list(summary = intersect(summary_cols, names(combined)),
       back    = intersect(back_cols, names(combined)))
)
sections$other <- setdiff(names(combined), unlist(sections))
sections <- sections[c(setdiff(names(sections), c("other", "back")), "other", "back")]


# ---- 7. Summary tab: one row per sonde visit --------------------------------
# Each probe gets one overall result: F if ANY of its pass/fail checks failed,
# P if all recorded checks passed, blank if the probe wasn't checked.
summary_tbl <- combined %>%
  distinct(sonde_rowid, .keep_all = TRUE) %>%
  select(any_of(c("date", "sondeid", "initials", "instrument_type", "service_type",
                  "sonde_rowid")))

probe_labels <- c(ph = "pH", dissolvedoxygen = "DO", turbidity = "Turbidity", bga = "BGA",
                  chl = "Chl", conductivity = "Conductivity", temperature = "Temperature")
result_cols <- character(0)

for (p in probe_prefixes) {
  cols <- grep(paste0("^", p, "_.*passfail"), names(combined), value = TRUE)
  if (length(cols) == 0) next
  m <- toupper(trimws(as.matrix(combined[cols])))
  res <- tibble(sonde_rowid = combined$sonde_rowid,
                f = rowSums(m == "F", na.rm = TRUE) > 0,
                p = rowSums(m == "P", na.rm = TRUE) > 0) %>%
    group_by(sonde_rowid) %>%
    summarise(res = if (any(f)) "F" else if (any(p)) "P" else NA_character_, .groups = "drop")
  col <- paste0(p, "_result")
  summary_tbl[[col]] <- res$res[match(summary_tbl$sonde_rowid, res$sonde_rowid)]
  result_cols <- c(result_cols, col)
}

fails <- as.matrix(summary_tbl[result_cols]) == "F"
fails[is.na(fails)] <- FALSE
label_of <- function(col) { p <- sub("_result$", "", col); ifelse(p %in% names(probe_labels), probe_labels[p], p) }
summary_tbl$any_failures  <- ifelse(rowSums(fails) > 0, "Yes", "No")
summary_tbl$failed_probes <- apply(fails, 1, function(r) paste(label_of(result_cols[r]), collapse = ", "))
summary_tbl$failed_probes[summary_tbl$failed_probes == ""] <- NA

counts <- combined %>% count(sonde_rowid, name = "record_count")
extra  <- combined %>% distinct(sonde_rowid, .keep_all = TRUE) %>%
  select(sonde_rowid, any_of(c("finalph", "finaldo", "finalturb", "finalbga", "finalchl",
                               "finalcond", "backinrotation", "itemsrepairedreplaced",
                               "externalrepaircontractor", "comments")))

summary_tbl <- summary_tbl %>%
  left_join(extra, by = "sonde_rowid") %>%
  left_join(counts, by = "sonde_rowid") %>%
  select(any_of(c("date", "sondeid", "initials", "instrument_type", "service_type",
                  "any_failures", "failed_probes")), all_of(result_cols),
         everything()) %>%
  relocate(any_of("sonde_rowid"), .after = last_col())


# ---- 7b. Readable column headers -------------------------------------------
# Names come from column_names.csv (edit it in Excel to change any header).
# Columns not listed there get a simple version: "_" -> space, Title Case.
lookup <- if (file.exists("column_names.csv")) {
  m <- read.csv("column_names.csv", stringsAsFactors = FALSE)
  setNames(m$display_name, m$column)
} else {
  message("Note: column_names.csv not found - using basic header names.")
  character(0)
}
nice_names <- function(cols) {
  out <- ifelse(cols %in% names(lookup), lookup[cols],
                tools::toTitleCase(gsub("_", " ", cols)))
  make.unique(unname(out), sep = " ")
}


# ---- 8. Probe rows whose sonde isn't in formrepeat --------------------------
orphans <- probe_wide %>% anti_join(rep, by = "sonde_rowid")
if (nrow(orphans) > 0) {
  message(nrow(orphans), " probe record(s) have no matching sonde row - see the 'Unmatched' tab")
}


# ---- 9. Build the formatted Excel workbook ----------------------------------
options(openxlsx.dateFormat = "yyyy-mm-dd", openxlsx.datetimeFormat = "yyyy-mm-dd hh:mm")

wb        <- createWorkbook()
hdr_style <- createStyle(textDecoration = "bold", fgFill = "#D9E1F2", wrapText = TRUE,
                         valign = "center", border = "bottom")
red_style <- createStyle(fontColour = "#9C0006", bgFill = "#FFC7CE")

# raw_names: original column names (used to find pass/fail and comment columns)
add_sheet <- function(name, df, raw_names, freeze_cols = 0, red_if = list(), groups = list()) {
  addWorksheet(wb, name)
  writeData(wb, name, df, headerStyle = hdr_style, withFilter = TRUE)   # filter buttons
  setRowHeights(wb, name, rows = 1, heights = 45)
  setColWidths(wb, name, cols = seq_along(df), widths = 14)
  wide <- grep("comment|repaired|notes|probe_list", raw_names)
  if (length(wide)) setColWidths(wb, name, cols = wide, widths = 40)
  
  # Frozen header row (and first columns)
  if (freeze_cols > 0) {
    freezePane(wb, name, firstActiveRow = 2, firstActiveCol = freeze_cols + 1)
  } else {
    freezePane(wb, name, firstRow = TRUE)
  }
  
  # Red highlighting, e.g. list(F = <columns>, Yes = <columns>)
  if (nrow(df) > 0) for (val in names(red_if)) for (i in red_if[[val]]) {
    conditionalFormatting(wb, name, cols = i, rows = 2:(nrow(df) + 1),
                          rule = paste0('=="', val, '"'), style = red_style)
  }
  
  # Collapsible column groups (+/- buttons above the column letters)
  for (g in groups) if (length(g) > 0) groupColumns(wb, name, cols = g)
  # Put each +/- button on the section's first (label) column, not the one after
  if (length(groups) > 0) {
    ws <- which(names(wb) == name)
    wb$worksheets[[ws]]$sheetPr <- c(wb$worksheets[[ws]]$sheetPr, '<outlinePr summaryRight="0"/>')
  }
}

# Summary tab
add_sheet("Summary", setNames(summary_tbl, nice_names(names(summary_tbl))), names(summary_tbl),
          freeze_cols = 2,
          red_if = list(F   = match(result_cols, names(summary_tbl)),
                        Yes = match("any_failures", names(summary_tbl))))

# Combined tab: each section collapses down to its first column, which stays
# visible as a label (Excel merges groups that touch, so one column is left out)
col_groups <- lapply(sections[names(sections) != "front"], function(cols) {
  idx <- match(cols, names(combined))
  if (length(idx) > 1) idx[-1] else integer(0)
})
add_sheet("Combined", setNames(combined, nice_names(names(combined))), names(combined),
          freeze_cols = 2,
          red_if = list(F = grep("passfail", names(combined))),
          groups = col_groups)

if (nrow(test_rows) > 0) {
  add_sheet("Removed Test Entries", setNames(test_rows, nice_names(names(test_rows))),
            names(test_rows), freeze_cols = 2)
}
if (nrow(orphans) > 0) {
  add_sheet("Unmatched", setNames(orphans, nice_names(names(orphans))), names(orphans),
            red_if = list(F = grep("passfail", names(orphans))))
}

run_info <- data.frame(
  Item  = c("Data source", "Data as of", "Refreshed", "Sonde entries (Summary rows)",
            "Combined rows", "Combined columns", "Entries with any failure",
            "Test entries removed", "Unmatched probe records"),
  Value = c(source_label, format(source_time, "%Y-%m-%d %H:%M"),
            format(Sys.time(), "%Y-%m-%d %H:%M"), nrow(summary_tbl), nrow(combined),
            ncol(combined), sum(summary_tbl$any_failures == "Yes"),
            n_distinct(test_rows$sonde_rowid), nrow(orphans))
)
addWorksheet(wb, "Refresh Info")
writeData(wb, "Refresh Info", run_info, headerStyle = hdr_style)
setColWidths(wb, "Refresh Info", cols = 1:2, widths = c(30, 40))


# ---- 10. Save ---------------------------------------------------------------
ok <- tryCatch({ saveWorkbook(wb, out_file, overwrite = TRUE); TRUE },
               error = function(e) FALSE)
if (!ok) {
  stop("Couldn't save ", out_file, " - it's probably open in Excel.\n",
       "Close it and run the refresh again.")
}

message("\nDone! Summary: ", nrow(summary_tbl), " sonde entries (",
        sum(summary_tbl$any_failures == "Yes"), " with failures). Combined: ",
        nrow(combined), " rows x ", ncol(combined), " columns")
message("Saved to: ", normalizePath(out_file))
if (open_when_done && .Platform$OS.type == "windows") shell.exec(normalizePath(out_file))

#Credits to Roshane Peters
