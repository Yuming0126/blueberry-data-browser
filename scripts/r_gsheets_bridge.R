suppressPackageStartupMessages({
  library(googlesheets4)
  library(jsonlite)
})

args <- commandArgs(trailingOnly = TRUE)
if (length(args) < 6) {
  stop("Usage: r_gsheets_bridge.R <operation> <sheet_id> <sheet_name> <cache_dir> <email> <payload_json>")
}

operation <- args[[1]]
sheet_id <- args[[2]]
sheet_name <- args[[3]]
cache_dir <- args[[4]]
email_arg <- args[[5]]
payload_json <- args[[6]]

email <- if (!nzchar(email_arg) || identical(toupper(email_arg), "TRUE")) TRUE else email_arg
scopes <- c("https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive")

gs4_auth(scopes = scopes, cache = cache_dir, email = email)

as_character_frame <- function(df) {
  if (nrow(df) == 0 || ncol(df) == 0) {
    return(as.data.frame(df, stringsAsFactors = FALSE))
  }
  as.data.frame(lapply(df, function(col) {
    col[is.na(col)] <- ""
    as.character(col)
  }), stringsAsFactors = FALSE, check.names = FALSE)
}

payload_to_frame <- function(path) {
  payload <- fromJSON(path, simplifyVector = TRUE)
  columns <- as.character(payload$columns)
  rows <- payload$rows
  if (length(rows) == 0) {
    out <- as.data.frame(setNames(replicate(length(columns), character(), simplify = FALSE), columns))
  } else {
    out <- as.data.frame(rows, stringsAsFactors = FALSE, check.names = FALSE)
    names(out) <- columns
  }
  as_character_frame(out)
}

if (identical(operation, "read_values")) {
  df <- suppressMessages(read_sheet(
    ss = sheet_id,
    sheet = sheet_name,
    col_names = FALSE,
    na = "",
    .name_repair = "minimal",
    guess_max = 100000
  ))
  df <- as_character_frame(df)
  rows <- lapply(seq_len(nrow(df)), function(i) unname(as.character(df[i, , drop = TRUE])))
  write_json(rows, stdout(), auto_unbox = TRUE, na = "null")
} else if (identical(operation, "write_frame")) {
  df <- payload_to_frame(payload_json)
  sheet_clear(ss = sheet_id, sheet = sheet_name)
  range_write(ss = sheet_id, data = df, sheet = sheet_name, col_names = TRUE, reformat = FALSE)
  write_json(list(ok = TRUE), stdout(), auto_unbox = TRUE)
} else if (identical(operation, "append_rows")) {
  df <- payload_to_frame(payload_json)
  if (nrow(df) > 0) {
    sheet_append(ss = sheet_id, data = df, sheet = sheet_name)
  }
  write_json(list(ok = TRUE), stdout(), auto_unbox = TRUE)
} else {
  stop(sprintf("Unsupported operation: %s", operation))
}
