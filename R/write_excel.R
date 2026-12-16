#' Write data to an Excel workbook
#'
#' Writes one or more tables to an `.xlsx` workbook in memory and returns the
#' workbook as a raw vector. If `path` is given, the workbook is also written to
#' that file. The writer is the Rust crate `rust_xlsxwriter`.
#'
#' @param x A data frame (or tibble), an `arrow::Table`, an
#'   `arrow::RecordBatch`, or a list of these. Each list element becomes one
#'   worksheet.
#' @param path `NULL`, or a single file path. When a path is given, the workbook
#'   is written to it, and an existing file is replaced.
#' @param sheet `NULL`, or the worksheet name when `x` is a single table. The
#'   default name is `"Sheet1"`. For a list, the list names are the worksheet
#'   names, and `sheet` must be `NULL`. An unnamed list gives the worksheets
#'   `"Sheet1"`, `"Sheet2"`, and so on.
#'
#' @return A raw vector that holds the complete `.xlsx` file. It is returned
#'   invisibly when `path` is given. Pass it to [read_excel()], [writeBin()], or
#'   an upload function.
#'
#' @section Worksheet layout:
#' Row 1 holds the column names in bold and is frozen. Column widths fit the
#' header and the first 1,000 data rows, up to about 55 characters. A table
#' with zero rows gives a header row only.
#'
#' @section Cell values:
#' - Logical columns become Excel booleans.
#' - Integer, double, and 64-bit integer columns become numbers. Excel stores
#'   every number as a double, so integers above 2^53 in absolute value lose
#'   precision, and `write_excel()` warns for each such column.
#' - `NaN`, `Inf`, and `-Inf` become the text `"NaN"`, `"Inf"`, and `"-Inf"`,
#'   because Excel has no such numbers.
#' - Character columns and factors become text. Text that starts with `=` stays
#'   text; `write_excel()` never writes formulas.
#' - `Date` columns become dates with the format `yyyy-mm-dd`.
#' - `POSIXct` columns become date-times with the format `yyyy-mm-dd hh:mm:ss`.
#' - `hms` columns become times (`hh:mm:ss`), and `difftime` columns become
#'   durations (`[h]:mm:ss`).
#' - `NA` values become empty cells.
#' - List, raw, and other nested columns are an error.
#'
#' @section Dates and times:
#' Excel has no time zones. `write_excel()` writes each `POSIXct` value as the
#' clock time in the column's time zone, as R prints it. [read_excel()] reads
#' date-times back as UTC, so a round trip keeps the clock time but not the
#' time zone. Excel shows dates from 1900-01-01 to 9999-12-31 only; dates
#' outside that range become ISO 8601 text, with a warning.
#'
#' @section Excel limits:
#' A worksheet has at most 1,048,576 rows (so 1,048,575 data rows below the
#' header) and 16,384 columns. A cell holds at most 32,767 characters. A
#' worksheet name has 1 to 31 characters, must not contain `[ ] : * ? / \`,
#' must not start or end with `'`, must be unique without regard to case, and
#' must not be `History`. `write_excel()` stops with an error when a table
#' breaks one of these limits.
#'
#' @section Error classes:
#' Invalid arguments and tables that break an Excel limit raise
#' `fastexcel_validation_error`. Errors while writing cells raise
#' `fastexcel_write_error`. Both inherit from `fastexcel_error`.
#'
#' @examples
#' df <- data.frame(
#'   city = c("Tulsa", "Norman"),
#'   population = c(413066L, 128026L),
#'   updated = as.Date(c("2026-07-01", "2026-07-01"))
#' )
#' bytes <- write_excel(df)
#' read_excel(bytes, as = "data.frame")
#'
#' # One worksheet per list element
#' bytes <- write_excel(list(cities = df, notes = data.frame(note = "draft")))
#' excel_sheets(bytes)
#'
#' # Also write a file
#' path <- tempfile(fileext = ".xlsx")
#' write_excel(df, path)
#' @export
write_excel <- function(x, path = NULL, sheet = NULL) {
  require_namespace("arrow")
  path <- validate_write_path(path)
  tables <- sheet_tables(x, sheet)
  validate_sheet_names(names(tables))
  for (name in names(tables)) {
    check_excel_size(tables[[name]], name)
  }
  tables <- lapply(tables, clock_times)

  streams <- vector("list", length(tables))
  on.exit(
    for (stream in streams) {
      if (!is.null(stream)) {
        utils::getFromNamespace("delete_arrow_array_stream", "arrow")(stream)
      }
    },
    add = TRUE
  )
  for (i in seq_along(tables)) {
    streams[[i]] <- export_table_stream(tables[[i]], names(tables)[[i]])
  }

  out <- tryCatch(
    .write_excel_raw(streams, names(tables)),
    fastexcel_error = function(e) {
      stop_fastexcel(conditionMessage(e), class = "fastexcel_write_error")
    }
  )
  for (message in out$warnings) {
    warning(message, call. = FALSE)
  }

  if (is.null(path)) {
    return(out$bytes)
  }
  writeBin(out$bytes, path)
  invisible(out$bytes)
}

validate_write_path <- function(path) {
  if (is.null(path)) {
    return(NULL)
  }
  if (!is.character(path) || length(path) != 1L || is.na(path) || !nzchar(path)) {
    stop_fastexcel("`path` must be NULL or a single non-empty string.", class = "fastexcel_validation_error")
  }
  path.expand(path)
}

is_writable_table <- function(x) {
  is.data.frame(x) || inherits(x, c("Table", "RecordBatch"))
}

# Returns a named list with one table per worksheet.
sheet_tables <- function(x, sheet) {
  if (is_writable_table(x)) {
    if (is.null(sheet)) {
      sheet <- "Sheet1"
    } else if (!is.character(sheet) || length(sheet) != 1L || is.na(sheet)) {
      stop_fastexcel("`sheet` must be NULL or a single string.", class = "fastexcel_validation_error")
    }
    return(stats::setNames(list(x), sheet))
  }

  if (!is.list(x)) {
    stop_fastexcel(
      "`x` must be a data frame, an arrow Table or RecordBatch, or a list of them.",
      class = "fastexcel_validation_error"
    )
  }
  if (!is.null(sheet)) {
    stop_fastexcel(
      "`sheet` must be NULL when `x` is a list; the list names are the sheet names.",
      class = "fastexcel_validation_error"
    )
  }
  if (length(x) == 0L) {
    stop_fastexcel("`x` must contain at least one table.", class = "fastexcel_validation_error")
  }
  not_tables <- which(!vapply(x, is_writable_table, logical(1L)))
  if (length(not_tables) > 0L) {
    stop_fastexcel(
      "Element ", not_tables[[1L]], " of `x` is not a data frame, an arrow Table, or a RecordBatch.",
      class = "fastexcel_validation_error"
    )
  }

  sheet_names <- names(x)
  if (is.null(sheet_names)) {
    sheet_names <- paste0("Sheet", seq_along(x))
  } else if (anyNA(sheet_names) || any(!nzchar(sheet_names))) {
    stop_fastexcel(
      "Name every element of `x`, or none of them.",
      class = "fastexcel_validation_error"
    )
  }
  stats::setNames(x, sheet_names)
}

# Excel's rules for worksheet names.
validate_sheet_names <- function(sheet_names) {
  for (name in sheet_names) {
    if (nchar(name, type = "chars") < 1L || nchar(name, type = "chars") > 31L) {
      stop_fastexcel(
        "Sheet name `", name, "` must have 1 to 31 characters.",
        class = "fastexcel_validation_error"
      )
    }
    if (any(strsplit(name, "", fixed = TRUE)[[1L]] %in% c("[", "]", ":", "*", "?", "/", "\\"))) {
      stop_fastexcel(
        "Sheet name `", name, "` must not contain any of the characters [ ] : * ? / \\.",
        class = "fastexcel_validation_error"
      )
    }
    if (startsWith(name, "'") || endsWith(name, "'")) {
      stop_fastexcel(
        "Sheet name `", name, "` must not start or end with an apostrophe.",
        class = "fastexcel_validation_error"
      )
    }
    if (identical(tolower(name), "history")) {
      stop_fastexcel(
        "Sheet name `", name, "` is reserved by Excel.",
        class = "fastexcel_validation_error"
      )
    }
  }
  duplicated_names <- sheet_names[duplicated(tolower(sheet_names))]
  if (length(duplicated_names) > 0L) {
    stop_fastexcel(
      "Sheet name `", duplicated_names[[1L]], "` is used more than once. ",
      "Excel compares sheet names without regard to case.",
      class = "fastexcel_validation_error"
    )
  }
}

check_excel_size <- function(table, sheet) {
  if (is.data.frame(table)) {
    n_rows <- nrow(table)
    n_cols <- ncol(table)
  } else {
    n_rows <- table$num_rows
    n_cols <- table$num_columns
  }
  max_rows <- 1048575
  max_cols <- 16384
  if (n_rows > max_rows) {
    stop_fastexcel(
      "Sheet `", sheet, "` has ", format(n_rows, big.mark = ",", scientific = FALSE),
      " data rows, but Excel allows at most 1,048,575 data rows below the header row.",
      class = "fastexcel_validation_error"
    )
  }
  if (n_cols > max_cols) {
    stop_fastexcel(
      "Sheet `", sheet, "` has ", format(n_cols, big.mark = ",", scientific = FALSE),
      " columns, but Excel allows at most 16,384 columns.",
      class = "fastexcel_validation_error"
    )
  }
}

utc_time_zones <- c("UTC", "GMT", "Etc/UTC", "Etc/GMT", "Etc/Zulu", "Zulu", "Z", "+00:00")

# Excel has no time zones. Replace each date-time column that has a time zone
# with its clock time in that zone, labeled UTC, so the writer can treat every
# timestamp as a clock time.
clock_times <- function(table) {
  if (is.data.frame(table)) {
    for (j in seq_along(table)) {
      if (inherits(table[[j]], "POSIXct")) {
        table[[j]] <- posixct_clock_time(table[[j]])
      }
    }
    return(table)
  }

  for (field in table$schema$fields) {
    type <- field$type
    if (!inherits(type, "Timestamp")) {
      next
    }
    time_zone <- type$timezone()
    if (!nzchar(time_zone) || time_zone %in% utc_time_zones) {
      next
    }
    values <- as.vector(table[[field$name]])
    table[[field$name]] <- arrow::Array$create(posixct_clock_time(values))
  }
  table
}

posixct_clock_time <- function(x) {
  time_zone <- attr(x, "tzone")
  time_zone <- if (is.null(time_zone)) "" else time_zone[[1L]]
  seconds <- as.numeric(x)
  if (!time_zone %in% utc_time_zones) {
    offset <- as.POSIXlt(x, tz = time_zone)$gmtoff
    if (is.null(offset) || anyNA(offset[!is.na(seconds)])) {
      # Some platforms do not report the UTC offset; parse the printed clock
      # time instead.
      clock <- format(x, "%Y-%m-%d %H:%M:%OS6", tz = time_zone)
      return(as.POSIXct(clock, format = "%Y-%m-%d %H:%M:%OS", tz = "UTC"))
    }
    seconds <- seconds + offset
  }
  .POSIXct(seconds, tz = "UTC")
}

export_table_stream <- function(table, sheet) {
  reader <- tryCatch(
    arrow::as_record_batch_reader(table),
    error = function(e) {
      stop_fastexcel(
        "Could not convert sheet `", sheet, "` to Arrow: ", conditionMessage(e),
        class = "fastexcel_validation_error"
      )
    }
  )
  stream <- utils::getFromNamespace("allocate_arrow_array_stream", "arrow")()
  reader$export_to_c(stream)
  stream
}
