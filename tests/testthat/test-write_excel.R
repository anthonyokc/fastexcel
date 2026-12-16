read_back <- function(bytes, ...) {
  read_excel(bytes, as = "data.frame", ...)
}

# Returns the text of one part of the workbook ZIP, such as
# "xl/worksheets/sheet1.xml".
workbook_part <- function(bytes, part) {
  zip_path <- tempfile(fileext = ".xlsx")
  out_dir <- tempfile("fastexcel-unzip-")
  on.exit(unlink(c(zip_path, out_dir), recursive = TRUE), add = TRUE)
  writeBin(bytes, zip_path)
  utils::unzip(zip_path, files = part, exdir = out_dir)
  paste(readLines(file.path(out_dir, part), warn = FALSE), collapse = "\n")
}

test_that("write_excel() returns xlsx bytes that read_excel() reads back", {
  df <- data.frame(
    int = c(1L, NA, -3L),
    dbl = c(1.5, NA, 2.25),
    chr = c("a", NA, "=1+1"),
    lgl = c(TRUE, NA, FALSE),
    fct = factor(c("x", NA, "y"))
  )

  bytes <- write_excel(df)
  expect_type(bytes, "raw")
  expect_identical(bytes[1:4], as.raw(c(0x50, 0x4b, 0x03, 0x04)))

  out <- read_back(bytes)
  expect_identical(names(out), names(df))
  expect_equal(out$int, c(1, NA, -3))
  expect_equal(out$dbl, df$dbl)
  expect_identical(out$chr, df$chr)
  expect_identical(out$lgl, df$lgl)
  expect_identical(out$fct, as.character(df$fct))
})

test_that("NA values become empty cells", {
  bytes <- write_excel(data.frame(a = c(1, NA, 3), b = c(NA, "x", NA)))
  sheet_xml <- workbook_part(bytes, "xl/worksheets/sheet1.xml")
  # Row 2 holds a number in A2 and no cell in B2; row 3 holds only B3.
  expect_match(sheet_xml, '<c r="A2"', fixed = TRUE)
  expect_false(grepl('<c r="B2"', sheet_xml, fixed = TRUE))
  expect_false(grepl('<c r="A3"', sheet_xml, fixed = TRUE))
})

test_that("NaN, Inf, and -Inf become text", {
  bytes <- write_excel(data.frame(x = c(NaN, Inf, -Inf)))
  out <- read_back(bytes, dtypes = "string")
  expect_identical(out$x, c("NaN", "Inf", "-Inf"))
})

test_that("dates and date-times keep their clock time", {
  df <- data.frame(
    date = as.Date(c("2026-12-16", NA, "1900-03-01", "1900-01-01")),
    time = as.POSIXct(
      c("2026-12-16 08:30:15", NA, "1999-12-31 23:59:59", "2000-02-29 00:00:00"),
      tz = "UTC"
    )
  )
  out <- read_back(write_excel(df))
  expect_identical(as.Date(out$date), df$date)
  expect_equal(as.numeric(out$time), as.numeric(df$time))

  sheet_xml <- workbook_part(write_excel(df), "xl/styles.xml")
  expect_match(sheet_xml, "yyyy-mm-dd", fixed = TRUE)
  expect_match(sheet_xml, "yyyy-mm-dd hh:mm:ss", fixed = TRUE)
})

test_that("a POSIXct column keeps the clock time of its time zone", {
  chicago <- as.POSIXct(c("2026-01-02 03:04:05", "2026-07-02 03:04:05"), tz = "America/Chicago")
  out <- read_back(write_excel(data.frame(time = chicago)))
  expect_identical(
    format(out$time, "%Y-%m-%d %H:%M:%S", tz = "UTC"),
    c("2026-01-02 03:04:05", "2026-07-02 03:04:05")
  )

  table <- arrow::arrow_table(time = chicago)
  out <- read_back(write_excel(table))
  expect_identical(
    format(out$time, "%Y-%m-%d %H:%M:%S", tz = "UTC"),
    c("2026-01-02 03:04:05", "2026-07-02 03:04:05")
  )
})

test_that("dates outside the Excel range become ISO 8601 text with a warning", {
  df <- data.frame(date = as.Date(c("1850-06-01", "2026-01-01")))
  expect_warning(bytes <- write_excel(df), "outside the Excel range")
  out <- read_back(bytes, dtypes = "string")
  expect_identical(out$date[[1L]], "1850-06-01")
})

test_that("hms times and difftime durations keep their seconds", {
  skip_if_not_installed("hms")
  df <- data.frame(dur = as.difftime(c(90, NA, 108000), units = "secs"))
  df$time <- hms::hms(seconds = c(3661, NA, 0))
  out <- read_back(write_excel(df))
  expect_equal(as.numeric(out$dur, units = "secs"), c(90, NA, 108000))
  expect_identical(format(out$time, "%H:%M:%S", tz = "UTC"), c("01:01:01", NA, "00:00:00"))
})

test_that("integer64 values up to 2^53 stay exact and larger values warn", {
  skip_if_not_installed("bit64")
  exact <- data.frame(id = bit64::as.integer64(c("9007199254740992", NA, "-9007199254740992")))
  expect_no_warning(bytes <- write_excel(exact))
  out <- read_back(bytes)
  expect_identical(out$id, c(2^53, NA, -2^53))

  large <- data.frame(id = bit64::as.integer64("9007199254740993"))
  expect_warning(write_excel(large), "larger than 2\\^53")
})

test_that("arrow Tables and RecordBatches give the same cells as data frames", {
  df <- data.frame(a = 1:3, b = c("x", "y", "z"))
  chunked <- arrow::concat_tables(arrow::arrow_table(df[1:2, ]), arrow::arrow_table(df[3, ]))
  expect_gt(chunked$b$num_chunks, 1L)

  expected <- read_back(write_excel(df))
  expect_identical(read_back(write_excel(chunked)), expected)
  expect_identical(read_back(write_excel(arrow::record_batch(df))), expected)
})

test_that("a named list gives one sheet per element, in order", {
  bytes <- write_excel(list(
    cities = data.frame(city = "Tulsa"),
    counts = arrow::arrow_table(n = 1:2)
  ))
  expect_identical(excel_sheets(bytes), c("cities", "counts"))
  expect_identical(read_back(bytes, sheet = "cities")$city, "Tulsa")
  expect_equal(read_back(bytes, sheet = "counts")$n, c(1, 2))
})

test_that("an unnamed list gives Sheet1, Sheet2, and so on", {
  bytes <- write_excel(list(data.frame(a = 1), data.frame(b = 2)))
  expect_identical(excel_sheets(bytes), c("Sheet1", "Sheet2"))
})

test_that("`sheet` names the worksheet of a single table", {
  expect_identical(excel_sheets(write_excel(data.frame(a = 1))), "Sheet1")
  expect_identical(excel_sheets(write_excel(data.frame(a = 1), sheet = "Data")), "Data")
})

test_that("`path` also writes the bytes to a file and returns them invisibly", {
  path <- tempfile(fileext = ".xlsx")
  on.exit(unlink(path), add = TRUE)
  expect_invisible(bytes <- write_excel(data.frame(a = 1:2), path))
  expect_identical(readBin(path, "raw", file.size(path)), bytes)
  expect_equal(read_excel(path, as = "data.frame")$a, c(1, 2))
})

test_that("a data frame with zero rows gives a header row only", {
  df <- data.frame(a = integer(), b = character())
  sheet_xml <- workbook_part(write_excel(df), "xl/worksheets/sheet1.xml")
  expect_match(sheet_xml, '<c r="A1"', fixed = TRUE)
  expect_match(sheet_xml, '<c r="B1"', fixed = TRUE)
  expect_false(grepl('<c r="A2"', sheet_xml, fixed = TRUE))
})

test_that("a data frame with zero columns gives an empty worksheet", {
  bytes <- write_excel(data.frame())
  expect_identical(excel_sheets(bytes), "Sheet1")
  sheet_xml <- workbook_part(bytes, "xl/worksheets/sheet1.xml")
  expect_false(grepl("<c r=", sheet_xml, fixed = TRUE))
})

test_that("the header row is bold and frozen", {
  bytes <- write_excel(data.frame(a = 1))
  sheet_xml <- workbook_part(bytes, "xl/worksheets/sheet1.xml")
  expect_match(sheet_xml, 'ySplit="1"', fixed = TRUE)
  expect_match(sheet_xml, 'state="frozen"', fixed = TRUE)
  expect_match(workbook_part(bytes, "xl/styles.xml"), "<b/>", fixed = TRUE)
})

test_that("a table with more rows than Excel allows is an error", {
  rows <- data.frame(a = integer(1048576))
  expect_error(write_excel(rows), "at most 1,048,575 data rows", class = "fastexcel_validation_error")
  expect_error(
    write_excel(arrow::arrow_table(rows)),
    "at most 1,048,575 data rows",
    class = "fastexcel_validation_error"
  )
})

test_that("a table with more columns than Excel allows is an error", {
  cols <- as.data.frame(matrix(1L, nrow = 1L, ncol = 16385L))
  expect_error(write_excel(cols), "at most 16,384 columns", class = "fastexcel_validation_error")
})

test_that("text longer than an Excel cell allows is an error", {
  df <- data.frame(note = c("short", strrep("a", 32768L)))
  expect_error(
    write_excel(df, sheet = "Notes"),
    "sheet `Notes`, column `note`, Excel row 3",
    class = "fastexcel_write_error"
  )
})

test_that("invalid sheet names are errors", {
  df <- data.frame(a = 1)
  expect_error(write_excel(df, sheet = strrep("a", 32L)), "1 to 31", class = "fastexcel_validation_error")
  expect_error(write_excel(df, sheet = ""), "1 to 31", class = "fastexcel_validation_error")
  expect_error(write_excel(df, sheet = "a/b"), "must not contain", class = "fastexcel_validation_error")
  expect_error(write_excel(df, sheet = "'a"), "apostrophe", class = "fastexcel_validation_error")
  expect_error(write_excel(df, sheet = "history"), "reserved", class = "fastexcel_validation_error")
  expect_error(
    write_excel(list(Data = df, data = df)),
    "more than once",
    class = "fastexcel_validation_error"
  )
})

test_that("invalid arguments are errors", {
  df <- data.frame(a = 1)
  expect_error(write_excel(1:3), "must be a data frame", class = "fastexcel_validation_error")
  expect_error(write_excel(list()), "at least one table", class = "fastexcel_validation_error")
  expect_error(write_excel(list(df, 1)), "Element 2", class = "fastexcel_validation_error")
  expect_error(write_excel(list(a = df, df)), "Name every element", class = "fastexcel_validation_error")
  expect_error(write_excel(list(a = df), sheet = "b"), "must be NULL", class = "fastexcel_validation_error")
  expect_error(write_excel(df, path = c("a", "b")), "`path`", class = "fastexcel_validation_error")
})

test_that("a list column is an error that names the column", {
  df <- data.frame(id = 1:2)
  df$items <- list(1:2, 3)
  expect_error(write_excel(df), "column `items`", class = "fastexcel_write_error")
})
