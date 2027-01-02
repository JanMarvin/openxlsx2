test_that("test return values for wb_save", {
  tempFile <- temp_xlsx()
  on.exit(unlink(tempFile), add = TRUE)

  wb <- wb_add_worksheet(wb_workbook(), "name")
  expect_identical(tempFile, wb_save(wb, tempFile)$path)
  expect_error(wb_save(wb, tempFile), NA)
  expect_error(wb_save(wb, tempFile, overwrite = FALSE))

  expect_identical(tempFile, wb_save(wb, tempFile)$path)
})

# regression test for a typo
test_that("regression test for #248", {

  # Basic data frame
  df <- data.frame(number = 1:3, percent = 4:6 / 100)
  tempFile <- temp_xlsx()
  on.exit(unlink(tempFile), add = TRUE)

  # no formatting
  expect_silent(write_xlsx(df, tempFile, overwrite = TRUE))

  # Change column class to percentage
  class(df$percent) <- "percentage"
  expect_silent(write_xlsx(df, tempFile, overwrite = TRUE))
})


# test for hyperrefs
test_that("creating hyperlinks", {

  # prepare a file
  tempFile <- temp_xlsx()
  on.exit(unlink(tempFile), add = TRUE)

  sheet <- "test"
  wb <- wb_add_worksheet(wb_workbook(), sheet)
  img <- "D:/somepath/somepicture.png"

  # warning: col and row provided, but not required
  expect_warning(
    linkString <- create_hyperlink(col = 1, row = 4,
                                   text = "test.png", file = img))

  linkString2 <- create_hyperlink(text = "test.png", file = img)

  # col and row not needed
  expect_equal(linkString, linkString2)

  # write file without errors
  wb$add_formula(sheet, x = linkString, start_col = 1, start_row = 1)
  expect_silent(wb_save(wb, tempFile, overwrite = TRUE))

  # TODO: add a check that the written xlsx file contains linkString

})

test_that("write_data2", {
  # create a workbook and add some sheets
  wb <- wb_workbook()

  wb$add_worksheet("sheet1")
  write_data2(wb, "sheet1", mtcars, colNames = TRUE, rowNames = TRUE)

  wb$add_worksheet("sheet2")
  write_data2(wb, "sheet2", cars, colNames = FALSE)

  wb$add_worksheet("sheet3")
  write_data2(wb, "sheet3", letters)

  wb$add_worksheet("sheet4")
  write_data2(wb, "sheet4", as.data.frame(Titanic), startRow = 2, startCol = 2)

  file <- temp_xlsx()
  on.exit(unlink(file), add = TRUE)

  wb_save(wb, file)

  wb1 <- wb_load(file)

  expect_equal(
    mtcars,
    wb_to_df(wb1, "sheet1", row_names = TRUE),
    ignore_attr = TRUE
  )

  expect_equal(cars, wb_to_df(wb1, "sheet2", col_names = FALSE), ignore_attr = TRUE)

  expect_equal(
    letters,
    as.character(wb_to_df(wb1, "sheet3", col_names = FALSE))
  )

  expect_equal(
    wb_to_df(wb1, "sheet4"),
    as.data.frame(Titanic, stringsAsFactors = FALSE),
    ignore_attr = TRUE
  )

})


test_that("write xlsx", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  df <- data.frame(a = 1:26, b = letters)

  wb <- write_xlsx(df, tmp, tab_colour = "#4F81BD")
  exp <- "<sheetPr><tabColor rgb=\"FF4F81BD\"/></sheetPr>"
  got <- wb$worksheets[[1]]$sheetPr
  expect_equal(got, exp)

  expect_error(write_xlsx(df, tmp, as_table = "YES"), "as_table must be a logical")

  expect_error(write_xlsx(df, tmp, sheet_name = paste0(letters, letters, collapse = "")),
               "sheet_name to long! Max length is 31 characters")

  expect_error(write_xlsx(df, tmp, zoom = "FULL"), "zoom must be numeric")

  wb <- write_xlsx(df, tmp, zoom = 200)
  got <- xml_attr(wb$worksheets[[1]]$sheetViews, "sheetViews", "sheetView")[[1]][["zoomScale"]]
  expect_equal(got, "200")

  wb <- write_xlsx(x = list("S1" = df, "S2" = df), tmp, sheet_name = c("Sheet1", "Sheet2"))
  exp <- c("Sheet1", "Sheet2")
  got <- unname(wb$get_sheet_names())
  expect_equal(got, exp)

  wb <- write_xlsx(x = list("S1" = df, "S2" = df), file = tmp)
  exp <- c("S1", "S2")
  got <- unname(wb$get_sheet_names())
  expect_equal(got, exp)

  wb <- write_xlsx(x = list("S1" = df, "S2" = df), tmp, tab_colour = "#4F81BD")
  exp <- "<sheetPr><tabColor rgb=\"FF4F81BD\"/></sheetPr>"
  got <- unique(vapply(wb$worksheets, function(x) x$sheetPr, NA_character_))
  expect_equal(got, exp)

  l <- list(letters)
  names(l) <- paste0(letters, letters, collapse = "")
  expect_warning(write_xlsx(l, tmp), "Truncating list names to 31 characters")

  expect_error(write_xlsx(df, tmp, grid_lines = "YES"), "Argument grid_lines must be TRUE or FALSE")

  wb <- write_xlsx(df, tmp, grid_lines = FALSE)
  got <- xml_attr(wb$worksheets[[1]]$sheetViews, "sheetViews", "sheetView")[[1]][["showGridLines"]]
  expect_equal(got, "0")

  expect_error(write_xlsx(df, tmp, overwrite = FALSE), "File already exists!")

  expect_error(write_xlsx(df, tmp, overwrite = "NO"), "Argument overwrite must be TRUE or FALSE")

  # no filter in sheet
  wb_nf <- write_xlsx(df, with_filter = FALSE)
  exp <- character()
  got <- wb_nf$worksheets[[1]]$autoFilter
  expect_equal(got, exp)

  # filter in sheet
  wb_wf <- write_xlsx(df, with_filter = TRUE)
  exp <- "<autoFilter ref=\"A1:B27\"/>"
  got <- wb_wf$worksheets[[1]]$autoFilter
  expect_equal(got, exp)

  # no filter in table
  wb_nf <- write_xlsx(df, as_table = TRUE, with_filter = FALSE)
  exp <- character()
  got <- wb_nf$worksheets[[1]]$autoFilter
  expect_equal(got, exp)

  exp <- character()
  got <- xml_node(wb_nf$tables$tab_xml, "table", "autoFilter")
  expect_equal(got, exp)

  # filter in table
  wb_wf <- write_xlsx(df, as_table = TRUE, with_filter = TRUE)
  exp <- character()
  got <- wb_wf$worksheets[[1]]$autoFilter
  expect_equal(got, exp)

  exp <- "<autoFilter ref=\"A1:B27\"/>"
  got <- xml_node(wb_wf$tables$tab_xml, "table", "autoFilter")
  expect_equal(got, exp)

  expect_error(write_xlsx(df, tmp, with_filter = "NO"), "Argument with_filter must be TRUE or FALSE")

  wb <- write_xlsx(df, start_row = 2)
  got <- min(as.numeric(wb$worksheets[[1]]$sheet_data$cc$row_r))
  expect_equal(got, 2.0)

  expect_error(write_xlsx(df, start_row = -1), "start_row must be a positive integer")

  wb <- write_xlsx(df, start_col = "B")
  got <- min(wb$worksheets[[1]]$sheet_data$cc$c_r)
  expect_equal(got, "B")

  wb <- write_xlsx(df, start_col = "2")
  got <- min(wb$worksheets[[1]]$sheet_data$cc$c_r)
  expect_equal(got, "B")

  wb <- write_xlsx(df, start_col = 2)
  got <- min(wb$worksheets[[1]]$sheet_data$cc$c_r)
  expect_equal(got, "B")

  expect_error(write_xlsx(df, start_col = -1), "Column exceeds valid range")

  expect_error(write_xlsx(df, tmp, col.names = "NO"), "Argument col.names must be TRUE or FALSE")

  wb1 <- write_xlsx(df, col.names = TRUE)
  wb2 <- write_xlsx(df, col_names = TRUE)

  expect_equal(
    wb1$worksheets[[1]]$sheet_data$cc,
    wb2$worksheets[[1]]$sheet_data$cc
  )

  got <- wb1$to_df(dims = "A1:B1", col_names = FALSE)
  got <- unname(unlist(got[1, ]))
  expect_equal(got, c("a", "b"))

  wb1 <- write_xlsx(df, col.names = FALSE)
  wb2 <- write_xlsx(df, col_names = FALSE)

  expect_equal(
    wb1$worksheets[[1]]$sheet_data$cc,
    wb2$worksheets[[1]]$sheet_data$cc
  )

  got <- wb1$to_df(dims = "A1:B1", col_names = FALSE)
  expect_equal(got$A, 1.0)
  expect_equal(got$B, "a")

  expect_error(write_xlsx(df, tmp, col_names = "NO"), "Argument col_names must be TRUE or FALSE")
  expect_error(write_xlsx(df, tmp, row.names = "NO"), "Argument row.names must be TRUE or FALSE")
  expect_error(write_xlsx(df, tmp, row_names = "NO"), "Argument row_names must be TRUE or FALSE")

  wb1 <- write_xlsx(df, row.names = TRUE)
  wb2 <- write_xlsx(df, row_names = TRUE)
  expect_equal(wb1$to_df(), wb2$to_df())

  exp <- as.character(1:26)
  got <- wb1$to_df()[, 1]
  expect_equal(exp, got)

  wb <- write_xlsx(df, col_widths = "auto")
  exp <- c(
    "<col min=\"1\" max=\"1\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"4.711\"/>",
    "<col min=\"2\" max=\"2\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"3.711\"/>"
  )
  got <- wb$worksheets[[1]]$cols_attr
  expect_equal(got, exp)

  wb <- write_xlsx(list(df, df), first_active_col = 2, first_active_row = 2)
  exp <- "<pane ySplit=\"1\" xSplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  got <- wb$worksheets[[1]]$freezePane
  expect_equal(exp, got)

  got <- wb$worksheets[[2]]$freezePane
  expect_equal(exp, got)

  wb <- write_xlsx(list(df, df), first_col = FALSE, first_row = FALSE)
  exp <- character()
  got <- wb$worksheets[[1]]$freezePane
  expect_equal(exp, got)

  wb <- write_xlsx(list(df, df), first_col = TRUE, first_row = TRUE)
  exp <- "<pane ySplit=\"1\" xSplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  got <- wb$worksheets[[1]]$freezePane
  expect_equal(exp, got)

  wb <- write_xlsx(list(df, df), first_col = TRUE, first_row = FALSE)
  exp <- "<pane xSplit=\"1\" topLeftCell=\"B1\" activePane=\"topRight\" state=\"frozen\"/>"
  got <- wb$worksheets[[1]]$freezePane
  expect_equal(exp, got)

  wb <- write_xlsx(list(df, df), first_col = FALSE, first_row = TRUE)
  exp <- "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/>"
  got <- wb$worksheets[[1]]$freezePane
  expect_equal(exp, got)

  wb <- write_xlsx(df, as_table = TRUE, table_style = "TableStyleLight9")
  got <- xml_attr(wb$tables$tab_xml, "table", "tableStyleInfo")[[1]][["name"]]
  expect_equal(got, "TableStyleLight9")

})


test_that("example", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  # write to working directory
  expect_silent(write_xlsx(iris, file = tmp, col_names = TRUE))

  expect_silent(
    write_xlsx(iris,
               file = tmp,
               col_names = TRUE
    )
  )

  ## Lists elements are written to individual worksheets, using list names as sheet names if available
  l <- list("IRIS" = iris, "MTCATS" = mtcars, matrix(runif(1000), ncol = 5))
  write_xlsx(l, tmp, col_widths = c(NA, "auto", "auto"))

  expect_silent(write_xlsx(l, tmp,
                           start_col = c(1, 2, 3), start_row = 2,
                           as_table = c(TRUE, TRUE, FALSE), with_filter = c(TRUE, FALSE, FALSE)
  ))

  # specify column widths for multiple sheets
  expect_silent(write_xlsx(l, tmp, col_widths = 20))
  expect_silent(write_xlsx(l, tmp, col_widths = list(100, 200, 300)))
  expect_silent(write_xlsx(l, tmp, col_widths = list(rep(10, 5), rep(8, 11), rep(5, 5))))

})

test_that("writing NA, NaN and Inf", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_workbook()

  x <- data.frame(x = c(NA, Inf, -Inf, NaN))
  wb$add_worksheet("Test1")$add_data(x = x)$save(tmp)

  # we wont get the same input back
  exp <- c(NA_character_, "#NUM!", "#NUM!", "#VALUE!")
  got <- unname(unlist(wb_to_df(tmp)))
  expect_equal(exp, got)

  wb$clone_worksheet(old = "Test1", new = "Clone1")$add_data(x = x)$save(tmp)
  got <- unname(unlist(wb_to_df(tmp, "Clone1")))
  expect_equal(exp, got)

  # distinguish between "NA" and NA_character_
  x <- data.frame(x = c(NA, "NA"), stringsAsFactors = FALSE)
  wb$add_worksheet("Test2")$add_data(x = x)$save(tmp)

  exp <- c(NA_character_, "NA")
  got <- unname(unlist(wb_to_df(tmp, "Test2")))
  expect_equal(exp, got)

  wb$clone_worksheet(old = "Test2", new = "Clone2")$add_data(x = x)$save(tmp)
  got <- unname(unlist(wb_to_df(tmp, "Clone2")))
  expect_equal(exp, got)

})


test_that("writing NA, NaN and Inf (pt2)", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_workbook()

  x <- data.frame(x = c(NA, Inf, -Inf, NaN))
  wb$add_worksheet("Test1")$add_data(x = x, na.strings = NULL)$save(tmp)
  wb$add_worksheet("Test2")$add_data_table(x = x, na.strings = "N/A")$save(tmp)
  wb$add_worksheet("Test3")$add_data(x = x, na.strings = "N/A")$save(tmp)

  exp <- c(NA, 0L, 0L, 0L)
  got <- unname(unlist(attr(wb_to_df(tmp, "Test1", keep_attributes = TRUE), "tt")))
  expect_equal(exp, got)

  exp <- c("N/A", "#NUM!", "#NUM!", "#VALUE!")
  got <- unname(unlist(wb_to_df(tmp, "Test2", keep_attributes = TRUE)))
  expect_equal(exp, got)

  wb$clone_worksheet("Test1", "Clone1")$add_data(x = x, na.strings = NULL)$save(tmp)
  wb$clone_worksheet("Test3", "Clone3")$add_data(x = x, na.strings = "N/A")$save(tmp)

  exp <- c(NA, 0L, 0L, 0L)
  got <- unname(unlist(attr(wb_to_df(tmp, "Test1", keep_attributes = TRUE), "tt")))
  expect_equal(exp, got)

  exp <- c("N/A", "#NUM!", "#NUM!", "#VALUE!")
  got <- unname(unlist(wb_to_df(tmp, "Test2")))
  expect_equal(exp, got)

})


test_that("write cells without data", {

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  tmp_dir <- temp_dir()
  on.exit(unlink(tmp_dir, recursive = TRUE), add = TRUE)

  dat <- as.data.frame(matrix(NA, 2, 2))
  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = dat, start_row = 2, start_col = 2, na.strings = NULL, col_names = FALSE)

  wb$worksheets[[1]]$sheet_data$cc$c_t <- ""

  # # created an empty canvas that can be styled
  # wb$add_fill(dims = "B2:C3", color = wb_colour(hex = "FFFFFF00"))
  # wb$add_border(dims = "B2:C3")

  wb$save(temp)

  unzip(temp, exdir = tmp_dir)

  exp <- structure(
    list(
      key = c(32770.0, 32771.0, 49154.0, 49155.0),
      r = c("B2", "C2", "B3", "C3"),
      row_r = c("2", "2", "3", "3"),
      c_r = c("B", "C", "B", "C"),
      c_s = c("", "", "", ""),
      c_t = c("", "", "", ""),
      v = c("", "", "", ""),
      f = c("", "", "", ""),
      f_attr = c("", "", "", ""),
      is = c("", "", "", "")
    ),
    row.names = c(NA, 4L),
    class = "data.frame")
  got <- wb$worksheets[[1]]$sheet_data$cc
  expect_equal(exp, got)

  sheet <- paste0(tmp_dir, "/xl/worksheets/sheet1.xml")
  exp <- "<sheetData><row r=\"2\"/><row r=\"3\"/></sheetData>"
  got <- xml_node(sheet, "worksheet", "sheetData")
  expect_equal(exp, got)

})

test_that("write_xlsx with na.strings", {

  df <- data.frame(
    num = c(1, -99, 3, NA_real_),
    char = c("hello", "99", "3", NA_character_),
    stringsAsFactors = FALSE
  )

  test <- temp_xlsx()
  on.exit(unlink(test), add = TRUE)

  write_xlsx(df, file = test)

  exp <- df
  got <- read_xlsx(test)
  expect_equal(exp, got, ignore_attr = TRUE)

  write_xlsx(df, file = test, na.strings = "N/A")
  got <- read_xlsx(test, na.strings = "N/A")
  expect_equal(exp, got, ignore_attr = TRUE)

  exp$num[exp$num == -99] <- NA
  got <- read_xlsx(test, na.strings = "N/A", na.numbers = -99)
  expect_equal(exp, got, ignore_attr = TRUE)

  got <- read_xlsx(test, na = list(strings = "N/A", numbers = -99))
  expect_equal(exp, got, ignore_attr = TRUE)

  # shared string indices do not match
  df <- data.frame(id = c("north", "south"), num = c(0, 1), flag = c(FALSE, TRUE))
  wb_workbook()$add_worksheet()$add_data(x = df, inline_strings = FALSE)$save(test)
  exp <- df
  exp$num[1] <- NA
  exp$flag[1] <- NA
  got <- read_xlsx(test, na = list(numbers = 0))
  expect_equal(got, exp, ignore_attr = "row.names")

})

test_that("write & load file with chartsheet", {

  fl <- testfile_path("mtcars_chart.xlsx")
  wb <- wb_load(fl)

  wb$worksheets[[1]]$sheetPr <- xml_node_create(
    "sheetPr",
    xml_children = xml_node_create(
      "tabColor",
      xml_attributes = c(rgb = "FF00FF00")))

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  expect_silent(wb$save(temp))
  expect_silent(wb2 <- wb_load(temp))

})

test_that("escaping of inlinestrings works", {

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  wb <- wb_workbook()$
    add_worksheet("Test")$
    add_data(dims = "A1", x = "A & B")$
    save(temp)

  exp <- "A & B"
  got <- wb_to_df(wb, col_names = FALSE)$A
  expect_equal(exp, got)

  got <- wb_to_df(temp, col_names = FALSE)$A
  expect_equal(exp, got)

  wb2 <- wb_load(temp)
  got <- wb_to_df(wb2, col_names = FALSE)$A
  expect_equal(exp, got)

})

test_that("write_xlsx() works", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  write_xlsx(mtcars, tmp, sheet_name = "test")
  exp <- c(test = "test")
  got <- wb_load(tmp)$get_sheet_names()
  expect_equal(exp, got)

})

test_that("write_xlsx() freezing rows works", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- write_xlsx(list(mtcars, mtcars), tmp, first_row = TRUE, first_col = TRUE, tab_color = wb_color("green"))

  # tabColor
  exp <- c(
    "<sheetPr><tabColor rgb=\"FF00FF00\"/></sheetPr>",
    "<sheetPr><tabColor rgb=\"FF00FF00\"/></sheetPr>"
  )
  got <- c(
    wb$worksheets[[1]]$sheetPr,
    wb$worksheets[[2]]$sheetPr
  )
  expect_equal(exp, got)

  # firstCol/firstRow
  exp <- c(
    "<pane ySplit=\"1\" xSplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>",
    "<pane ySplit=\"1\" xSplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  )
  got <- c(
    wb$worksheets[[1]]$freezePane,
    wb$worksheets[[2]]$freezePane
  )
  expect_equal(exp, got)

  wb <- write_xlsx(list(mtcars, mtcars), tmp, first_active_row = 4, first_active_col = 3)

  # firstActiveCol/firstActiveRow
  exp <- c(
    "<pane ySplit=\"3\" xSplit=\"2\" topLeftCell=\"C4\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>",
    "<pane ySplit=\"3\" xSplit=\"2\" topLeftCell=\"C4\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  )
  got <- c(
    wb$worksheets[[1]]$freezePane,
    wb$worksheets[[2]]$freezePane
  )
  expect_equal(exp, got)

})

test_that("write_xlsx works with colour", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- write_xlsx(mtcars, tmp, tab_colour = "green")

  exp <- "<sheetPr><tabColor rgb=\"FF00FF00\"/></sheetPr>"
  got <- wb$worksheets[[1]]$sheetPr
  expect_equal(exp, got)

})

test_that("write_xlsx with base font settings", {
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  df <- data.frame(a = 1:5, b = letters[1:5])

  # Test with font size
  expect_silent(write_xlsx(df, tmp, font_size = 14))

  # Test with font color
  expect_silent(write_xlsx(df, tmp, font_color = wb_color(theme = "2")))

  # Test with font name
  expect_silent(write_xlsx(df, tmp, font_name = "Arial"))

  # Test with all font parameters
  expect_silent(write_xlsx(df, tmp,
    font_size = 12,
    font_color = wb_color(theme = "1"),
    font_name = "Calibri"
  ))

  # Load and verify font settings
  wb <- write_xlsx(df, tmp,
    font_size = 16,
    font_color = wb_color(auto = TRUE),
    font_name = "Times New Roman"
  )
  font <- wb_get_base_font(wb)
  expect_equal(font$size$val, "16")
  expect_equal(font$name$val, "Times New Roman")
  expect_equal(font$color$auto, "1")
})

test_that("glue is supported", {
  x <- structure("foo", class = c("glue", "character"))

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = x)

  expect_equal("foo", wb_to_df(wb, col_names = FALSE)$A)
})

test_that("table names work in write_xlsx", {
  wb <- write_xlsx(list(data = cars), as_table = TRUE, table_style = "TableStyleLight18", table_name = "tblcars")

  exp <- "tblcars"
  got <- wb$get_named_regions(tables = TRUE)$name
  expect_equal(exp, got)


  wb <- write_xlsx(list(cars = cars, mtcars = mtcars), as_table = TRUE, table_style = "TableStyleLight18", table_name = "tblcars")

  exp <- c("tblcars", "tblcars1")
  got <- wb$get_named_regions(tables = TRUE)$name
  expect_equal(exp, got)


  wb <- write_xlsx(list(cars = cars, mtcars = mtcars), as_table = TRUE, table_style = "TableStyleLight18", table_name = c("tblcars", "tblmtcars"))

  exp <- c("tblcars", "tblmtcars")
  got <- wb$get_named_regions(tables = TRUE)$name
  expect_equal(exp, got)
})

test_that("utilszip works with empty R_ZIPCMD", {
  skip_if(Sys.which("zip") == "", "zip not found")

  old_zip <- Sys.getenv("R_ZIPCMD", unset = NA)
  Sys.setenv(R_ZIPCMD = "")
  on.exit(if (is.na(old_zip)) Sys.unsetenv("R_ZIPCMD") else Sys.setenv(R_ZIPCMD = old_zip), add = TRUE)

  tmp <- temp_xlsx()
  write_xlsx(mtcars, tmp)

  expect_true(file.exists(tmp))
  expect_true(file.size(tmp) > 0)

  unlink(tmp)
})

test_that("file asserts", {

  files <- c("foo.xlsx", "bar.xlsx")

  expect_error(wb_load(files), "Multiple files provided.")

  expect_error(write_xlsx(list(mtcars, cars), file = files), "Multiple files provided.")

  expect_error(write_xlsx(cars, "foo/bar/baz.xlsx"), "Path to file does not exist.")

})

test_that("use_modification_date sets the time of the zip entries", {

  wb <- wb_workbook(datetime_created = as.POSIXct("2026-01-01 00:00:00", tz = "UTC"))$
    add_worksheet()$
    add_data(x = 1)$
    set_properties(datetime_modified = as.POSIXct("2026-02-03 04:05:06", tz = "UTC"))

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb$save(tmp, use_modification_date = TRUE)
  exp <- format(as.POSIXct("2026-02-03 04:05:06", tz = "UTC"), "%Y-%m-%d %H:%M", tz = "")
  got <- unique(format(utils::unzip(tmp, list = TRUE)$Date, "%Y-%m-%d %H:%M"))
  expect_equal(got, exp)

  wb$save(tmp)
  got <- unique(format(utils::unzip(tmp, list = TRUE)$Date, "%Y-%m-%d %H:%M"))
  expect_false(exp %in% got)

})

test_that("xlsx is deterministic when use_modification_date is TRUE", {
  skip_on_cran()

  tmp1 <- temp_xlsx()
  on.exit(unlink(tmp1), add = TRUE)
  tmp2 <- temp_xlsx()
  on.exit(unlink(tmp2), add = TRUE)

  wb <- wb_workbook(creator = "test", datetime_created = as.POSIXct("2026-01-01 00:00:00", tz = "UTC"))$
    add_worksheet()$
    add_data(x = 1)

  wb$save(tmp1, use_modification_date = TRUE)
  Sys.sleep(2)
  wb$save(tmp2, use_modification_date = TRUE)

  expect_equal(tools::md5sum(tmp1), tools::md5sum(tmp2), ignore_attr = TRUE)
})

test_that("long hyperlinks with digits work", {

  pgs_small <- data.frame(
    id = 245L,
    plot_label = "test",
    Protein.IDs = "A0A4P2L339;A0A8M6Z9J0",
    stringsAsFactors = FALSE
  )
  my_links <- 'https://www.uniprot.org/uniprot/?query=(accession:A0A4P2L339)+OR+(accession:A0A8M6Z9J0)'

  dims <- wb_dims(x = pgs_small, from_row = 1, cols = 2)

  wb <- wb_workbook()$
    add_worksheet()$
    add_data_table(x = pgs_small)$
    add_hyperlink(dims = dims, target = my_links)

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  expect_silent(wb$save(tmp))

  wb1 <- wb_load(tmp)
  got <- xml_attr(wb1$worksheets_rels[[1]][2], "Relationship")[[1]][["Target"]]
  expect_equal(got, my_links)

})

test_that("no relationship to a missing shared strings part is written", {
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_load(testfile_path("gh_issue_1419.xlsx"))
  expect_equal(length(wb$sharedStrings), 0L)
  wb$save(tmp)

  files <- unzip(tmp, list = TRUE)$Name
  expect_false("xl/sharedStrings.xml" %in% files)
  dir <- tempfile()
  on.exit(unlink(dir, recursive = TRUE), add = TRUE)
  unzip(tmp, files = "xl/_rels/workbook.xml.rels", exdir = dir)
  rels <- read_xml(file.path(dir, "xl/_rels/workbook.xml.rels"), pointer = FALSE)
  targets <- rbindlist(xml_attr(rels, "Relationships", "Relationship"))$Target
  expect_true("worksheets/sheet1.xml" %in% targets)
  expect_false("sharedStrings.xml" %in% targets)
})

test_that("tables stay on their sheet", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  # the tables are not created in the order of the sheets
  wb <- wb_workbook()$
    add_worksheet("A")$
    add_worksheet("B")$
    add_data_table(sheet = "B", x = data.frame(b = 1), table_name = "tbl_b")$
    add_data_table(sheet = "A", x = data.frame(a = 1), table_name = "tbl_a")$
    add_data_table(sheet = "B", dims = "D1", x = data.frame(c = 1), table_name = "tbl_c")

  for (i in 1:3) {
    wb$save(tmp)
    wb <- wb_load(tmp)
    expect_equal(wb$get_tables("A")$tab_name, "tbl_a")
    expect_equal(wb$get_tables("B")$tab_name, c("tbl_b", "tbl_c"))
  }

  # the number of the file differs from the id of the table
  wb <- wb_workbook()$add_worksheet("A")$add_data_table(x = data.frame(a = 1), table_name = "tbl_a")
  wb$worksheets_rels[[1]] <- sub("table1.xml", "table2.xml", wb$worksheets_rels[[1]], fixed = TRUE)
  wb$add_worksheet("B")$add_data_table(x = data.frame(b = 1), table_name = "tbl_b")
  wb$save(tmp)
  wb <- wb_load(tmp)
  expect_equal(wb$get_tables("A")$tab_name, "tbl_a")
  expect_equal(wb$get_tables("B")$tab_name, "tbl_b")

})

test_that("cloned tables do not replace other tables", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  # the number of the file is greater than the id of the table
  wb <- wb_workbook()$add_worksheet("A")$add_data_table(x = data.frame(a = 1), table_name = "tbl_a")
  wb$worksheets_rels[[1]] <- sub("table1.xml", "table2.xml", wb$worksheets_rels[[1]], fixed = TRUE)
  suppressWarnings(wb$clone_worksheet(old = "A", new = "B"))
  wb$save(tmp)
  got <- wb_load(tmp)
  expect_equal(got$get_tables("A")$tab_name, "tbl_a")
  expect_length(got$get_tables("B")$tab_name, 1)

  # clone more than one table into a workbook without tables
  from <- wb_workbook()$
    add_worksheet("A")$
    add_data_table(x = data.frame(a = 1), table_name = "tbl_a")$
    add_data_table(dims = "D1", x = data.frame(b = 1), table_name = "tbl_b")
  wb <- wb_workbook()
  suppressWarnings(wb$clone_worksheet(old = "A", new = "A", from = from))
  wb$save(tmp)
  expect_equal(wb_load(tmp)$tables$tab_ref, c("A1:A2", "D1:D2"))

})
