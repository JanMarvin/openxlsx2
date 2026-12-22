test_that("write_formula", {

  set.seed(123)
  df <- data.frame(C = sample(1:100, 10), D = sample(1:100, 10))

  # array formula for a single cell
  exp <- structure(
    list(key = 32773,
           r = "E2", row_r = "2", c_r = "E", c_s = "",
         c_t = "",
         v = "", f = "SUM(C2:C11*D2:D11)",
         f_attr = "t=\"array\" ref=\"E2\"",
         is = "", typ = "11"),
    row.names = 23L, class = "data.frame")

  # write data add array formula later
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb, "df")
  wb$add_data(x = df, start_col = "C")
  wb$add_formula(start_col = "E", start_row = 2,
               x = "SUM(C2:C11*D2:D11)",
               array = TRUE)

  cc <- wb$worksheets[[1]]$sheet_data$cc
  got <- cc[cc$row_r == "2" & cc$c_r == "E", ]
  expect_equal(exp[1:10], got[1:10])


  rownames(exp) <- 1L
  # write formula first add data later
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb, "df")
  wb$add_formula(start_col = "E", start_row = 2,
                 x = "SUM(C2:C11*D2:D11)",
                 array = TRUE)
  wb$add_data("df", df, start_col = "C")

  cc <- wb$worksheets[[1]]$sheet_data$cc
  got <- cc[cc$row_r == "2" & cc$c_r == "E", ]
  expect_equal(exp[1:9], got[1:9])

})

test_that("silent with numfmt option", {

  wb <- wb_workbook()
  wb$add_worksheet("S1")
  wb$add_worksheet("S2")

  wb$add_data_table("S1", x = iris)
  wb$add_data_table("S2",
                    x = mtcars, dims = "B3", row_names = TRUE,
                    table_style = "TableStyleLight9")

  # [1:4] to ignore factor
  expect_equal(iris[1:4], wb_to_df(wb, "S1")[1:4], ignore_attr = TRUE)
  expect_equal(iris[1:4], wb_to_df(wb, "S1")[1:4], ignore_attr = TRUE)

  # handle rownames
  got <- wb_to_df(wb, "S2", row_names = TRUE)
  attr(got, "tt") <- NULL
  attr(got, "types") <- NULL
  expect_equal(got, mtcars)
  expect_equal(rownames(got), rownames(mtcars))

})

test_that("test options", {

  ops <- options()
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb_workbook()$add_worksheet("Sheet 1")$add_data("Sheet 1", cars)
  ops2 <- options()

  # adding data to the worksheet should not alter the global options
  expect_equal(ops, ops2)

})

test_that("missing x is caught early [#246]", {
  expect_error(
    wb_workbook()$add_data(mtcars),
    "`x` is missing"
  )
  expect_error(
    wb_workbook()$add_data_table(mtcars),
    "`x` is missing"
  )
})

test_that("missing sheet is caught early (#942)", {
  expect_error(
    wb_workbook()$add_data(x = mtcars),
    "no worksheet"
  )
  expect_error(
    wb_workbook()$add_data_table(x = mtcars),
    "no worksheet"
  )
})

test_that("update_cells", {

  ## exactly the same
  data <- mtcars
  wb <- wb_workbook()$add_worksheet()$add_data(x = data)
  cc1 <- wb$worksheets[[1]]$sheet_data$cc

  wb$add_data(x = data)
  cc2 <- wb$worksheets[[1]]$sheet_data$cc

  expect_equal(cc1, cc2)

  ## write na.strings
  data <- matrix(NA, 2, 2)
  wb <- wb_workbook()$add_worksheet()$add_data(x = data)$add_data(x = data, na.strings = "N/A")

  exp <- c("<is><t>V1</t></is>", "<is><t>V2</t></is>", "<is><t>N/A</t></is>")
  got <- unique(wb$worksheets[[1]]$sheet_data$cc$is)
  expect_equal(exp, got)


  set.seed(123)
  df <- data.frame(C = sample(1:100, 10), D = sample(1:100, 10))

  wb <- wb_workbook()$
    add_worksheet("df")$
    add_data(x = df, start_col = "C")
  wb$add_formula("df", start_col = "E", start_row = 2,
                x = "SUM(C2:C11*D2:D11)",
                array = TRUE)
  wb$add_formula("df", x = "C3 + D3", start_col = "E", start_row = 3)
  x <- c(google = "https://www.google.com")
  class(x) <- "hyperlink"
  wb$add_data(sheet = "df", x = x, start_col = "E", start_row = 4)


  exp <- structure(
    list(c_t = c("", "str", "str"),
         f = c("SUM(C2:C11*D2:D11)", "C3 + D3", "=HYPERLINK(\"https://www.google.com\", \"google\")"),
         f_attr = c("t=\"array\" ref=\"E2\"", "", "")),
    row.names = c("23", "110", "111"), class = "data.frame")
  got <- wb$worksheets[[1]]$sheet_data$cc[c(5, 8, 11), c("c_t", "f", "f_attr")]
  expect_equal(exp, got)

  ### write logical
  xlsxFile <- testfile_path("readTest.xlsx")
  wb1 <- wb_load(xlsxFile)

  data <- head(wb_to_df(wb1, sheet = 3))
  wb <- wb_workbook()$add_worksheet()$add_data(x = data)$add_data(x = data)

  exp <- c("inlineStr", "", "b", "e")
  got <- unique(wb$worksheets[[1]]$sheet_data$cc$c_t)
  expect_equal(exp, got)

})

test_that("write dims", {

  # create a workbook
  wb <- wb_workbook()$
    add_worksheet()$add_data(dims = "B2:C3", x = matrix(1:4, 2, 2), col_names = FALSE)$
    add_worksheet()$add_data_table(dims = "B:C", x = as.data.frame(matrix(1:4, 2, 2)))$
    add_worksheet()$add_formula(dims = "B3", x = "42")

  s1 <- wb_to_df(wb, 1, col_names = FALSE)
  s2 <- wb_to_df(wb, 2, col_names = FALSE)
  s3 <- wb_to_df(wb, 3, col_names = FALSE)

  expect_equal(rownames(s1), c("2", "3"))
  expect_equal(rownames(s2), c("1", "2", "3"))
  expect_equal(rownames(s3), c("3"))

  expect_equal(colnames(s1), c("B", "C"))
  expect_equal(colnames(s2), c("B", "C"))
  expect_equal(colnames(s3), c("B"))

})

test_that("update cell(s)", {

  xlsxFile <- testfile_path("update_test.xlsx")
  wb <- wb_load(xlsxFile)

  # update Cells D4:D6 with 1:3
  wb <- wb_add_data(x = c(1:3),
                    wb = wb, sheet = "Sheet1", dims = "D4:D6")

  # update Cells B3:D3 (names())
  wb <- wb_add_data(x = c("x", "y", "z"),
                    wb = wb, sheet = "Sheet1", dims = "B3:D3")

  # update D4 again (single value this time)
  wb <- wb_add_data(x = 7,
                    wb = wb, sheet = "Sheet1", dims = "D4")

  # add new column on the left of the existing workbook
  wb <- wb_add_data(x = 7,
                    wb = wb, sheet = "Sheet1", dims = "A4")

  # add new row on the end of the existing workbook
  wb <- wb_add_data(x = 7,
                    wb = wb, sheet = "Sheet1", dims = "A9")

  exp <- structure(
    list(c(7, NA, NA, NA, NA, 7),
         c(NA, NA, TRUE, FALSE, TRUE, NA),
         c(2, NA, 2.5, NA, NA, NA),
         c(7, 2, 3, NA, 5, NA)),
    names = c(NA, "x", "y", "z"),
    row.names = 4:9,
    class = "data.frame")

  got <- wb_to_df(wb)
  expect_equal(exp, got, ignore_attr = TRUE)

  ####
  wb <- wb_workbook()$
    add_worksheet()$
    add_fill(dims = "B2:G8", color = wb_colour("yellow"))$
    add_data(dims = "C3", x = Sys.Date())$
    add_data(dims = "E4", x = Sys.Date(), remove_cell_style = TRUE)
  exp <- structure(list(key = c(32770, 32771, 32772, 32773, 32774, 32775),
                        r = c("B2", "C2", "D2", "E2", "F2", "G2"),
                        row_r = c("2", "2", "2", "2", "2", "2"),
                        c_r = c("B", "C", "D", "E", "F", "G"),
                        c_s = c("1", "1", "1", "1", "1", "1"),
                        c_t = c("", "", "", "", "", ""),
                        v = c("", "", "", "", "", ""),
                        f = c("", "", "", "", "", ""),
                        f_attr = c("", "", "", "", "", ""),
                        is = c("", "", "", "", "", "")),
                   row.names = 1:6,
                   class = "data.frame")
  got <- head(wb$worksheets[[1]]$sheet_data$cc)
  expect_equal(exp, got)

})

test_that("write_rownames", {
  wb <- wb_workbook()$
    add_worksheet()$add_data(x = mtcars, row_names = TRUE)$
    add_worksheet()$add_data_table(x = mtcars, row_names = TRUE)

  exp <- structure(
    list(A = c(NA, "Mazda RX4"), B = c("mpg", "21")),
    row.names = 1:2,
    class = "data.frame",
    tt = structure(
      list(A = c(NA, 0L), B = c(0L, 1L)),
      row.names = 1:2,
      class = "data.frame"),
    types = c(A = 0, B = 0)
  )
  got <- wb_to_df(wb, 1, dims = "A1:B2", col_names = FALSE, keep_attributes = TRUE)
  expect_equal(exp, got)

  exp <- structure(
    list(A = c("_rowNames_", "Mazda RX4"), B = c("mpg", "21")),
    row.names = 1:2,
    class = "data.frame",
    tt = structure(
      list(A = c(0L, 0L), B = c(0L, 1L)),
      row.names = 1:2,
      class = "data.frame"),
    types = c(A = 0, B = 0)
  )
  got <- wb_to_df(wb, 2, dims = "A1:B2", col_names = FALSE, keep_attributes = TRUE)
  expect_equal(exp, got)

})

test_that("NA works as expected", {

  wb <- wb_workbook()$
    add_worksheet("Sheet1")$
    add_data(
      dims = "A1",
      x = NA,
      na.strings = NULL
    )$
    add_data(
      dims = "A2",
      x = NA_character_,
      na.strings = NULL
    )

  exp <- c(NA_real_, NA_real_)
  got <- wb_to_df(wb, col_names = FALSE)$A
  expect_equal(exp, got)

})

test_that("writeData() forces evaluation of x (#264)", {

  x <- format(123.4)
  df <- data.frame(d = format(123.4), stringsAsFactors = FALSE)
  df2 <- data.frame(e = x, stringsAsFactors = FALSE)

  wb <- wb_workbook()
  wb$add_worksheet("sheet")
  wb$add_data(start_col = 1, x = data.frame(a = format(123.4), stringsAsFactors = FALSE))
  wb$add_data(start_col = 2, x = data.frame(b = as.character(123.4), stringsAsFactors = FALSE))
  wb$add_data(start_col = 3, x = data.frame(c = "123.4", stringsAsFactors = FALSE))
  wb$add_data(start_col = 4, x = df)
  wb$add_data(start_col = 5, x = df2)

  exp <- c(
    "<is><t>a</t></is>", "<is><t>b</t></is>", "<is><t>c</t></is>",
    "<is><t>d</t></is>", "<is><t>e</t></is>", "<is><t>123.4</t></is>"
  )
  got <- unique(wb$worksheets[[1]]$sheet_data$cc$is)
  expect_equal(exp, got)

})

test_that("write character numerics with a correct cell style", {

  ## current default
  op <- options("openxlsx2.string_nums" = NULL)
  on.exit(options(op), add = TRUE)

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = c("One", "2", "Three", "1.7976931348623157E+309", "2.5"))

  got <- wb$styles_mgr$styles$cellXfs[2]
  expect_equal(got, NA_character_)

  ## string numerics correctly flagged
  options("openxlsx2.string_nums" = 1)

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = c("One", "2", "Three", "1.7976931348623157E+309", "2.5"))$
    add_worksheet()$
    add_data(dims = "A1", x = "1992")$
    add_data(dims = "A2", x = 1992)$
    add_data(dims = "A3", x = "1992.a")$
    add_worksheet()$
    add_data(dims = "A1", x = 1e5)$
    add_data(dims = "A2", x = "1e5")$
    add_data(dims = "A3", x = 1e+05)$
    add_data(dims = "A4", x = "1e+05")

  exp <- "<xf applyNumberFormat=\"1\" borderId=\"0\" fillId=\"0\" fontId=\"0\" numFmtId=\"49\" quotePrefix=\"1\" xfId=\"0\"/>"
  got <- wb$styles_mgr$styles$cellXfs[2]
  expect_equal(exp, got)

  ## write string numerics as numerics (on the fly conversion)
  options("openxlsx2.string_nums" = 2)

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = c("One", "2", "Three", "1.7976931348623157E+309", "2.5"))

  got <- wb$styles_mgr$styles$cellXfs[2]
  expect_equal(got, NA_character_)

})

test_that("writing as shared string works", {

  df <- data.frame(
    x = letters,
    y = letters,
    stringsAsFactors = FALSE
  )

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = letters, dims = "A1", inline_strings = FALSE)$
    add_data(x = letters, dims = "B1", inline_strings = FALSE)$
    add_worksheet()$
    add_data(x = letters, dims = "A1", inline_strings = TRUE)$
    add_data(x = letters, dims = "B1", inline_strings = TRUE)$
    add_worksheet()$
    add_data_table(x = df, inline_strings = FALSE)$
    add_worksheet()$
    add_data_table(x = df, inline_strings = TRUE)

  expect_equal(letters, wb_to_df(wb, col_names = FALSE)$A)
  expect_equal(wb_to_df(wb, 1), wb_to_df(wb, 2))
  expect_equal(df, wb_to_df(wb, 3), ignore_attr = TRUE)
  expect_equal(wb_to_df(wb, 3), wb_to_df(wb, 4))

  expect_true(all(wb$worksheets[[1]]$sheet_data$cc$c_t == "s"))
  expect_true(all(wb$worksheets[[2]]$sheet_data$cc$c_t == "inlineStr"))

  # test missing cases in characters
  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = c("a", NA, "b", "NA"), dims = "A1", inline_strings = FALSE)$
    add_worksheet()$
    add_data(x = c("a", NA, "b", "NA"), dims = "A1", inline_strings = FALSE, na.strings = "N/A")$
    add_worksheet()$
    add_data(x = c("a", NA, "b", "NA"), dims = "A1", inline_strings = FALSE, na.strings = NULL)

  exp <- structure(
    list(c_t = "e", v = "#N/A"),
    row.names = 2L,
    class = "data.frame"
  )
  got <- wb$worksheets[[1]]$sheet_data$cc[2, c("c_t", "v")]
  expect_equal(exp, got)

  exp <- structure(
    list(c_t = "s", v = "3"),
    row.names = 2L,
    class = "data.frame"
  )
  got <- wb$worksheets[[2]]$sheet_data$cc[2, c("c_t", "v")]
  expect_equal(exp, got)

  exp <- structure(
    list(c_t = "", v = ""),
    row.names = 2L,
    class = "data.frame"
  )
  got <- wb$worksheets[[3]]$sheet_data$cc[2, c("c_t", "v")]
  expect_equal(exp, got)

  # test missing cases in numerics
  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = c(1L, NA, NaN, Inf), dims = "A1", inline_strings = FALSE)$
    add_worksheet()$
    add_data(x = c(1L, NA, NaN, Inf), dims = "A1", inline_strings = FALSE, na.strings = "N/A")$
    add_worksheet()$
    add_data(x = c(1L, NA, NaN, Inf), dims = "A1", inline_strings = FALSE, na.strings = NULL)

  expect_equal(wb_to_df(wb, 1), wb_to_df(wb, 3))
  expect_equal(wb_to_df(wb, 2)[1, 1], "N/A")

})

test_that("writing pivot tables works", {

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = mtcars)

  df <- wb_data(wb)

  wb$add_pivot_table(df, dims = "A3", filter = "am", rows = "cyl", cols = "gear", data = "hp")
  wb$add_pivot_table(df, dims = "A10", sheet = 2, rows = "cyl", cols = "gear", data = c("disp", "hp"), fun = "count")
  wb$add_pivot_table(df, dims = "A20", sheet = 2, rows = "cyl", cols = "gear", data = c("disp", "hp"), fun = "average")
  wb$add_pivot_table(df, dims = "A30", sheet = 2, rows = "cyl", cols = "gear", data = c("disp", "hp"), fun = c("sum", "average"))

  expect_equal(length(wb$pivotTables), 4L)

})

test_that("writing pivot with escaped characters works", {

  example_df <- data.frame(
    location = c("London", "NYC", "NYC", "Berlin", "Madrid", "London", "Austin & Dallas"),
    amount = c(7, 5, 3, 2.5, 6, 1, 17)
  )

  wb <- wb_workbook()$add_worksheet()$add_data(x = example_df)
  df <- wb_data(wb)
  wb$add_pivot_table(df, dims = "A3", rows = "location", data = "amount")

  cf <- xml_node(wb$pivotDefinitions, "pivotCacheDefinition", "cacheFields", "cacheField")[1]

  exp <- "<s v=\"Austin &amp; Dallas\"/>"
  got <- xml_node(cf, "cacheField", "sharedItems", "s")[5]
  expect_equal(exp, got)

})

test_that("writing slicers works", {

  wb <- wb_workbook()$
    ### Sheet 1
    add_worksheet()$
    add_data(x = mtcars)

  df <- wb_data(wb, sheet = 1)

  varname <- c("vs", "drat")

  ### Sheet 2
  wb$
    # first pivot
    add_pivot_table(
      df, dims = "A3", slicer = varname, rows = "cyl", cols = "gear", data = "disp",
      pivot_table = "mtcars"
    )$
    add_slicer(x = df, sheet = current_sheet(), slicer = "vs", pivot_table = "mtcars")$
    add_slicer(x = df, dims = "B18:D24", sheet = current_sheet(), slicer = "drat", pivot_table = "mtcars",
               params = list(column_count = 5))$
    # second pivot
    add_pivot_table(
      df, dims = "G3", sheet = current_sheet(), slicer = varname, rows = "gear", cols = "carb", data = "mpg",
      pivot_table = "mtcars2"
    )$
    add_slicer(x = df, dims = "G12:I16", slicer = "vs", pivot_table = "mtcars2",
               params = list(sort_order = "descending", caption = "Wow!"))

  ### Sheet 3
  wb$
    add_pivot_table(
      df, dims = "A3", slicer = varname, rows = "gear", cols = "carb", data = "mpg",
      pivot_table = "mtcars3"
    )$
    add_slicer(x = df, dims = "A12:D16", slicer = "vs", pivot_table = "mtcars3")

  # test a few conditions
  expect_length(wb$slicers, 2L)
  expect_length(wb$slicerCaches, 4L)
  expect_equal(xml_node_name(wb$workbook$extLst, "extLst", "ext"), "x14:slicerCaches")
  expect_equal(wb$worksheets[[2]]$relships$slicer, 1L)
  expect_equal(wb$worksheets[[3]]$relships$slicer, 2L)
  expect_equal(grep("slicer2.xml", wb$Content_Types), 25L)

  ## test error
  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = mtcars)

  df <- wb_data(wb, sheet = 1)

  varname <- c("vs", "drat")

  wb$
    # first pivot
    add_pivot_table(
      df, dims = "A3", rows = "cyl", cols = "gear", data = "disp",
      params = list(name = "mtcars")
    )

  expect_error(
    wb$add_slicer(x = df, sheet = current_sheet(), slicer = "vs", pivot_table = "mtcars"),
    "slicer was not initialized in pivot table!"
  )

})

test_that("writing slicers works", {

  dat <- data.frame(
    date = seq(from = as.Date("2024-01-01"), length.out = 26, by = "month"),
    amnt = sample(seq(100:150), 26, replace = TRUE),
    lttr = letters[1:2]
  )

  wb <- wb_workbook()$add_worksheet()$add_data(x = dat)
  df <- wb_data(wb)
  wb$add_pivot_table(x = df, cols = "lttr", data = "amnt", timeline = "date", pivot_table = "pivot1")
  wb$add_timeline(x = df, timeline = "date", pivot_table = "pivot1")

  expect_equal("x15:timelineCacheRefs", xml_node_name(wb$workbook$extLst, "extLst", "ext"))
  expect_equal("timelines", xml_node_name(wb$timelines))
  expect_equal("timelineCacheDefinition", xml_node_name(wb$timelineCaches))
  expect_match(wb$worksheets[[2]]$extLst, "x15:timelineRefs")

  wb$add_slicer(df, slicer = "lttr", pivot_table = "pivot1")

  expect_equal(c("x15:timelineCacheRefs", "x14:slicerCaches"), xml_node_name(wb$workbook$extLst, "extLst", "ext"))
  expect_equal(c("x15:timelineRefs", "x14:slicerList"), xml_node_name(wb$worksheets[[2]]$extLst, "ext"))

  # and the other way around it works too
  wb <- wb_workbook()$add_worksheet()$add_data(x = dat)
  df <- wb_data(wb)
  wb$add_pivot_table(x = df, cols = "lttr", data = "amnt", timeline = "date", pivot_table = "pivot1")
  wb$add_slicer(df, slicer = "lttr", pivot_table = "pivot1")
  wb$add_timeline(x = df, timeline = "date", pivot_table = "pivot1")

  expect_equal(c("x14:slicerCaches", "x15:timelineCacheRefs"), xml_node_name(wb$workbook$extLst, "extLst", "ext"))
  expect_equal(c("x14:slicerList", "x15:timelineRefs"), xml_node_name(wb$worksheets[[2]]$extLst, "ext"))

})


test_that("removing slicers works", {

  ### prepare data
  df <- data.frame(
    AirPassengers = c(AirPassengers),
    time = seq(from = as.Date("1949-01-01"), to = as.Date("1960-12-01"), by = "month"),
    letters = letters[1:4]
  )

  ### create workbook
  wb <- wb_workbook()$
    add_worksheet("pivot")$
    add_worksheet("pivot2")$
    add_worksheet("data")$
    add_data(x = df)

  ### get pivot table data source
  df <- wb_data(wb, sheet = "data")

  ### first sheet
  # create pivot table
  wb$add_pivot_table(
    df,
    sheet = "pivot",
    rows = "time",
    cols = "letters",
    data = "AirPassengers",
    pivot_table = "airpassengers",
    params = list(
      compact = FALSE, outline = FALSE, compact_data = FALSE,
      row_grand_totals = FALSE, col_grand_totals = FALSE)
  )

  # add slicer
  wb$add_slicer(
    df,
    dims = "E1:I7",
    sheet = "pivot",
    slicer = "letters",
    pivot_table = "airpassengers",
    params = list(choose = c(letters = 'x %in% c("a", "b")'))
  )

  wb$add_slicer(
    df,
    dims = "E8:I15",
    sheet = "pivot",
    slicer = "time",
    pivot_table = "airpassengers"
  )

  ### second sheet
  # create pivot table
  wb$add_pivot_table(
    df,
    sheet = "pivot2",
    rows = "time",
    cols = "letters",
    data = "AirPassengers",
    pivot_table = "airpassengers2",
    params = list(
      compact = FALSE, outline = FALSE, compact_data = FALSE,
      row_grand_totals = FALSE, col_grand_totals = FALSE)
  )

  # add slicer
  wb$add_slicer(
    df,
    dims = "E1:I7",
    sheet = "pivot2",
    slicer = "letters",
    pivot_table = "airpassengers2",
    params = list(choose = c(letters = 'x %in% c("a", "b")'))
  )

  wb$add_slicer(
    df,
    dims = "E8:I15",
    sheet = "pivot2",
    slicer = "time",
    pivot_table = "airpassengers2"
  )

  ### remove slicer
  wb$remove_slicer(sheet = "pivot")

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  expect_silent(wb$save(temp)) # no warning, all files written as expected

})

test_that("removing timelines works", {

  ### prepare data
  df <- data.frame(
    AirPassengers = c(AirPassengers),
    time = seq(from = as.Date("1949-01-01"), to = as.Date("1960-12-01"), by = "month"),
    letters = letters[1:4]
  )

  ### create workbook
  wb <- wb_workbook()$
    add_worksheet("pivot")$
    add_worksheet("pivot2")$
    add_worksheet("data")$
    add_data(x = df)

  ### get pivot table data source
  df <- wb_data(wb, sheet = "data")

  ### first sheet
  # create pivot table
  wb$add_pivot_table(
    df,
    sheet = "pivot",
    rows = "time",
    cols = "letters",
    data = "AirPassengers",
    pivot_table = "airpassengers",
    params = list(
      compact = FALSE, outline = FALSE, compact_data = FALSE,
      row_grand_totals = FALSE, col_grand_totals = FALSE)
  )

  # add slicer
  wb$add_slicer(
    df,
    dims = "E1:I7",
    sheet = "pivot",
    slicer = "letters",
    pivot_table = "airpassengers"
  )

  # add timeline
  wb$add_timeline(
    df,
    dims = "E9:I14",
    sheet = "pivot",
    timeline = "time",
    pivot_table = "airpassengers"
  )

  ### second sheet
  # create pivot table
  wb$add_pivot_table(
    df,
    sheet = "pivot2",
    rows = "time",
    cols = "letters",
    data = "AirPassengers",
    pivot_table = "airpassengers2",
    params = list(
      compact = FALSE, outline = FALSE, compact_data = FALSE,
      row_grand_totals = FALSE, col_grand_totals = FALSE)
  )

  # add slicer
  wb$add_slicer(
    df,
    dims = "E1:I7",
    sheet = "pivot2",
    slicer = "letters",
    pivot_table = "airpassengers2",
    params = list(choose = c(letters = 'x %in% c("a", "b")'))
  )

  # add timeline
  wb$add_timeline(
    df,
    dims = "E9:I14",
    sheet = "pivot2",
    timeline = "time",
    pivot_table = "airpassengers2"
  )

  ### remove slicer
  wb$remove_timeline(sheet = "pivot")

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  expect_silent(wb$save(temp)) # no warning, all files written as expected

})

test_that("slicer extension 'hide_no_data_items' works", {

  dat <- data.frame(
    var = c("x", "y", "y", "z", "z", "x"),
    speed = c(4, 4, 7, 7, 8, 9),
    dis = c(2, 10, 4, 22, 16, 10),
    slicervar1 = c("option1", "option1", "option1", "option2", "option2", "option2"),
    slicervar2 = c("choice1", "choice1", "choice2", "choice3", "choice3", "choice1")
  )

  wb <- wb_workbook()$
    add_worksheet("pivot")$
    add_worksheet("dat")$add_data(x = dat)

  df <- wb_data(wb)

  wb$
    add_pivot_table(df, sheet = "pivot", dims = "A3", slicer = c("slicervar1", "slicervar2"), rows = c("var"), data = "speed", params = list(name = "pivot_1"))$
    add_slicer(x = df, sheet = "pivot", dims = "D3:E9", slicer = "slicervar1", pivot_table = "pivot_1", params = list(hide_no_data_items = TRUE))$
    add_slicer(x = df, sheet = "pivot", dims = "F3:G9", slicer = "slicervar2", pivot_table = "pivot_1")

  expect_true(grepl("x15:slicerCacheHideItemsWithNoData", wb$slicerCaches[[1]]))
  expect_true(!grepl("x15:slicerCacheHideItemsWithNoData", wb$slicerCaches[[2]]))

})

test_that("writing na.strings = NULL works", {

  # write na.strings = na_strings()
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  write_xlsx(matrix(NA, 2, 2), tmp)
  wb <- wb_load(tmp)

  exp <- "#N/A"
  got <- unique(wb$worksheets[[1]]$sheet_data$cc$v[3:6])
  expect_equal(exp, got)

  # write na.strings = ""
  write_xlsx(matrix(NA, 2, 2), tmp, na.strings = "")
  wb <- wb_load(tmp)

  exp <- "<is><t/></is>"
  got <- unique(wb$worksheets[[1]]$sheet_data$cc$is[3:6])
  expect_equal(exp, got)

  # write na.strings = NULL
  write_xlsx(matrix(NA, 2, 2), tmp, na.strings = NULL)
  wb <- wb_load(tmp)

  exp <- NA_character_
  got <- unique(wb$worksheets[[1]]$sheet_data$cc$v[3:6])
  expect_equal(exp, got)

  got <- unique(wb$worksheets[[1]]$sheet_data$cc$is[3:6])
  expect_equal(exp, got)


  wb <- write_xlsx(matrix(NA, 2, 2), na = "N/A")
  expect_equal(unique(unlist(wb$to_df())), "N/A")

})

# write third party data.frame classes
test_that("write data.table class", {

  dt <- structure(
    list(
      a_number = c(1234, 4321),
      a_string = c("hello", "world"),
      a_date = structure(c(19358, 19448), class = "Date"),
      a_boolean = c(FALSE, TRUE)
    ),
    class = c("data.table", "data.frame"),
    row.names = c(NA, -2L)
  )

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  expect_silent(write_xlsx(dt, tmp))
  expect_equal(dt, read_xlsx(tmp), ignore_attr = TRUE)

})

test_that("write tibble class", {

  tbl <- structure(
    list(
      a_number = c(1234, 4321),
      a_string = c("hello", "world"),
      a_date = structure(c(19358, 19448), class = "Date"),
      a_boolean = c(FALSE, TRUE)
    ),
    class = c("tbl_df", "tbl", "data.frame"),
    row.names = c(NA, -2L)
  )

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  expect_silent(write_xlsx(tbl, tmp))
  expect_equal(tbl, read_xlsx(tmp), ignore_attr = TRUE)

})


test_that("writing labeled variables works", {

  x <- c(1, 2, 1, -99, -97)
  attr(x, "labels") <- c("N/A" = -97, "NaN" = -98, "NA" = -99)

  exp <- c("1", "2", "1", "NA", "N/A")
  got <- to_string(x)

  wb <- wb_workbook()$add_worksheet()$add_data(x = x)

  exp <- c("1", "2", "1",
           "<is><t>x</t></is>", "<is><t>NA</t></is>", "<is><t>N/A</t></is>")
  cc <- wb$worksheets[[1]]$sheet_data$cc[c("v", "is")]
  cc[cc$v == "", "v"] <- NA
  cc[cc$is == "", "is"] <- NA
  got <- unlist(cc[!is.na(cc)])
  expect_equal(exp, got)

  x <- factor(x = c("M", "F"), levels = c("M", "F"), labels = c(1L, 2L))
  exp <- c("1", "2")
  got <- to_string(x)
  expect_equal(exp, got)

  wb <- wb_workbook()$add_worksheet()$add_data(x = x)
  exp <- c(1, 2)
  got <- wb_to_df(wb, col_names = FALSE)$A
  expect_equal(exp, got)

})

test_that("partial labels work", {
  vec <- sample(c(0, 1, 2), size = 10, replace = TRUE)

  df <- data.frame(
    var1 = vec,
    var2 = vec,
    var3 = vec,
    var4 = vec,
    var5 = vec,
    var6 = vec,
    var7 = ifelse(vec == 0, "No", ifelse(vec == 1, "Yes", "Maybe"))
  )

  attr(df$var1, "labels") <- c(No = 0, Yes = 1, Maybe = 2)       # ordered labels
  attr(df$var2, "labels") <- c(Yes = 1, Maybe = 2, No = 0)       # unordered labels
  attr(df$var3, "labels") <- c(Yes = 1, Maybe = 2)               # partial labels
  attr(df$var4, "labels") <- c(No = 0, Maybe = 2)                # partial labels
  attr(df$var5, "labels") <- c(Undecided = -1)                   # unmatched label

  df$var6 <- factor(df$var6, levels = c(1, 0, 2), labels = c("Yes", "No", "Maybe"))


  got <- write_xlsx(x = df)$to_df()
  expect_equal(got$var1, got$var7)
  expect_equal(got$var2, got$var7)
  expect_equal(which(got$var3 != "0"), which(got$var7 != "No"))
  expect_equal(which(got$var3 == "0"), which(got$var7 == "No"))

  expect_equal(which(got$var4 != "1"), which(got$var7 != "Yes"))
  expect_equal(which(got$var4 == "1"), which(got$var7 == "Yes"))

  expect_equal(which(got$var5 == "0"), which(got$var7 == "No"))
  expect_equal(which(got$var5 == "1"), which(got$var7 == "Yes"))
  expect_equal(which(got$var5 == "2"), which(got$var7 == "Maybe"))

  expect_equal(got$var6, got$var7)

})

test_that("writing NULL works silently", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  x <- NULL

  expect_silent(write_xlsx(x, tmp))

  expect_silent(wb_workbook()$add_worksheet()$add_data(x = x))

  wb <- wb_workbook()$add_worksheet()
  wb2 <- wb_add_data(wb, x = x)
  expect_equal(wb, wb2)

})

test_that("dimension limits work", {

  max_c <- 16384
  max_r <- 1048576

  dims <- paste0(int2col(max_c), max_r)
  expect_silent(
    wb <- wb_workbook()$add_worksheet()$add_data(x = 1, dims = dims)
  )

  dims <- paste0(int2col(max_c), max_r + 1L)
  expect_error(
    wb_workbook()$add_worksheet()$add_data(x = 1, dims = dims),
    "Row exceeds valid range"
  )

  dims <- paste0("XFE", max_r)
  expect_error(
    wb_workbook()$add_worksheet()$add_data(x = 1, dims = dims),
    "Column exceeds valid range"
  )

  dims <- paste0("XFD", 0)
  expect_error(
    wb_workbook()$add_worksheet()$add_data(x = 1, dims = dims),
    "Row exceeds valid range"
  )

})

test_that("numfmt option works", {

  op <- options("openxlsx2.numFmt" = "$ #.0")
  on.exit(options(op), add = TRUE)

  wb <- wb_workbook()$add_worksheet()$add_data(x = 1:10)

  exp <- "<numFmt numFmtId=\"165\" formatCode=\"$ #.0\"/>"
  got <- wb$styles_mgr$styles$numFmts
  expect_equal(exp, got)

})

test_that("comma option works", {

  op <- options("openxlsx2.commaFormat" = "#.0")
  on.exit(options(op), add = TRUE)

  dat <- data.frame(x = seq(0, 10, length.out = 10))
  class(dat$x) <- c("comma", class(dat$x))

  wb <- wb_workbook()$add_worksheet()$add_data(x = dat)

  exp <- "<numFmt numFmtId=\"165\" formatCode=\"#.0\"/>"
  got <- wb$styles_mgr$styles$numFmts
  expect_equal(exp, got)

})

test_that("filter works with wb_add_data()", {

  wb <- wb_workbook()$
    add_worksheet()$add_data(x = mtcars, with_filter = TRUE)$
    add_worksheet()$add_data(x = mtcars, with_filter = TRUE)$
    add_data(x = cars, with_filter = TRUE)

  exp <- "<autoFilter ref=\"A1:K33\"/>"
  got <- wb$worksheets[[1]]$autoFilter
  expect_equal(exp, got)

  exp <- c(
    "<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"0\" hidden=\"1\">'Sheet 1'!$A$1:$K$33</definedName>",
    "<definedName name=\"_xlnm._FilterDatabase\" localSheetId=\"1\" hidden=\"1\">'Sheet 2'!$A$1:$B$51</definedName>"
  )
  got <- wb$workbook$definedNames
  expect_equal(exp, got)

})

test_that("writing total row works", {

  # default row sums
  wb <- wb_workbook()$add_worksheet()$add_data_table(x = mtcars, total_row = TRUE)

  exp <- data.frame(
    A = "SUBTOTAL(109,Table1[mpg])", B = "SUBTOTAL(109,Table1[cyl])",
    C = "SUBTOTAL(109,Table1[disp])", D = "SUBTOTAL(109,Table1[hp])",
    E = "SUBTOTAL(109,Table1[drat])", F = "SUBTOTAL(109,Table1[wt])",
    G = "SUBTOTAL(109,Table1[qsec])", H = "SUBTOTAL(109,Table1[vs])",
    I = "SUBTOTAL(109,Table1[am])", J = "SUBTOTAL(109,Table1[gear])",
    K = "SUBTOTAL(109,Table1[carb])",
    stringsAsFactors = FALSE
  )
  got <- wb_to_df(wb, dims = wb_dims(rows = 34, cols = "A:K"),
                  show_formula = TRUE, col_names = FALSE)
  expect_equal(exp, got, ignore_attr = TRUE)

  # empty total row
  wb <- wb_workbook()$add_worksheet()$add_data_table(x = mtcars, total_row = c("none"))

  exp <- data.frame(
    A = NA_real_, B = NA_real_, C = NA_real_, D = NA_real_,
    E = NA_real_, F = NA_real_, G = NA_real_, H = NA_real_, I = NA_real_,
    J = NA_real_, K = NA_real_,
    stringsAsFactors = FALSE
  )
  got <- wb_to_df(wb, dims = wb_dims(rows = 34, cols = "A:K"),
                  show_formula = TRUE, col_names = FALSE)
  expect_equal(exp, got, ignore_attr = TRUE)

  # total row with text only
  wb <- wb_workbook()$add_worksheet()$add_data_table(x = cars, total_row = c(text = "Result", text = "sum"))

  exp <- data.frame(A = "Result", B = "sum", stringsAsFactors = FALSE)
  got <- wb_to_df(wb, dims = wb_dims(rows = 52, cols = "A:B"),
                  show_formula = TRUE, col_names = FALSE)
  expect_equal(exp, got, ignore_attr = TRUE)

  # total row with text and formula
  wb <- wb_workbook()$add_worksheet()$add_data_table(x = cars, total_row = c(text = "Result", "sum"))

  exp <- data.frame(A = "Result", B = "SUBTOTAL(109,Table1[dist])", stringsAsFactors = FALSE)
  got <- wb_to_df(wb, dims = wb_dims(rows = 52, cols = "A:B"),
                  show_formula = TRUE, col_names = FALSE)
  expect_equal(exp, got, ignore_attr = TRUE)

  # total row with none and custom formula
  wb <- wb_workbook()$add_worksheet()$add_data_table(x = cars, total_row = c("none", "COUNTA"))

  exp <- data.frame(A = NA_real_, B = "COUNTA(Table1[dist])", stringsAsFactors = FALSE)
  got <- wb_to_df(wb, dims = wb_dims(rows = 52, cols = "A:B"),
                  show_formula = TRUE, col_names = FALSE)
  expect_equal(exp, got, ignore_attr = TRUE)

  # with rownames
  wb <- wb_workbook()$add_worksheet()$
    add_data_table(
      x = as.data.frame(USPersonalExpenditure, stringsAsFactors = FALSE),
      row_names = TRUE,
      total_row = c(text = "Total", "none", "sum", "sum", "sum", "SUM")
    )

  exp <- data.frame(
    A = "Total", B = NA_real_, C = "SUBTOTAL(109,Table1[1945])",
    D = "SUBTOTAL(109,Table1[1950])", E = "SUBTOTAL(109,Table1[1955])",
    F = "SUM(Table1[1960])",
    stringsAsFactors = FALSE
  )
  got <- wb_to_df(wb, dims = wb_dims(rows = 7, cols = "A:F"), col_names = FALSE, show_formula = TRUE)
  expect_equal(exp, got, ignore_attr = TRUE)

})

test_that("escaping special characters works", {
  df <- data.frame(
    foo = rep("#Ref!", 5),
    `1#1`  = 1:5,
    `@Two` = 1:5,
    `A1-A3` = 1:5,
    check.names = FALSE
  )

  wb <- wb_workbook()$add_worksheet()$add_data_table(x = df, total_row = TRUE)

  exp <- c("SUBTOTAL(109,Table1[foo])", "SUBTOTAL(109,Table1[1'#1])",
           "SUBTOTAL(109,Table1['@Two])", "SUBTOTAL(109,Table1[A1'-A3])")
  got <- unname(unlist(wb_to_df(wb, dims = "A7:D7", col_names = FALSE, show_formula = TRUE)))
  expect_equal(exp, got)
})

test_that("writing vectors direction with dims works", {

  # write vectors column or rowwise
  wb <- wb_workbook()$add_worksheet()$
    add_data(x = 1:2, dims = "A1:B1")$
    add_data(x = t(1:2), dims = "D1:D2", col_names = FALSE)$ # ignores dims
    add_data(x = 1:2, dims = "A3:A4")$
    add_data(x = t(1:2), dims = "D3:E3", col_names = FALSE)  # ignores dims

  exp <- c("A1", "B1", "D1", "E1", "A3", "D3", "E3", "A4")
  got <- wb$worksheets[[1]]$sheet_data$cc$r
  expect_equal(exp, got)

  ## sum, sum as array and sum as cm
  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = head(cars))$
    add_formula(x = c("SUM(A2:A7)", "SUM(B2:B7)"), dims = "A9:B9")$
    add_formula(x = c("{SUM(A2:A7)}", "{SUM(B2:B7)}"), dims = "A10:B10")

  wb$add_formula(x = c("{SUM(A2:A7)}", "{SUM(B2:B7)}"), dims = "A11:B11", cm = TRUE)

  exp <- c("A1", "B1", "A2", "B2", "A3", "B3", "A4", "B4", "A5", "B5",
           "A6", "B6", "A7", "B7", "A9", "B9", "A10", "B10", "A11", "B11")
  got <- wb$worksheets[[1]]$sheet_data$cc$r
  expect_equal(exp, got)

})

test_that("array formulas on range work", {
  wb <- wb_workbook()$add_worksheet()$add_formula(
    x = "daily_sales[[#Headers],[sales_price]:[total_gross_profit]]",
    dims = "A1:G1",
    array = TRUE
  )

  exp <- "t=\"array\" ref=\"A1:G1\""
  got <- wb$worksheets[[1]]$sheet_data$cc$f_attr
  expect_equal(exp, got)
})

test_that("dims size warnings work", {

  op <- options("openxlsx2.warn_if_dims_dont_fit" = TRUE)
  on.exit(options(op), add = TRUE)

  wb <- wb_workbook()$add_worksheet()

  # default no dims
  expect_warning(
    wb$add_data(x = head(mtcars)),
    "dimension of `x` exceeds all `dims`"
  )

  # with explicit default dims
  expect_warning(
    wb$add_data(dims = "A1", x = head(mtcars)),
    "dimension of `x` exceeds all `dims`"
  )

  # wb_add_data(dims = wb_dims(x = obj), x = obj) should always be silent
  expect_silent(wb$add_data(dims = wb_dims(x = head(mtcars)), x = head(mtcars)))

  # correct size should always be silent
  expect_silent(wb$add_data(dims = "A1:K7", x = head(mtcars)))

  # To wide
  expect_warning(
    wb$add_data(dims = "A1:K1", x = head(mtcars)),
    "dimension of `x` exceeds rows of `dims`"
  )

  # To short
  expect_warning(
    wb$add_data(dims = "A1:J7", x = head(mtcars)),
    "dimension of `x` exceeds cols of `dims`"
  )

  # ending in the correct cell isn't enough
  expect_warning(
    wb$add_data(dims = "B2:K7", x = head(mtcars)),
    "dimension of `x` exceeds all `dims`"
  )

  # currently write_xlsx() uses the default dims
  expect_warning(
    wb <- write_xlsx(x = head(mtcars))
  )

})

test_that("writing zero row data frames works", {

  # write an empty data frame
  dat <- data.frame()
  expect_silent(wb <- wb_workbook()$add_worksheet()$add_data(x = dat))

  exp <- NULL
  expect_message(got <- wb_to_df(wb), "sheet found, but contains no data")
  expect_equal(exp, got)

  # write a data frame containing an empty date vector
  if (getRversion() < "4.0.0") {
    dat <- data.frame(date = base::as.Date(character()))
  } else {
    dat <- data.frame(date = base::as.Date(NULL))
  }
  expect_silent(wb <- wb_workbook()$add_worksheet()$add_data(x = dat))

  exp <- "date"
  got <- names(wb_to_df(wb))
  expect_equal(exp, got)

  # try the same with write_xlsx()
  expect_silent(wb <- write_xlsx(x = dat))

  exp <- "date"
  got <- names(wb_to_df(wb))
  expect_equal(exp, got)

})

test_that("non consecutive columns do not overlap", {
  test_dt <- data.frame(
    V1 = seq(as.Date("2024-01-01"), as.Date("2024-01-05"), 1),
    V2 = letters[1:5],
    V3 = seq(as.Date("2024-01-01"), as.Date("2024-01-05"), 1),
    V4 = c(letters[3:5], NA, NA),
    V5 = 1:5,
    V6 = c(NA, NA, 3, 4, 5),
    V7 = letters[1:5],
    V8 = c(letters[3:5], NA, NA),
    V9 = 1:5,
    V0 = c(NA, NA, 3, 4, 5)
  )

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = test_dt)

  # df <- wb_to_df(wb, col_names = F)

  cc <- wb$worksheets[[1]]$sheet_data$cc

  exp <- ""
  got <- cc[cc$r == "B2", "c_s"]
  expect_equal(exp, got)

})

test_that("sheet is a valid argument in write_xlsx", {
  wb1 <- write_xlsx(x = mtcars, sheet_name = "data")
  wb2 <- write_xlsx(x = mtcars, sheet = "data")
  expect_equal(wb1$get_sheet_names(), wb2$get_sheet_names())
})

test_that("skipping entirely blank cells works", {

  tp <- temp_xlsx()
  on.exit(unlink(tp), add = TRUE)

  mm <- matrix(1:9, 3, 3)
  mm[diag(mm)] <- NA

  wb1  <- write_xlsx(x = mm, file = tp, col_names = FALSE, na.strings = NULL)
  cc1  <- wb1$worksheets[[1]]$sheet_data$cc
  got1 <- cc1[cc1$r %in% c("A1", "B2", "C3"), ]

  wb2  <- wb_load(tp)
  cc2  <- wb2$worksheets[[1]]$sheet_data$cc
  got2 <- cc2[cc2$r %in% c("A1", "B2", "C3"), ]

  expect_equal(3, nrow(got1))
  expect_equal(0, nrow(got2))

})

test_that("saving images with address works", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  url <- "https://en.wikipedia.org/wiki/Albert_Einstein"

  wb <- wb_workbook()$add_worksheet()$
    add_image(dims = "A1:D4", file = img, address = url)

  exp <- "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://en.wikipedia.org/wiki/Albert_Einstein\" TargetMode=\"External\"/>"
  got <- wb$drawings_rels[[1]][2]
  expect_equal(exp, got)

  wb$save(tmp)
  rm(wb)

  wb <- wb_load(tmp)
  wb$add_image(dims = "E1:H4", file = img, address = "https://de.wikipedia.org/wiki/Albert_Einstein")

  exp <- "<Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"https://de.wikipedia.org/wiki/Albert_Einstein\" TargetMode=\"External\"/>"
  got <- wb$drawings_rels[[1]][4]
  expect_equal(exp, got)

})

test_that("wb_add_image() is cleaned up", {
  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")

  wb <- wb_workbook()$
    add_worksheet()$
    add_image("Sheet 1", dims = "C5", file = img)

  tmp <- temp_xlsx()
  on.exit(unlink(tmp, recursive = TRUE), add = TRUE)
  expect_silent(wb$save(tmp))

  fl <- wb$media[[1]]
  expect_true(file.exists(fl))

  sheets <- wb$clone()$get_sheet_names()
  gc()
  expect_true(file.exists(fl))

  sheets <- wb$clone(deep = TRUE)$get_sheet_names()
  gc()
  expect_true(file.exists(fl))

  rm(wb)
  gc()
  expect_false(file.exists(fl))

})

test_that("incomplete types work and character types work as well", {

  # create a labelled test
  df <- structure(
    list(Var1 = c("abc", "def"),
         Var3 = c(123, 456),
         Var2 = structure(c(99999, 987),
                          labels = c(ghi = 99999),
                          # "vctrs_vctr", breaks if labelled is not loaded
                          class = c("haven_labelled", "double"))),
    row.names = c(NA, -2L),
    class = "data.frame"
  )
  wb1 <- wb_workbook()$add_worksheet()$add_data(x = df)

  # with characters
  x <- wb_to_df(wb1, types = c("Var1" = "character", "Var3" = "numeric"))

  exp <- c("character", "numeric")
  got <- c(class(x$Var1), class(x$Var3))
  expect_equal(exp, got)

  # with numbers
  x <- wb_to_df(wb1, types = c("Var1" = 0, "Var3" = 1))

  exp <- c("character", "numeric")
  got <- c(class(x$Var1), class(x$Var3))
  expect_equal(exp, got)

  # partial match
  expect_warning(x <- wb_to_df(wb1, types = c("Var1" = 0, "foo" = 1)),
                 "variable from")

  exp <- c("character", "numeric")
  got <- c(class(x$Var1), class(x$Var3))
  expect_equal(exp, got)

  # nothing found
  expect_error(x <- wb_to_df(wb1, types = c("bar" = 0, "foo" = 1)),
               "no variable from")

  # with cols
  x <- wb_to_df(wb1, cols = c(2, 1), types = c("Var1" = 0, "Var3" = 1))
  exp <- c("numeric", "character")
  got <- vapply(x, class, NA_character_, USE.NAMES = FALSE)
  expect_equal(exp, got)

})

test_that("writing list with sep works", {

  # input data
  df <- structure(
    list(
      CharCol = c("A", "B", "C", "D", "E"),
      ListCol = list(c("X", "F", "Q", "R", "J"),
                     c("Q", "E", "O", "E", "O"),
                     c("X", "O", "F", "Z", "P"),
                     c("T", "W", "U", "J", "S"),
                     c("R", "S", "U", "W", "L")
      )
    ),
    class = "data.frame",
    row.names = c(NA, -5L)
  )

  wb <- wb_workbook()$
    # basic
    add_worksheet()$
    add_data(
      x = df
    )$
    add_worksheet()$
    add_data_table(
      x = df
    )$
    # with different sep
    add_worksheet()$
    add_data(
      x = df, sep = "_"
    )$
    add_worksheet()$
    add_data_table(
      x = df, sep = "_"
    )

  # basic
  exp <- structure(list(CharCol = c("A", "B", "C", "D", "E"),
                        ListCol = c("X, F, Q, R, J", "Q, E, O, E, O", "X, O, F, Z, P", "T, W, U, J, S", "R, S, U, W, L")),
                   row.names = 2:6, class = "data.frame")

  got <- wb_to_df(wb, sheet = 1)
  expect_equal(exp, got)

  got <- wb_to_df(wb, sheet = 2)
  expect_equal(exp, got)

  # with custom
  exp <- structure(list(CharCol = c("A", "B", "C", "D", "E"),
                        ListCol = c("X_F_Q_R_J", "Q_E_O_E_O", "X_O_F_Z_P", "T_W_U_J_S", "R_S_U_W_L")),
                   row.names = 2:6, class = "data.frame")

  got <- wb_to_df(wb, sheet = 3)
  expect_equal(exp, got)

  got <- wb_to_df(wb, sheet = 4)
  expect_equal(exp, got)

})

test_that("guarding against overwriting shared formula reference works", {

  wb <- wb_workbook()$add_worksheet()$
    add_data(x = 1)$
    add_formula(dims = "B1:D1", x = "A1 + 1", shared = TRUE)

  expect_warning(
    wb$add_data(x = 2, dims = "B1"),
    "A shared formula reference cell was overwritten."
  )

  exp <- c("1", "2", "B1 + 1", "C1 + 1")
  got <- unname(unlist(wb$to_df(show_formula = TRUE, col_names = FALSE)))
  expect_equal(exp, got)
})

test_that("overwriting a shared formula reference saves the correct formulas", {

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  x <- c("SUM(A$1:A$2)", "SUM($A$1:$A2)", "LOG10(A1)", "A1*10%", "\"A1\"&B1", "SUM(1:$9)")

  wb <- wb_workbook()$add_worksheet()$add_data(x = matrix(1:12, 6), col_names = FALSE)
  for (i in seq_along(x)) {
    wb$add_formula(dims = paste0(int2col(i + 3), "1:", int2col(i + 3), "3"), x = x[i], shared = TRUE)
  }

  expect_warning(
    wb$add_data(x = t(rep(0, length(x))), dims = "D1", col_names = FALSE),
    "A shared formula reference cell was overwritten."
  )
  wb$save(temp)

  # the formulas as they are stored in the file
  cc <- wb_load(temp)$worksheets[[1]]$sheet_data$cc
  cc <- cc[cc$row_r == "3" & cc$f != "", ]

  exp <- c("SUM(A$1:A$2)", "SUM($A$1:$A4)", "LOG10(A3)", "A3*10%", "\"A1\"&B3", "SUM(3:$9)")
  expect_equal(exp, replaceXMLEntities(cc$f))
  expect_equal(rep("", length(x)), cc$f_attr)
})

test_that("writing without pugixml works", {

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  expect_silent(write_xlsx(x = mtcars, file = temp, flush = TRUE))
  expect_silent(wb <- wb_load(temp))

  wb <- wb_workbook()$add_worksheet()$add_data(x = mtcars)

  expect_silent(wb_save(wb = wb, file = temp, flush = TRUE))
  expect_silent(wb <- wb_load(temp))
  wb <- wb_workbook()$add_worksheet()$add_data(x = mtcars)

  expect_silent(wb$save(file = temp, flush = TRUE))
  expect_silent(wb <- wb_load(temp))

})

test_that("writing Inf, -Inf and NaN works", {
  x <- c("Inf", "-Inf", "NaN")
  wb <- wb_workbook()$add_worksheet()$
    add_data(x = x)
  got <- wb$to_df(col_names = FALSE)$A
  expect_equal(x, got)

  # labelled vector with Inf, -Inf, and NaN
  lbl <- c("INF", "-INF", "NAN")
  df <- structure(
    list(ff = structure(c(Inf, -Inf, NaN),
                        labels = c(INF = Inf, `-INF` = -Inf, NAN = NaN),
                        class = c("haven_labelled", "double"))
         ), class = "data.frame", row.names = c(NA, -3L))
  wb <- wb_workbook()$add_worksheet()$
    add_data(x = df, col_names = FALSE)
  got <- wb$to_df(col_names = FALSE)$A
  expect_equal(lbl, got)

  # And Something confusing
  lbl <- c("INF", "#NUM!", "NaN")
  df <- structure(
    list(ff = structure(c(Inf, -Inf, NaN),
                        labels = c(INF = Inf, `NaN` = NaN),
                        class = c("haven_labelled", "double"))
         ), class = "data.frame", row.names = c(NA, -3L))
  wb <- wb_workbook()$add_worksheet()$
    add_data(x = df, col_names = FALSE)
  got <- wb$to_df(col_names = FALSE)$A
  expect_equal(lbl, got)
})

test_that("writing tables with filters works", {

  exp <- mtcars[mtcars$cyl %in% c(4, 8) & mtcars$am != 1 & mtcars$vs == 1, ]

  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
      wb,
      x = mtcars,
      params = list(
        choose = c(cyl = "x %in% c(4, 8)",
                   am = c("x != 1"),
                   vs = c("x == 1")
                   )
        )
      )

  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  expect_equal(exp, got, ignore_attr = TRUE)

  wb <- write_xlsx(
      x = mtcars,
      as_table = TRUE,
      params = list(
        choose = c(cyl = "x %in% c(4, 8)",
                   am = c("x != 1"),
                   vs = c("x == 1")
        )
      )
    )

  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  expect_equal(exp, got, ignore_attr = TRUE)

  choose <- c(city = "x %in% c(\"Berlin\", \"Paris\")")

  df <- data.frame(
    city = c("berlin", "Berlin", "BERLIN", "Hamburg", "Paris", "Lyon"),
    cnty = c(1, 1, 1, 1, 2, 2)
  )

  # create workbook
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(wb, x = df, params = list(choose = choose))

  exp <- c("berlin", "Berlin", "BERLIN", "Paris")
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)$city
  expect_equal(exp, got)

  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
    wb,
    x = mtcars,
    params = list(
      choose = c(cyl = "x > 4 & x < 8", gear = "x == 3 | x > 4")
    )
  )

  exp <- c(
    "<customFilters and=\"1\"><customFilter operator=\"greaterThan\" val=\"4\"/><customFilter operator=\"lessThan\" val=\"8\"/></customFilters>",
    "<customFilters and=\"0\"><customFilter operator=\"equal\" val=\"3\"/><customFilter operator=\"greaterThan\" val=\"4\"/></customFilters>"
  )
  got <- xml_node(wb$tables$tab_xml, c("table", "autoFilter", "filterColumn", "customFilters"))
  expect_equal(exp, got)

  # Test: >= operator
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
    wb,
    x = mtcars,
    params = list(
      choose = c(mpg = "x >= 20")
    )
  )
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  exp <- mtcars[mtcars$mpg >= 20, ]
  expect_equal(exp, got, ignore_attr = TRUE)

  # Test: <= operator
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
    wb,
    x = mtcars,
    params = list(
      choose = c(mpg = "x <= 15")
    )
  )
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  exp <- mtcars[mtcars$mpg <= 15, ]
  expect_equal(exp, got, ignore_attr = TRUE)

  # Test: < operator
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
    wb,
    x = mtcars,
    params = list(
      choose = c(mpg = "x < 16")
    )
  )
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  exp <- mtcars[mtcars$mpg < 16, ]
  expect_equal(exp, got, ignore_attr = TRUE)

  # Test: > operator
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
    wb,
    x = mtcars,
    params = list(
      choose = c(mpg = "x > 25")
    )
  )
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  exp <- mtcars[mtcars$mpg > 25, ]
  expect_equal(exp, got, ignore_attr = TRUE)

  # Test: Single column with single condition
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
    wb,
    x = mtcars,
    params = list(
      choose = c(cyl = "x == 4")
    )
  )
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  exp <- mtcars[mtcars$cyl == 4, ]
  expect_equal(exp, got, ignore_attr = TRUE)

  # Test: NULL params
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
    wb,
    x = mtcars,
    params = NULL
  )
  got <- wb_to_df(wb)
  expect_equal(mtcars, got, ignore_attr = TRUE)

  # Test: OR with multiple values
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
    wb,
    x = mtcars,
    params = list(
      choose = c(cyl = "x %in% c(4, 6) | x == 8")
    )
  )
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  exp <- mtcars[mtcars$cyl %in% c(4, 6) | mtcars$cyl == 8, ]
  expect_equal(exp, got, ignore_attr = TRUE)

  # Test: Column name with spaces
  df_spaces <- mtcars
  names(df_spaces)[1] <- "m p g"

  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_data_table(
    wb,
    x = df_spaces,
    params = list(
      choose = c(`m p g` = "x > 20")
    )
  )
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  exp <- df_spaces[df_spaces[["m p g"]] > 20, ]
  expect_equal(exp, got, ignore_attr = TRUE)

  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb)

  expect_error(
    wb <- wb_add_data_table(
      wb,
      x = df_spaces,
      params = list(
        choose = c(x = "x > undefined_variable")
      )
    ),
    "Condition variable not found in table"
  )

  wb <- wb_add_data_table(
    wb,
    x = df_spaces,
    params = list(
      choose = c(`disp` = "x > undefined_variable")
    )
  )

  exp <- "<autoFilter ref=\"A1:K33\"><filterColumn colId=\"2\"><filters/></filterColumn></autoFilter>"
  got <- xml_node(wb$tables$tab_xml, c("table", "autoFilter"))
  expect_equal(exp, got)

})

test_that("set_row_heigths sets key", {
  wb <- openxlsx2::wb_workbook(title = "Some title", creator = "Me")
  wb$add_worksheet("Some_worksheet_name")
  wb$set_row_heights(rows = 1L, heights = 28.5)
  expect_silent(wb$add_cell_style(horizontal = "center", vertical = "center"))
})

test_that("shared strings are matched in a non-UTF-8 session", {

  loc <- Sys.getlocale("LC_CTYPE")
  on.exit(Sys.setlocale("LC_CTYPE", loc), add = TRUE)
  Sys.setlocale("LC_CTYPE", "C")

  x <- "R\u00b2"
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_workbook()$
    add_worksheet("A")$
    add_data(x = data.frame(v = x), col_names = FALSE, inline_strings = FALSE)
  wb$save(tmp)

  wb <- wb_load(tmp)$
    add_worksheet("B")$
    add_data(sheet = "B", x = data.frame(v = x), col_names = FALSE, inline_strings = FALSE)
  wb$save(tmp)

  got <- wb_to_df(tmp, sheet = "B", col_names = FALSE)$A
  expect_equal(enc2utf8(got), x)

})

test_that("strings exceeding the cell limit warn", {

  wb <- wb_workbook()$add_worksheet()
  expect_warning(wb$add_data(x = strrep("a", 32768L)), "more than 32767 characters")
  expect_silent(wb$add_data(x = strrep("a", 32767L), dims = "B1"))

})

test_that("data table filters support %in%, != and mixed string cases", {
  x <- data.frame(a = c("x", "Y", "z", "y"), b = c(1, 5, 9, 3), stringsAsFactors = FALSE)

  wb <- wb_workbook()$
    add_worksheet()$
    add_data_table(x = x, params = list(choose = c(a = "x == \"y\"", b = "x > 2 | x < 1")))

  exp <- x[c(2, 4), ]
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  expect_equal(got, exp, ignore_attr = TRUE)

  wb <- wb_workbook()$
    add_worksheet()$
    add_data_table(x = x, params = list(choose = c(a = "x %in% c(\"y\", \"z\")", b = "x != 5 & x >= 3")))

  exp <- "<filterColumn colId=\"0\"><filters><filter val=\"y\"/><filter val=\"z\"/></filters></filterColumn>"
  got <- xml_node(wb$tables$tab_xml, c("table", "autoFilter", "filterColumn"))[1]
  expect_equal(got, exp)

  exp <- x[c(3, 4), ]
  got <- wb_to_df(wb, skip_hidden_rows = TRUE)
  expect_equal(got, exp, ignore_attr = TRUE)
})

test_that("cell attributes and formulas are written by both writers", {

  for (flush in c(FALSE, TRUE)) {
    wb <- wb_workbook()$add_worksheet()$add_data(x = data.frame(a = 1:2, b = 3:4))$add_worksheet()

    cc <- wb$worksheets[[1]]$sheet_data$cc
    cc$c_cm <- cc$c_ph <- cc$c_vm <- ""
    cc[, c("c_t", "is")] <- ""
    cc$v <- c("", "1", "1", "1", " ", "1")
    cc$c_s[2] <- "0"
    cc$c_cm[2] <- "1"
    cc$c_ph[3] <- "2"
    cc$c_vm[4] <- "3"
    cc$f[6] <- "A1"
    cc$f_attr[6] <- "t=\"array\" ref=\"B3\""
    wb$worksheets[[1]]$sheet_data$cc <- cc
    wb$set_row_heights(sheet = 1, rows = 5, heights = 20)

    tmp <- temp_xlsx()
    wb$save(tmp, flush = flush)

    unzip(tmp, exdir = tmp_dir <- temp_dir())
    read_sheet <- function(i) {
      paste(readLines(file.path(tmp_dir, "xl", "worksheets", sprintf("sheet%s.xml", i)), warn = FALSE), collapse = "")
    }

    xml <- read_sheet(1)
    expect_false(grepl("r=\"A1\"", xml, fixed = TRUE))
    expect_match(xml, "<c r=\"B1\" s=\"0\" cm=\"1\"><v>1</v></c>", fixed = TRUE)
    expect_match(xml, "<c r=\"A2\" ph=\"2\"><v>1</v></c>", fixed = TRUE)
    expect_match(xml, "<c r=\"B2\" vm=\"3\"><v>1</v></c>", fixed = TRUE)
    expect_match(xml, "<v xml:space=\"preserve\"> </v>", fixed = TRUE)
    expect_match(xml, "t=\"array\" ref=\"B3\">A1</f><v>1</v>", fixed = TRUE)

    expect_match(xml, "<row [^>]*ht=\"20\"[^>]*r=\"5\"|<row [^>]*r=\"5\"[^>]*ht=\"20\"")

    expect_match(read_sheet(2), "<sheetData/>", fixed = TRUE)
  }

})

test_that("columns with an unknown class are written as values", {
  x <- data.frame(a = I(structure(c(1.5, 2), class = "foo")))
  wb <- wb_workbook()$add_worksheet()$add_data(x = x)
  expect_equal(wb$worksheets[[1]]$sheet_data$cc$v[2:3], c("1.5", "2"))
})

test_that("a blank value of a shared formula is not preserved", {
  wb <- wb_workbook()$add_worksheet()$add_data(x = data.frame(a = 1:2))
  cc <- wb$worksheets[[1]]$sheet_data$cc
  cc$f[3] <- "A1"
  cc$f_attr[3] <- "t=\"shared\" ref=\"A3\" si=\"0\""
  cc$v[3] <- " "
  wb$worksheets[[1]]$sheet_data$cc <- cc

  tmp <- temp_xlsx()
  wb$save(tmp)
  unzip(tmp, exdir = tmp_dir <- temp_dir())
  xml <- paste(readLines(file.path(tmp_dir, "xl", "worksheets", "sheet1.xml"), warn = FALSE), collapse = "")
  expect_match(xml, "si=\"0\">A1</f><v> </v>", fixed = TRUE)
})

test_that("complex, classed logical and rich shared strings are written", {
  x <- data.frame(
    a = I(structure(c(TRUE, NA), class = "foo")),
    b = c(1i, 2)
  )
  cc <- wb_workbook()$add_worksheet()$add_data(x = x)$worksheets[[1]]$sheet_data$cc
  expect_equal(cc$is[cc$r %in% c("A2", "B2", "B3")], c("<is><t>TRUE</t></is>", "<is><t>0+1i</t></is>", "<is><t>2+0i</t></is>"))

  txt <- fmt_txt("a", bold = TRUE) + fmt_txt("b")
  wb <- wb_workbook()$add_worksheet()$add_data(x = txt, inline_strings = FALSE)
  expect_equal(wb$worksheets[[1]]$sheet_data$cc$c_t, "s")
  expect_equal(
    as.character(wb$sharedStrings),
    "<si><r><rPr><b/></rPr><t>a</t></r><r><rPr/><t>b</t></r></si>"
  )
})

test_that("pivot tables count their page fields", {
  wb <- wb_workbook()$add_worksheet()$add_data(x = mtcars)$add_worksheet()
  df <- wb_data(wb, sheet = 1)
  wb$add_pivot_table(df, sheet = 2, dims = "A5", filter = c("am", "vs"), rows = "cyl", data = "hp")
  expect_match(wb$pivotTables[[1]], '<pageFields count="2">', fixed = TRUE)
})

test_that("pivot table choose handles missing values", {
  wb <- wb_workbook()$add_worksheet()$add_data(x = data.frame(g = c("a", "b", NA), v = 1:3))$add_worksheet()
  df <- wb_data(wb, sheet = 1)
  wb$add_pivot_table(df, sheet = 2, rows = "g", data = "v", params = list(choose = c(g = 'x != "a"')))
  expect_match(wb$pivotTables[[1]], 'h="1"', fixed = TRUE)
  wb$add_pivot_table(df, sheet = 2, dims = "E3", rows = "g", data = "v", params = list(choose = c(g = 'is.na(x) | x != "a"')))
  expect_equal(lengths(regmatches(wb$pivotTables, gregexpr('h="1"', wb$pivotTables))), c(2L, 1L))
})

test_that("pivot tables with values on rows list the values field in the rows", {
  wb <- wb_workbook()$add_worksheet()$add_data(x = mtcars)$add_worksheet()
  df <- wb_data(wb, sheet = 1)
  wb$add_pivot_table(df, sheet = 2, rows = "cyl", data = c("disp", "hp"), params = list(data_on_rows = TRUE))
  got <- wb$pivotTables[[1]]
  expect_match(got, '<rowFields count="2"><field x="1"/><field x="-2"/></rowFields>', fixed = TRUE)
  expect_false(grepl("<colFields", got, fixed = TRUE))
  expect_match(got, '<rowItems count="11">', fixed = TRUE)
  expect_match(got, 'firstDataRow="1"', fixed = TRUE)

  wb$add_pivot_table(df, sheet = 2, dims = "H3", rows = "cyl", cols = "am", data = c("disp", "hp"),
                     params = list(data_on_rows = TRUE))
  got <- wb$pivotTables[[2]]
  expect_match(got, '<colFields count="1"><field x="8"/></colFields>', fixed = TRUE)
  expect_match(got, 'firstDataRow="2"', fixed = TRUE)
})

test_that("show_data_as shorter than data fields leaves the others at default", {
  wb <- wb_workbook()$add_worksheet("data")$add_worksheet("pivot")
  df <- data.frame(g = c("a", "b", "a"), x = 1:3, y = 4:6)
  wb$add_data(sheet = "data", x = df)
  df <- wb_data(wb, sheet = "data")
  wb$add_pivot_table(df, dims = "A3", sheet = "pivot", rows = "g", data = c("x", "y"),
                     fun = c("sum", "sum"), params = list(show_data_as = "percentOfTotal"))
  expect_match(wb$pivotTables[[1]], 'showDataAs="percentOfTotal"', fixed = TRUE)
  expect_no_match(wb$pivotTables[[1]], 'showDataAs="NA"', fixed = TRUE)
})

test_that("base_field and base_item are written for data fields", {
  wb <- wb_workbook()$add_worksheet("data")$add_worksheet("pivot")
  df <- data.frame(g = c("b", "a", "c", "a"), h = c("x", "y", "x", "y"), v = 1:4)
  wb$add_data(sheet = "data", x = df)
  df <- wb_data(wb, sheet = "data")
  wb$add_pivot_table(df, dims = "A3", sheet = "pivot", rows = "g", cols = "h", data = "v", fun = "sum",
                     params = list(show_data_as = "difference", base_field = "h", base_item = "y"))
  expect_match(wb$pivotTables[[1]], 'baseField="1" baseItem="1"', fixed = TRUE)
  wb$add_pivot_table(df, dims = "A13", sheet = "pivot", rows = "g", cols = "h", data = "v", fun = "sum",
                     params = list(show_data_as = "percentDiff", base_field = "g", base_item = "(previous)"))
  expect_match(wb$pivotTables[[2]], 'baseField="0" baseItem="1048828"', fixed = TRUE)
  expect_error(
    wb$add_pivot_table(df, dims = "A23", sheet = "pivot", rows = "g", data = "v", fun = "sum",
                       params = list(show_data_as = "difference", base_field = "v")),
    "rows"
  )
  expect_error(
    wb$add_pivot_table(df, dims = "A23", sheet = "pivot", rows = "g", data = "v", fun = "sum",
                       params = list(show_data_as = "difference", base_field = "g", base_item = "z")),
    "not an item"
  )
})

test_that("pivot table filters, blank rows, item names, page items and show all are written", {
  df <- data.frame(g = c("b", "a", "c", "a"), h = c("x", "y", "x", "y"), k = c("p", "q", "p", "q"), v = 1:4)
  wb <- wb_workbook()$add_worksheet("data")$add_data(x = df)$add_worksheet("p")
  dat <- wb_data(wb, sheet = 1)
  wb$add_pivot_table(
    dat, dims = "A5", sheet = "p", filter = "k", rows = c("g", "h"), data = "v", fun = "sum",
    params = list(
      filters = list(
        list(field = "g", type = "captionBeginsWith", value = "a"),
        list(field = "h", type = "valueBetween", value = 1, value2 = 5, measure = "v"),
        list(field = "g", type = "count", value = 2, top = FALSE)
      ),
      insert_blank_row = "g", item_names = list(g = c(a = "Alpha")), show_all = "h",
      page_item = list(k = "q"), choose = c(g = 'x != "c"')
    )
  )
  got <- wb$pivotTables[[1]]
  expect_match(got, '<filters count="3">', fixed = TRUE)
  expect_match(got, '<filter fld="0" type="captionBeginsWith" evalOrder="-1" id="1">', fixed = TRUE)
  expect_match(got, '<customFilter val="a*"/>', fixed = TRUE)
  expect_match(got, 'iMeasureFld="0" stringValue1="1" stringValue2="5"', fixed = TRUE)
  expect_match(got, '<customFilters and="1">', fixed = TRUE)
  expect_match(got, '<top10 top="0" val="2" filterVal="2"/>', fixed = TRUE)
  expect_match(got, 'insertBlankRow="1"', fixed = TRUE)
  expect_match(got, '<item n="Alpha" x="1" h="0"/>', fixed = TRUE)
  expect_match(got, 'showAll="1"', fixed = TRUE)
  expect_match(got, '<pageField fld="2" item="1" hier="-1"/>', fixed = TRUE)
  expect_true(grepl("</pivotTableStyleInfo>|<pivotTableStyleInfo[^>]*/><filters", got))

  wb$add_worksheet("q")
  wb$add_pivot_table(dat, dims = "A3", sheet = "q", rows = "g", data = "v", params = list(choose = c(h = 'x != "y"')))
  expect_match(wb$pivotDefinitions[[2]], '<cacheField name="h" numFmtId="0"><sharedItems count="2">', fixed = TRUE)
  expect_match(wb$pivotTables[[2]], '<item x="1" h="1"/>', fixed = TRUE)

  expect_error(
    wb$add_pivot_table(dat, dims = "A3", sheet = "q", rows = "g", data = "v",
                       params = list(filters = list(list(field = "k", type = "captionEqual", value = "p")))),
    "must be a field used in"
  )
  expect_error(
    wb$add_pivot_table(dat, dims = "A3", sheet = "q", rows = "g", data = "v",
                       params = list(filters = list(list(field = "g", type = "nope", value = "p")))),
    "`type` must be one of"
  )
})
