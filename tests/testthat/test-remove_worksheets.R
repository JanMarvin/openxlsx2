test_that("Deleting worksheets", {
  tempFile <- temp_xlsx()
  on.exit(unlink(tempFile), add = TRUE)

  genWS <- function(wb, sheetName) {
    wb$add_worksheet(sheetName)
    wb$add_data_table(sheetName, data.frame("X" = sprintf("This is sheet: %s", sheetName)), col_names = TRUE)
  }

  wb <- wb_workbook()
  genWS(wb, "Sheet 1")
  genWS(wb, "Sheet 2")
  genWS(wb, "Sheet 3")
  expect_equal(names(wb$get_sheet_names()), c("Sheet 1", "Sheet 2", "Sheet 3"))

  wb$remove_worksheet(sheet = 1)
  expect_equal(names(wb$get_sheet_names()), c("Sheet 2", "Sheet 3"))

  wb$remove_worksheet(sheet = 1)
  expect_equal(names(wb$get_sheet_names()), c("Sheet 3"))

  ## add to end
  genWS(wb, "Sheet 1")
  genWS(wb, "Sheet 2")
  expect_equal(names(wb$get_sheet_names()), c("Sheet 3", "Sheet 1", "Sheet 2"))

  wb_save(wb, tempFile, overwrite = TRUE)

  ## re-load & re-order worksheets

  wb <- wb_load(tempFile)
  expect_equal(names(wb$get_sheet_names()), c("Sheet 3", "Sheet 1", "Sheet 2"))

  wb$add_data(sheet = "Sheet 2", x = iris[1:10, 1:4], start_row = 5)
  test <- read_xlsx(wb, "Sheet 2", start_row = 5)
  rownames(test) <- seq_len(nrow(test))
  attr(test, "tt") <- NULL
  attr(test, "types") <- NULL
  expect_equal(iris[1:10, 1:4], test)

  wb$add_data(sheet = 1, x = iris[1:20, 1:4], start_row = 5)
  test <- read_xlsx(wb, "Sheet 3", start_row = 5)
  rownames(test) <- seq_len(nrow(test))
  attr(test, "tt") <- NULL
  attr(test, "types") <- NULL
  expect_equal(iris[1:20, 1:4], test)

  wb$remove_worksheet(sheet = 1)
  expect_equal(read_xlsx(wb, 1, start_row = 1)[[1]], "This is sheet: Sheet 1")

  wb$remove_worksheet(sheet = 2)
  expect_equal(read_xlsx(wb, 1, start_row = 1)[[1]], "This is sheet: Sheet 1")

  wb$remove_worksheet(sheet = 1)
  expect_equal(names(wb$get_sheet_names()), character(0))

  unlink(tempFile, recursive = TRUE)

  wb <- wb_load(file = system.file("extdata", "oxlsx2_sheet.xlsx", package = "openxlsx2"))
  expect_silent(wb$remove_worksheet())

})

test_that("removing leading chartsheets works", {

  # We remove sheet 1 which is a chartsheet and the only chartsheet in the file.
  # We remember the first worksheet id. And even though the first worksheet
  # could be sheet 1, we keep it at 2. Otherwise our reference counter would get
  # in trouble. Similar things could happen if all worksheets are removed and
  # only chartsheets remain. Though that is currently not implemented.
  fl <- testfile_path("mtcars_chart.xlsx")
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_load(fl)$
    remove_worksheet(1)

  wb$save(tmp)

  tmp_dir <- temp_dir("openxlsx2_unzip")
  on.exit(unlink(tmp_dir, recursive = TRUE), add = TRUE)

  unzip(tmp, exdir = tmp_dir)

  exp <- c("sheet1.xml", "sheet2.xml", "sheet3.xml")
  got <- dir(paste0(tmp_dir, "/xl/worksheets"), pattern = "*.xml")
  expect_equal(exp, got)

  unlink(tmp_dir, recursive = TRUE)

  ### avoid duplicated names
  wb <- wb_workbook()$
    add_worksheet()$
    add_worksheet()$
    remove_worksheet(1)$
    add_worksheet()

  expect_equal(wb$sheet_names, c("Sheet 2", "Sheet 3"))

  ###
  skip_if_not_installed("mschart")

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = mtcars)

  # create wb_data object
  dat <- wb_data(wb, 1)

  # call ms_scatterplot
  data_plot <- mschart::ms_scatterchart(
    data = dat,
    x = "mpg",
    y = c("disp", "hp"),
    labels = c("disp", "hp")
  )

  wb$
    add_chartsheet()$
    add_mschart(graph = data_plot)$
    add_worksheet()$
    add_data(x = "something")

  wb$remove_worksheet(2)

  wb$save(tmp)
  tmp_dir <- temp_dir("openxlsx2_unzip")
  unzip(tmp, exdir = tmp_dir)

  got <- dir(paste0(tmp_dir, "/xl/worksheets"), pattern = "*.xml")
  exp <- c("sheet1.xml", "sheet2.xml")
  expect_equal(got, exp)

  unlink(tmp_dir, recursive = TRUE)

})

test_that("bookViews activeTab attribute is updated", {

  wb <- wb_workbook()$
    add_worksheet()$
    add_worksheet()

  wb$set_active_sheet(2)
  got <- wb$workbook$bookViews
  exp <- "<bookViews><workbookView activeTab=\"1\"/></bookViews>"
  expect_equal(got, exp)

  wb$remove_worksheet(1)
  got <- wb$workbook$bookViews
  exp <- "<bookViews><workbookView activeTab=\"0\"/></bookViews>"
  expect_equal(got, exp)

})

test_that("current sheet is valid after removing the last sheet", {

  wb <- wb_workbook()$
    add_worksheet("A")$
    add_worksheet("B")$
    remove_worksheet()$
    add_data(x = "x")

  expect_equal(wb$sheet_names, "A")
  expect_equal(wb_to_df(wb, sheet = "A", col_names = FALSE)[[1]], "x")

})

test_that("remove_chartsheet works", {

  chart <- '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea/></c:chart></c:chartSpace>'

  wb <- wb_workbook()$
    add_worksheet("A")$
    add_chartsheet("B")$
    add_chart_xml(xml = chart)$
    add_worksheet("C")$
    add_data(x = "c")$
    add_chartsheet("D")$
    add_chart_xml(xml = chart)

  expect_error(wb$remove_chartsheet("A"), "not a chartsheet")
  expect_error(wb$remove_chartsheet(3), "not a chartsheet")
  expect_error(wb$remove_chartsheet("E"), "not found")
  expect_error(wb$remove_chartsheet(c("B", "D")), "length 1")
  expect_error(wb_workbook()$remove_chartsheet(), "not a chartsheet")
  expect_equal(wb$sheet_names, c("A", "B", "C", "D"))

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  wb$save(tmp)

  for (x in list(wb, wb_load(tmp))) {
    x$remove_chartsheet("B")
    expect_equal(x$sheet_names, c("A", "C", "D"))
    expect_equal(x$is_chartsheet, c(FALSE, FALSE, TRUE))

    x$save(tmp)
    parts <- unzip(tmp, list = TRUE)$Name
    expect_setequal(
      grep("sheets/sheet", parts, value = TRUE, fixed = TRUE),
      c("xl/chartsheets/sheet3.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml")
    )
    expect_equal(wb_to_df(tmp, sheet = "C", col_names = FALSE)[[1]], "c")

    x$remove_chartsheet("D")
    expect_equal(x$sheet_names, c("A", "C"))
    expect_equal(wb_load(x$save(tmp)$path)$sheet_names, c("A", "C"))
  }

})

test_that("slicers and timelines use the sheet id", {

  df <- data.frame(x = c("a", "b"), y = 1:2, d = as.Date("2024-01-01") + 0:1)
  wb <- wb_workbook()$
    add_worksheet("A")$
    add_worksheet("B")$
    add_worksheet("C")$
    add_data(x = df)$
    remove_worksheet("A")

  # the position of the sheet is 2, the sheet id is 3
  x <- wb_data(wb, sheet = "C")
  wb$add_pivot_table(x = x, sheet = "C", dims = "F3", rows = "x", data = "y", slicer = "x", timeline = "d", pivot_table = "pt")
  wb$add_slicer(x = x, sheet = "C", dims = "J1:L8", slicer = "x", pivot_table = "pt")
  wb$add_timeline(x = x, sheet = "C", dims = "N1:P8", timeline = "d", pivot_table = "pt")

  expect_match(wb$slicerCaches, "<pivotTable tabId=\"3\" name=\"pt\"/>", fixed = TRUE)
  expect_match(wb$timelineCaches, "<pivotTable tabId=\"3\" name=\"pt\"/>", fixed = TRUE)

})
