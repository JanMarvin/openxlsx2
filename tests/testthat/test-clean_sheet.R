test_that("clean_sheet", {

  xlsx <- system.file("extdata", "oxlsx2_sheet.xlsx", package = "openxlsx2")
  wb <- wb_load(xlsx)

  # remove merged cells
  wb <- wb_clean_sheet(wb = wb, sheet = 1, numbers = FALSE, characters = FALSE, styles = FALSE, merged_cells = TRUE)
  expect_identical(character(), wb$worksheets[[1]]$mergeCells)

  # remove styles
  wb <- wb_clean_sheet(wb = wb, sheet = 1, numbers = FALSE, characters = FALSE, styles = TRUE)
  expect_true(all(wb$worksheets[[1]]$sheet_data$cc$c_s == ""))

  # remove numbers
  wb$worksheets[[1]]$clean_sheet(numbers = TRUE)
  got <- wb_to_df(wb, dims = "B5:I16")
  expect_true(all(is.na(got)))

  # remove characters
  wb$worksheets[[1]]$clean_sheet(characters = TRUE)
  expect_true(is.na(wb_to_df(wb, dims = "B2", col_names = FALSE)))

  xlsx <- system.file("extdata", "oxlsx2_sheet.xlsx", package = "openxlsx2")
  wb <- wb_load(xlsx)

  # remove merged cells for dims
  wb <- wb_clean_sheet(wb = wb, sheet = 1, dims = "B3:F4", numbers = TRUE, characters = TRUE, styles = FALSE, merged_cells = TRUE)
  expect_identical(c("<mergeCell ref=\"B2:I2\"/>", "<mergeCell ref=\"H3:I3\"/>"), wb$worksheets[[1]]$mergeCells)

})

test_that("cleaning tables works", {
  wb <- wb_workbook()$add_worksheet()$
    add_data_table(x = head(cars), dims = "B2")$
    add_data_table(x = head(cars), dims = "B10")

  wb$clean_sheet()
  got <- wb$get_tables()$tab_name
  expect_equal(got, character())

  # intersecting dims
  wb <- wb_workbook()$add_worksheet()$
    add_data_table(x = head(cars), dims = "B2")$
    add_data_table(x = head(cars), dims = "B10")

  wb$clean_sheet(sheet = "Sheet 1", dims = "C2")
  got <- wb$get_tables()$tab_name
  expect_equal(got, "Table2")
})

test_that("value metadata is removed with the value", {
  wb <- wb_workbook()$add_worksheet()$add_data(x = 1:2)
  cc <- wb$worksheets[[1]]$sheet_data$cc
  cc$c_vm <- c("1", "")
  wb$worksheets[[1]]$sheet_data$cc <- cc

  got <- wb_clean_sheet(wb, styles = FALSE)$worksheets[[1]]$sheet_data$cc
  expect_equal(got$c_vm, c("", ""))

  got <- wb_clean_sheet(wb, numbers = FALSE, characters = FALSE)$worksheets[[1]]$sheet_data$cc
  expect_equal(got$c_vm, c("1", ""))

  got <- wb_add_checkbox(wb, dims = "A1", value = TRUE)$worksheets[[1]]$sheet_data$cc
  expect_equal(got$c_vm, c("", ""))
})
