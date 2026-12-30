
testsetup()

test_that("Workbook class", {
  expect_null(assert_workbook(wb_workbook()))
})


test_that("wb_set_col_widths works", {
# TODO use wb$wb_set_col_widths()

  wb <- wbWorkbook$new()
  wb$add_worksheet("test")
  wb$add_data("test", mtcars)

  # set column width to 12
  expect_silent(wb$set_col_widths("test", widths = 12L, cols = seq_along(mtcars)))
  expect_equal(
    wb$worksheets[[1]]$cols_attr,
    "<col min=\"1\" max=\"11\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"12.711\"/>"
  )

  # wrong sheet
  expect_error(wb$set_col_widths("test2", widths = 12L, cols = seq_along(mtcars)))

  # reset the column with, we do not provide an option ot remove the column entry
  expect_silent(wb$set_col_widths("test", cols = seq_along(mtcars)))
  expect_equal(
    wb$worksheets[[1]]$cols_attr,
    "<col min=\"1\" max=\"11\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"9.141\"/>"
  )

  # create column width for column 25
  expect_silent(wb$set_col_widths("test", cols = "Y", widths = 22))
  expect_equal(
    c("<col min=\"1\" max=\"11\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"9.141\"/>",
      "<col min=\"25\" max=\"25\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"22.711\"/>"),
    wb$worksheets[[1]]$cols_attr
  )

  wb <- wb_workbook()$
    add_worksheet()$
    set_col_widths(cols = 1:10, widths = (8:17) + .5)$
    add_data(x = rbind(8:17), col_names = FALSE)

  exp <- c(
    "<col min=\"1\" max=\"1\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"9.211\"/>",
    "<col min=\"2\" max=\"2\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"10.211\"/>",
    "<col min=\"3\" max=\"3\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"11.211\"/>",
    "<col min=\"4\" max=\"4\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"12.211\"/>",
    "<col min=\"5\" max=\"5\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"13.211\"/>",
    "<col min=\"6\" max=\"6\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"14.211\"/>",
    "<col min=\"7\" max=\"7\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"15.211\"/>",
    "<col min=\"8\" max=\"8\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"16.211\"/>",
    "<col min=\"9\" max=\"9\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"17.211\"/>",
    "<col min=\"10\" max=\"10\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"18.211\"/>"
  )
  got <- wb$worksheets[[1]]$cols_attr
  expect_equal(got, exp)

  wb <- wb_workbook()$add_worksheet()
  wb$worksheets[[1]]$cols_attr <- c(
    "<col min=\"1\" max=\"17\" width=\"30.77734375\" style=\"16\" customWidth=\"1\"/>",
    "<col min=\"18\" max=\"16384\" width=\"8.88671875\" style=\"16\"/>"
  )

  expect_silent(wb$set_col_widths(cols = 19, widths = 9))

})

test_that("set_col_widths informs when inconsistent lengths are supplied", {
  wb <- wbWorkbook$new()
  wb$add_worksheet("test")

  expect_warning(wb$set_col_widths(cols = c(1, 2, 3), widths = c(2, 3)), "compatible length")
  expect_error(wb$set_col_widths(cols = "Y", widths = 1:2), "More widths than column")
  expect_error(wb$set_col_widths("test", cols = "Y", hidden = 1:2), "hidden argument is longer")
  expect_warning(wb$set_col_widths(cols = c("X", "Y", "Z"), hidden = c(1, 0)), "compatible length")
})

test_that("merged cells are excluded from col width `auto` calculation", {
  wb <- wb_workbook()$add_worksheet()$
    add_data(x = "the `cars` dataset", dims = "A1")$
    merge_cells(dims = "A1:B1")$
    add_data(x = head(cars), dims = "A2")$
    set_col_widths(cols = "A:B", widths = "auto")

  exp <- c(
    "<col min=\"1\" max=\"1\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"5.711\"/>",
    "<col min=\"2\" max=\"2\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"4.711\"/>"
  )
  got <- wb$worksheets[[1]]$cols_attr
  expect_equal(got, exp)
})

test_that("col width \"auto\" accepts an offset", {

  wb <- wb_workbook()$add_worksheet()$
    add_data(x = head(cars))$
    set_col_widths(cols = "A:B", widths = "auto+5")

  exp <- c(
    "<col min=\"1\" max=\"1\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"10.711\"/>",
    "<col min=\"2\" max=\"2\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"9.711\"/>"
  )
  expect_equal(wb$worksheets[[1]]$cols_attr, exp)

  expect_error(
    wb$set_col_widths(cols = "A:B", widths = "auto5"),
    "Invalid `widths` entry"
  )

  expect_warning(
    wb$set_col_widths(cols = "A:B", widths = c("auto+5", "auto+7")),
    "using \"auto\\+5\""
  )

})

test_that("option maxWidth works", {

  op <- options("openxlsx2.maxWidth" = 6)
  on.exit(options(op), add = TRUE)

  wb <- wb_workbook()$add_worksheet()$add_data(x = data.frame(
      x = paste0(letters, collapse = ""),
      y = paste0(letters, collapse = "")
  ))$set_col_widths(cols = 1:2, widths = "auto")

  exp <- "<col min=\"1\" max=\"2\" bestFit=\"1\" customWidth=\"1\" hidden=\"false\" width=\"6\"/>"
  got <- wb$worksheets[[1]]$cols_attr
  expect_equal(got, exp)

})


# order -------------------------------------------------------------------

test_that("$set_order() works", {
  wb <- wb_workbook()
  wb$add_worksheet("a")
  wb$add_worksheet("b")
  wb$add_worksheet("c")

  expect_identical(wb$sheetOrder, 1:3)
  exp <- letters[1:3]
  names(exp) <- exp
  expect_identical(wb$get_sheet_names(), exp)

  wb$set_order(3:1)
  expect_identical(wb$sheetOrder, 3:1)
  exp <- letters[3:1]
  names(exp) <- exp
  expect_identical(wb$get_sheet_names(), exp)
})

test_that("sorting sheet, sorts named regions", {

  wb <- wb_workbook()$
    add_worksheet("S1")$add_data(x = mtcars)$
    add_worksheet("S2")$add_data(x = cars)$
    add_worksheet("S3")$add_data(x = iris)

  wb$add_named_region(sheet = "S1", dims = wb_dims(x = mtcars), local_sheet = TRUE, name = "mtcars")
  wb$add_named_region(sheet = "S2", dims = wb_dims(x = cars), local_sheet = TRUE, name = "cars")
  wb$add_named_region(sheet = "S3", dims = wb_dims(x = iris), local_sheet = TRUE, name = "iris")

  wb$workbook$definedNames

  wb$set_order(3:1)
  wb$set_selected(sheet = "S3")

  expect_equal(wb$get_named_regions()$localSheetId, c('1', '0', '2'))
})


# sheet names -------------------------------------------------------------

test_that("$set_sheet_names() and $get_sheet_names() work", {
  wb <- wb_workbook()$add_worksheet()$add_worksheet()
  wb$set_sheet_names(new = c("a", "b & c"))

  # return a names character vector
  res <- wb$get_sheet_names()
  exp <- c(a = "a", "b & c" = "b & c")
  expect_identical(res, exp)

  # return a names character vector
  res <- wb$get_sheet_names(escape = TRUE)
  exp <- c(a = "a", "b & c" = replace_legal_chars("b & c"))
  expect_identical(res, exp)

  # should be able to check the original values, too
  res <- wb$.__enclos_env__$private$get_sheet_index("b & c")
  expect_identical(res, 2L)

  # make sure that it works silently
  wb <- wb_load(file = system.file("extdata", "oxlsx2_sheet.xlsx", package = "openxlsx2"))
  expect_silent(wb$set_sheet_names(old = "SUM", new = "Sheet 1"))

  exp <- c(`Sheet 1` = "Sheet 1")
  got <- wb$get_sheet_names()
  expect_equal(got, exp)
})

# data validation ---------------------------------------------------------


test_that("data validation", {

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  df <- data.frame(
    "d" = as.Date("2016-01-01") + -5:5,
    "t" = as.POSIXct("2016-01-01") + -5:5 * 10000
  )

  wb <- wb_workbook()$
    add_worksheet("Sheet 1")$
    add_data_table(x = iris)$
    # whole numbers are fine
    add_data_validation(dims = "A2:C151", type = "whole",
                        operator = "between", value = c(1, 9)
    )$
    # text width 7-9 is fine
    add_data_validation(dims = "E2:E151", type = "textLength",
                        operator = "between", value = c(7, 9)
    )$
    ## Date and Time cell validation
    add_worksheet("Sheet 2")$
    add_data_table(x = df)$
    # date >= 2016-01-01 is fine
    add_data_validation(dims = "A2:A12", type = "date",
                        operator = "greaterThanOrEqual", value = as.Date("2016-01-01")
    )$
    # a few timestamps are fine
    add_data_validation(dims = "B2:B12", type = "time",
                        operator = "between", value = df$t[c(4, 8)]
    )$
    ## validate list: validate inputs on one sheet with another
    add_worksheet("Sheet 3")$
    add_data_table(x = iris[1:30, ])$
    add_worksheet("Sheet 4")$
    add_data(x = sample(iris$Sepal.Length, 10))$
    add_data_validation("Sheet 3", dims = "A2:A31", type = "list",
                        value = "'Sheet 4'!$A$1:$A$10")

  exp <- c(
    "<dataValidation type=\"whole\" operator=\"between\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"A2:C151\"><formula1>1</formula1><formula2>9</formula2></dataValidation>",
    "<dataValidation type=\"textLength\" operator=\"between\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"E2:E151\"><formula1>7</formula1><formula2>9</formula2></dataValidation>"
  )
  got <- wb$worksheets[[1]]$dataValidations
  expect_equal(got, exp)


  exp <- c(
    "<dataValidation type=\"date\" operator=\"greaterThanOrEqual\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"A2:A12\"><formula1>42370</formula1></dataValidation>",
    "<dataValidation type=\"time\" operator=\"between\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"B2:B12\"><formula1>42369.7685185185</formula1><formula2>42370.2314814815</formula2></dataValidation>"
  )
  got <- wb$worksheets[[2]]$dataValidations
  expect_equal(got, exp)


  exp <- c(
    "<dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"A2:A31\"><formula1>'Sheet 4'!$A$1:$A$10</formula1></dataValidation>"
  )
  got <- wb$worksheets[[3]]$dataValidations
  expect_equal(got, exp)

  wb$save(temp)

  wb2 <- wb_load(temp)

  # wb2$add_data_validation("Sheet 3", col = 2, rows = 2:31, type = "list",
  #                         value = "'Sheet 4'!$A$1:$A$10")
  # wb2$save(temp)

  expect_equal(
    wb$worksheets[[1]]$dataValidations,
    wb2$worksheets[[1]]$dataValidations
  )

  expect_equal(
    wb$worksheets[[2]]$dataValidations,
    wb2$worksheets[[2]]$dataValidations
  )

  expect_equal(
    wb$worksheets[[3]]$dataValidations,
    wb2$worksheets[[3]]$dataValidations
  )

  expect_warning(
    wb2$add_data_validation("Sheet 3", cols = 2, rows = 2:31, type = "list",
                            value = "'Sheet 4'!$A$1:$A$10"),
    "'cols/rows' is deprecated."
  )

  exp <- c(
    "<dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"A2:A31\"><formula1>'Sheet 4'!$A$1:$A$10</formula1></dataValidation>",
    "<dataValidation type=\"list\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"B2:B31\"><formula1>'Sheet 4'!$A$1:$A$10</formula1></dataValidation>"
  )
  got <- wb2$worksheets[[3]]$dataValidations
  expect_equal(got, exp)

  ### tests if conditions

  # test col2int
  expect_warning(
    wb <- wb_workbook()$
      add_worksheet("Sheet 1")$
      add_data_table(x = head(iris))$
      # whole numbers are fine
      add_data_validation(cols = "A", rows = 2:151, type = "whole",
                          operator = "between", value = c(1, 9)
      ),
    "'cols/rows' is deprecated."
  )

  exp <- "<dataValidation type=\"whole\" operator=\"between\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"A2:A151\"><formula1>1</formula1><formula2>9</formula2></dataValidation>"
  got <- wb$worksheets[[1]]$dataValidations
  expect_equal(got, exp)


  # to many values
  expect_error(
    wb <- wb_workbook()$
    add_worksheet("Sheet 1")$
    add_data_table(x = head(iris))$
    add_data_validation(dims = "A2:A151", type = "whole",
                        operator = "between", value = c(1, 9, 19)
    ),
    "length <= 2"
  )

  # wrong type
  expect_error(
    wb <- wb_workbook()$
      add_worksheet("Sheet 1")$
      add_data_table(x = head(iris))$
      add_data_validation(dims = "A2:A151", type = "even",
                          operator = "between", value = c(1, 9)
      ),
    "Invalid 'type' argument!"
  )

  # wrong operator
  expect_error(
    wb <- wb_workbook()$
      add_worksheet("Sheet 1")$
      add_data_table(x = head(iris))$
      add_data_validation(dims = "A2:A151", type = "whole",
                          operator = "lower", value = c(1, 9)
      ),
    "Invalid 'operator' argument!"
  )

  # wrong value for date
  expect_error(
    wb <- wb_workbook()$
      add_worksheet("Sheet 1")$
      add_data_table(x = head(iris))$
      # whole numbers are fine
      add_data_validation(dims = "A2:A12", type = "date",
                          operator = "greaterThanOrEqual", value = 7
      ),
    "If type == 'date' value argument must be a Date vector"
  )

  # wrong value for time
  expect_error(
    wb <- wb_workbook()$
      add_worksheet("Sheet 1")$
      add_data_table(x = head(iris))$
      # whole numbers are fine
      add_data_validation(dims = "A2:A12", type = "time",
                          operator = "greaterThanOrEqual", value = 7
      ),
    "If type == 'time' value argument must be a POSIXct or POSIXlt vector."
  )


  # some more options
  wb <- wb_workbook()$
    add_worksheet("Sheet 1")$
    add_data(x = c(-1:1), col_names = FALSE)$
    # whole numbers are fine
    add_data_validation(dims = "A1:A3", type = "whole",
                        operator = "greaterThan", value = c(0),
                        error_style = "information", error_title = "ERROR!",
                        error = "Some error ocurred!",
                        prompt_title = "PROMPT!",
                        prompt = "Choose something!"
    )

  exp <- "<dataValidation type=\"whole\" operator=\"greaterThan\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"A1:A3\" errorStyle=\"information\" errorTitle=\"ERROR!\" error=\"Some error ocurred!\" promptTitle=\"PROMPT!\" prompt=\"Choose something!\"><formula1>0</formula1></dataValidation>"
  got <- wb$worksheets[[1]]$dataValidations
  expect_equal(got, exp)

  # add custom data
  wb <- wb_workbook()$
    add_worksheet("Sheet 1")$
    add_data(x = data.frame(x = 1, y = 2), col_names = FALSE)$
    # whole numbers are fine
    add_data_validation(dims = "A1:A3", type = "custom", value = "A1=B1")

  exp <- "<dataValidation type=\"custom\" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"A1:A3\"><formula1>A1=B1</formula1></dataValidation>"
  got <- wb$worksheets[[1]]$dataValidations
  expect_equal(got, exp)

})


test_that("clone worksheet", {

  ## Dummy tests - not sure how to test these from R ##

  # # clone chartsheet ----------------------------------------------------
  fl <- testfile_path("mtcars_chart.xlsx")
  wb <- wb_load(fl)
  # wb$get_sheet_names() # chartsheet has no named name?
  expect_silent(wb$clone_worksheet(1, "Clone 1"))
  expect_s3_class(wb$worksheets[[5]], "wbChartSheet")
  # wb$open()

  # clone pivot table and drawing -----------------------------------------
  fl <- testfile_path("loadExample.xlsx")
  wb <- wb_load(fl)
  expect_warning(wb$clone_worksheet(4, "Clone 1"), "experimental")

  # sheets 4 & 5 both reference the same pivot table in different drawing
  # once the file is opened, both pivot tables behave independently
  exp <- c(
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable\" Target=\"../pivotTables/pivotTable2.xml\"/>",
    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing5.xml\"/>"
  )
  got <- wb$worksheets_rels[[5]]
  expect_equal(got, exp)
  # wb$open()

  # clone drawing ---------------------------------------------------------
  wb <- wb_load(fl)
  expect_silent(wb$clone_worksheet("testing", "Clone1"))

  expect_false(identical(wb$worksheets_rels[2], wb$worksheets_rels[5]))
  # wb$open()

  # clone sheet with table ------------------------------------------------
  fl <- testfile_path("tableStyles.xlsx")
  wb <- wb_load(fl)
  expect_silent(wb$clone_worksheet(1, "clone"))

  expect_false(identical(wb$tables$tab_xml[1], wb$tables$tab_xml[2]))
  # wb$open()

  # clone sheet with chart ------------------------------------------------
  fl <- testfile_path("mtcars_chart.xlsx")
  wb <- wb_load(fl)
  wb$clone_worksheet(2, "Clone 1")

  expect_match(wb$charts$chart[2], "test")
  expect_match(wb$charts$chart[3], "'Clone 1'")
  # wb$open()

  # clone slicer ----------------------------------------------------------
  fl <- testfile_path("loadExample.xlsx")
  wb <- wb_load(fl)
  expect_warning(
    expect_warning(
      wb$clone_worksheet("IrisSample", "Clone1"),
      "Cloning slicers is not yet supported. It will not appear on the sheet."
    ),
    "experimental"
  )
  # wb$open()

})

test_that("set and remove row heights work", {

  ## add row heights
  wb <- wb_workbook()$
    add_worksheet()$
    set_row_heights(
      rows = c(1, 4, 22, 2, 19),
      heights = c(24, 28, 32, 42, 33)
    )

  exp <- structure(
    list(
      customHeight = c("1", "1", "1", "1", "1"),
      ht = c("24", "42", "28", "33", "32"),
      r = c("1", "2", "4", "19", "22")
    ),
    row.names = c(1L, 4L, 2L, 5L, 3L),
    class = "data.frame"
  )
  got <- wb$worksheets[[1]]$sheet_data$row_attr[1:5, c("customHeight", "ht", "r")]
  expect_equal(got, exp)

  ## remove row heights
  wb$remove_row_heights(rows = 1:21)
  exp <- structure(
    list(
      customHeight = c("", "", "", "", "1"),
      ht = c("", "", "", "", "32"),
      r = c("1", "2", "4", "19", "22")
    ),
    row.names = c(1L, 4L, 2L, 5L, 3L),
    class = "data.frame"
  )
  got <- wb$worksheets[[1]]$sheet_data$row_attr[1:5, c("customHeight", "ht", "r")]
  expect_equal(got, exp)

  expect_warning(
    wb$add_worksheet()$remove_row_heights(rows = 1:3),
    "There are no initialized rows on this sheet"
  )

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = mtcars)$
    set_row_heights(rows = 5:15, hidden = TRUE)

  exp <- structure(
    c(22L, `1` = 11L),
    dim = 2L,
    dimnames = structure(
      list(
        c("", "1")
      ),
      names = ""
    ),
    class = "table"
  )
  got <- table(wb$worksheets[[1]]$sheet_data$row_attr$hidden)

  expect_equal(got, exp)

})

test_that("set and remove row heights work (pt2)", {

  rows <- c(99999, 100000, 100001)

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = 1:3, dims = "A99999:A100001")$
    set_row_heights(
      rows = rows,
      heights = c(24, 28, 32)
    )

  exp <- c("99999", "100000", "100001")
  got <- wb$worksheets[[1]]$sheet_data$row_attr$r
  expect_equal(got, exp)

  wb$remove_row_heights(rows = rows)

})

test_that("add_drawing works", {

  skip_if_not_installed("rvg")
  skip_if_not_installed("ggplot2")

  tmp <- tempfile(fileext = "drawing.xml")

  ## rvg example
  rvg::dml_xlsx(file =  tmp)
  print(
    ggplot2::ggplot(
      data = iris,
      mapping = ggplot2::aes(x = Sepal.Length, y = Petal.Width)) +
      ggplot2::geom_point() +
      ggplot2::theme_minimal(base_family = "sans", base_size = 18)
  )
  dev.off()

  wb <- wb_workbook()$
    add_worksheet()$
    add_drawing(xml = tmp)$
    add_drawing(xml = tmp, dims = "A1:H10")$
    add_drawing(xml = tmp, dims = "L1")$
    add_drawing(xml = tmp, dims = NULL)$
    add_drawing(xml = tmp, dims = "L19")

  expect_length(wb$drawings, 1L)

  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")

  expect_silent(wb$add_image(file = img))

  skip_if_not_installed("rvg", minimum_version = "0.4.1")

  tmp <- tempfile(fileext = ".xml")

  rvg::dml_xlsx(file = tmp, width = 6, height = 5, offx = 0, offy = 0)
  print(
    ggplot2::ggplot(
      ggplot2::faithfuld, ggplot2::aes(waiting, eruptions, fill = density)
    ) +
      ggplot2::geom_raster() +
      ggplot2::scale_fill_viridis_c()
  )
  dev.off()

  wb <- wb_workbook()$
    add_worksheet("raster")$
    add_drawing(xml = tmp, dims = "A1")

  expect_equal(length(wb$drawings_rels[[1]]), 2L)
  expect_equal(length(wb$media), 2L)

  unlink(tmp, recursive = TRUE)

})

test_that("add_drawing works (pt2)", {

  skip_if_not_installed("mschart")

  # write data starting at B2
  wb <- wb_workbook()$add_worksheet()$
    add_data(x = mtcars, dims = "B2")$
    add_data(x = data.frame(name = rownames(mtcars)), dims = "A2")

  # create wb_data object this will tell this mschart from this PR to create a file corresponding to openxlsx2
  dat <- wb_data(wb, 1)
  expect_equal(c(32L, 12L), dim(dat))

  dat <- wb_data(wb, 1, dims = "A2:G6")

  exp <- structure(
    list(
      name = c("Mazda RX4", "Mazda RX4 Wag", "Datsun 710", "Hornet 4 Drive"),
      mpg = c(21, 21, 22.8, 21.4),
      cyl = c(6, 6, 4, 6),
      disp = c(160, 160, 108, 258),
      hp = c(110, 110, 93, 110),
      drat = c(3.9, 3.9, 3.85, 3.08),
      wt = c(2.62, 2.875, 2.32, 3.215)
    ),
    row.names = 3:6,
    class = c("wb_data", "data.frame"),
    dims = structure(
      list(
        A = c("A2", "A3", "A4", "A5", "A6"),
        B = c("B2", "B3", "B4", "B5", "B6"),
        C = c("C2", "C3", "C4", "C5", "C6"),
        D = c("D2", "D3", "D4", "D5", "D6"),
        E = c("E2", "E3", "E4", "E5", "E6"),
        F = c("F2", "F3", "F4", "F5", "F6"),
        G = c("G2", "G3", "G4", "G5", "G6")
      ),
      row.names = 2:6,
      class = "data.frame"),
    sheet = "Sheet 1")

  expect_equal(exp, dat)

  # call ms_scatterplot
  scatter_plot <- mschart::ms_scatterchart(
    data = dat,
    x = "mpg",
    y = c("disp", "hp"),
    labels = c("disp", "hp")
  )

  # add the scatterplots to the data
  wb$add_mschart(dims = "F4:L20", graph = scatter_plot)

  expect_equal(NROW(wb$charts), 1L)

  chart_01 <- mschart::ms_linechart(
    data = mschart::us_indus_prod,
    x = "date", y = "value",
    group = "type"
  )

  wb$add_worksheet()
  wb$add_mschart(dims = "F4:L20", graph = chart_01)

  exp <- list(
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart1.xml\"/>",
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart2.xml\"/>"
  )
  got <- wb$drawings_rels
  expect_equal(got, exp)


  # write data starting at B2
  wb <- wb_workbook()$
    add_worksheet()$add_data(x = mtcars)$
    add_worksheet()$add_data(x = mtcars)$
    add_worksheet()$add_data(x = mtcars)$
    add_worksheet()$add_data(x = mtcars)$
    add_mschart(dims = "F4:L20", 2, graph = chart_01)$
    add_mschart(dims = "F4:L20", 3, graph = chart_01)

  exp <- list(
    character(0),
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing1.xml\"/>",
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing2.xml\"/>",
    character(0)
  )
  got <- wb$worksheets_rels
  expect_equal(got, exp)

  ## write different anchors
  wb <- wb_workbook()$
    add_worksheet()$add_data(x = mtcars)

  scatter_plot <- mschart::ms_scatterchart(
    data = wb_data(wb),
    x = "mpg",
    y = c("disp", "hp")
  )

  wb$
    add_mschart(graph = scatter_plot)$
    add_mschart(dims = "A1", graph = scatter_plot)$
    add_mschart(dims = "F4:L20", graph = scatter_plot)

  drawings <- as.character(wb$drawings)
  expect_match(drawings, "absoluteAnchor")
  expect_match(drawings, "oneCellAnchor")
  expect_match(drawings, "twoCellAnchor")

})

test_that("add_chartsheet works", {

  skip_if_not_installed("mschart")

  wb <- wb_workbook()$
    add_worksheet("A & B")$
    add_data(x = mtcars)$
    add_chartsheet(tab_colour = "red")

  dat <- wb_data(wb, 1, dims = "A1:E6")

  # call ms_scatterplot
  data_plot <- mschart::ms_scatterchart(
    data = dat,
    x = "mpg",
    y = c("disp", "hp"),
    labels = c("disp", "hp")
  )

  wb$add_mschart(graph = data_plot)

  expect_equal(nrow(wb$charts), 1)

  expect_match(wb$charts$chart, "A &amp; B")

  expect_true(wb$is_chartsheet[[2]])

  # add new worksheet and replace chart on chartsheet
  wb$add_worksheet()$add_data(x = mtcars)
  dat <- wb_data(wb, dims = "A1:E1;A7:E15")
  data_plot <- mschart::ms_scatterchart(
    data = dat,
    x = "mpg",
    y = c("disp", "hp"),
    labels = c("disp", "hp")
  )
  wb$add_mschart(sheet = 2, graph = data_plot)

  expect_equal(nrow(wb$charts), 2L)

  exp <- "xdr:absoluteAnchor"
  got <- xml_node_name(unlist(wb$drawings), "xdr:wsDr")
  expect_equal(got, exp)

})

test_that("encharter charts work", {

  skip_if_not_installed("encharter")

  ## two datasets
  df_bar <- data.frame(
    Month = month.abb,
    Revenue = c(200, 220, 210, 250, 280, 300, 320, 310, 340, 360, 380, 400),
    Growth = c(0, 0.1, -0.04, 0.19, 0.12, 0.07, 0.06, -0.03, 0.1, 0.06, 0.05, 0.05)
  )

  df_wf <- data.frame(
    Label = c("Gross Revenue", "COGS", "OpEx", "Tax", "Net Income"),
    Value = c(1000, -400, -200, -100, 300),
    stringsAsFactors = FALSE
  )

  ## two charts
  bar_chart <- encharter::ec("barChart")$
    add_series(
      name   = "Data!$B$1",
      label  = "Data!$A$2:$A$13",
      data   = "Data!$B$2:$B$13"
    )

  wf_chart <- encharter::ec("waterfall")$
    add_series(
      name   = "",
      label  = "WaterfallData!$A$2:$A$6",
      data   = "WaterfallData!$B$2:$B$6"
    )

  wb <- wb_workbook()
  # add first chart
  wb <- wb_add_worksheet(wb, sheet = "Data")
  wb <- wb_add_data(wb, sheet = "Data", x = df_bar)
  wb <- wb_add_encharter(wb, sheet = "Data", graph = bar_chart)
  ## add second chart
  wb <- wb_add_worksheet(wb, sheet = "WaterfallData")
  expect_equal(wb$validate_sheet(current_sheet()), 2)
  wb <- wb_add_data(wb, sheet = "WaterfallData", x = df_wf)
  wb <- wb_add_encharter(wb, graph = wf_chart)

  expect_equal(nrow(wb$charts), 1L)

  ## add the second chart it a second time
  wb <- wb_add_worksheet(wb)
  expect_equal(wb$validate_sheet(current_sheet()), 3)
  wb <- wb_add_encharter(wb, graph = wf_chart)

  expect_equal(nrow(wb$charts), 2L)

  ## and a third time
  wb <- wb_add_chartsheet(wb)
  expect_equal(wb$validate_sheet(current_sheet()), 4)
  wb <- wb_add_encharter(wb, graph = wf_chart)

  expect_equal(nrow(wb$charts), 3L)
  expect_equal(sum(nzchar(wb$charts$chart)), 1)

  ## and now the bar chart
  wb <- wb_add_chartsheet(wb)
  expect_equal(wb$validate_sheet(current_sheet()), 5)
  wb <- wb_add_encharter(wb, graph = bar_chart)

  expect_equal(nrow(wb$charts), 3L)
  expect_equal(sum(nzchar(wb$charts$chart)), 2)

})

test_that("multiple charts on a sheet work as expected", {

  skip_if_not_installed("mschart")

  ## Add mschart to worksheet (adds data and chart)
  scatter <- mschart::ms_scatterchart(
    data = iris,
    x = "Sepal.Length",
    y = "Sepal.Width",
    group = "Species"
  )
  scatter <- mschart::chart_settings(scatter, scatterstyle = "marker")

  wb <- wb_workbook()$
    add_worksheet()$
    add_mschart(dims = "F4:L20", graph = scatter)$
    add_mschart(dims = "F24:L40", graph = scatter)$
    add_worksheet()$
    add_mschart(dims = "F4:L20", graph = scatter)$
    add_mschart(dims = "F24:L40", graph = scatter)

  exp <- c(TRUE, TRUE)
  got <- grepl(pattern = "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\"/>", wb$drawings)
  expect_equal(got, exp)

  got <- grepl(pattern = "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId2\"/>", wb$drawings)
  expect_equal(got, exp)

})

test_that("various image functions work as expected", {

  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")

  wb <- wb_workbook()$
    add_worksheet()$
    add_image(file = img, width = 6, height = 5, dims = NULL)$
    add_worksheet()$
    add_image(dims = "B2", file = img, row_offset = 90000, col_offset = 90000)$
    add_worksheet()$
    add_image(dims = "B2:K8", file = img)

  exp <- c("xdr:absoluteAnchor", "xdr:oneCellAnchor", "xdr:twoCellAnchor")
  got <- xml_node_name(wb$drawings, level1 = "xdr:wsDr")
  expect_equal(got, exp)

  exp <- "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>90000</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>90000</xdr:rowOff></xdr:from>"
  got <- xml_node(wb$drawings[[2]], "xdr:wsDr", "xdr:oneCellAnchor", "xdr:from")
  expect_equal(got, exp)

  exp <- "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
  got <- xml_node(wb$drawings[[3]], "xdr:wsDr", "xdr:twoCellAnchor", "xdr:from")
  expect_equal(got, exp)

  exp <- "<xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
  got <- xml_node(wb$drawings[[3]], "xdr:wsDr", "xdr:twoCellAnchor", "xdr:to")
  expect_equal(got, exp)

  expect_warning(
    wb$add_worksheet()$add_image(file = img, width = 6, height = 5, dims = NULL, start_row = 2, start_col = 2),
    "'start_col/start_row' is deprecated."
  )

})

test_that("image relships work with comment", {

  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")

  c1 <- wb_comment(text = "this is a comment", author = "", visible = TRUE)
  wb$add_comment(dims = "B12", comment = c1)

  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")

  wb$add_image("Sheet 1", dims = "C5", file = img, width = 6, height = 5)

  exp <- "<drawing r:id=\"rId3\"/>"
  got <- wb$worksheets[[1]]$drawing
  expect_equal(got, exp)

})

test_that("start_col/start_row works as expected", {
  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  expect_warning(wb <- wb_workbook()$add_worksheet()$add_image(file = img, start_row = 5), "'start_col/start_row' is deprecated.")

  exp <- "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
  got <- xml_node(wb$drawings[[1]], "xdr:wsDr", "xdr:oneCellAnchor", "xdr:from")
  expect_equal(got, exp)

  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  expect_warning(wb <- wb_workbook()$add_worksheet()$add_image(file = img, start_row = 5), "'start_col/start_row' is deprecated.")

  exp <- "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
  got <- xml_node(wb$drawings[[1]], "xdr:wsDr", "xdr:oneCellAnchor", "xdr:from")
  expect_equal(got, exp)


  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  expect_warning(wb <- wb_workbook()$add_worksheet()$add_image(file = img, start_col = 5), "'start_col/start_row' is deprecated.")

  exp <- "<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
  got <- xml_node(wb$drawings[[1]], "xdr:wsDr", "xdr:oneCellAnchor", "xdr:from")
  expect_equal(got, exp)

  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  expect_warning(wb <- wb_workbook()$add_worksheet()$add_image(file = img, start_col = 5), "'start_col/start_row' is deprecated.")

  exp <- "<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
  got <- xml_node(wb$drawings[[1]], "xdr:wsDr", "xdr:oneCellAnchor", "xdr:from")
  expect_equal(got, exp)


  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  expect_warning(wb <- wb_workbook()$add_worksheet()$add_image(file = img, start_col = 5, start_row = 5), "'start_col/start_row' is deprecated.")

  exp <- "<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
  got <- xml_node(wb$drawings[[1]], "xdr:wsDr", "xdr:oneCellAnchor", "xdr:from")
  expect_equal(got, exp)


  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  expect_warning(wb <- wb_workbook()$add_worksheet()$add_image(file = img, start_col = 5, start_row = 5), "'start_col/start_row' is deprecated.")

  exp <- "<xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
  got <- xml_node(wb$drawings[[1]], "xdr:wsDr", "xdr:oneCellAnchor", "xdr:from")
  expect_equal(got, exp)
})

test_that("workbook themes work", {

  wb <- wb_workbook()$add_worksheet()
  exp <- "Aptos Narrow"
  got <- wb$get_base_font()$name$val
  expect_equal(got, exp)

  wb <- wb_workbook(theme = "Office 2013 - 2022 Theme")$add_worksheet()
  exp <- "Calibri"
  got <- wb$get_base_font()$name$val
  expect_equal(got, exp)

  wb <- wb_workbook(theme = "Old Office Theme")$add_worksheet()
  exp <- "Calibri"
  got <- wb$get_base_font()$name$val
  expect_equal(got, exp)

  wb <- wb_workbook(theme = 1)$add_worksheet()
  exp <- "Rockwell"
  got <- wb$get_base_font()$name$val
  expect_equal(got, exp)

  expect_message(
    wb <- wb_workbook(theme = "Foo")$add_worksheet(),
    "theme Foo not found falling back to default theme"
  )
  exp <- "Aptos Narrow"
  got <- wb$get_base_font()$name$val
  expect_equal(got, exp)

})

test_that("changing sheet names works with named regions", {

  filename <- testfile_path("namedRegions2.xlsx")
  wb <- wb_load(filename)

  wb$set_sheet_names("Sheet1", "new name")
  wb$set_sheet_names("Sheet with space", "Sheet_without_space")

  exp <- c(
    "<definedName name=\"barref\" localSheetId=\"0\">'Sheet_without_space'!$B$4</definedName>",
    "<definedName name=\"barref\" localSheetId=\"1\">'new name'!$B$4</definedName>"
  )
  got <- wb$workbook$definedNames[seq_len(2)]
  expect_equal(got, exp)

})

test_that("numfmt in pivot tables works", {

  ## example code
  df <- data.frame(
    Plant = c("A", "C", "C", "B", "B", "C", "C", "C", "A", "C"),
    Location = c("E", "F", "E", "E", "F", "E", "E", "G", "E", "F"),
    Status = c("good", "good", "good", "good", "good", "good", "good", "good", "good", "bad"),
    Units = c(0.95, 0.95, 0.95, 0.95, 0.89, 0.89, 0.94, 0.94, 0.9, 0.9),
    stringsAsFactors = FALSE
  )

  ## Create the workbook and the pivot table
  wb <- wb_workbook()$
    add_worksheet("Data")$
    add_data(x = df, start_col = 1, start_row = 2)

  df <- wb_data(wb, 1, dims = "A2:D10")
  wb$
    add_pivot_table(df, dims = "A3", rows = "Plant",
                    filter = c("Location", "Status"), data = "Units")$
    add_pivot_table(df, dims = "A3", rows = "Plant",
                    filter = c("Location", "Status"), data = "Units",
                    params = list(numfmts = c(formatCode = "#,###0"), sort_row = "ascending"))$
    add_pivot_table(df, dims = "A3", rows = "Plant",
                    filter = c("Location", "Status"), data = "Units",
                    params = list(numfmts = c(numfmt = 10), sort_row = "descending"))

  exp <- c(
    "<dataField name=\"Sum of Units\" fld=\"3\" baseField=\"0\" baseItem=\"0\"/>",
    "<dataField name=\"Sum of Units\" fld=\"3\" baseField=\"0\" baseItem=\"0\" numFmtId=\"165\"/>",
    "<dataField name=\"Sum of Units\" fld=\"3\" baseField=\"0\" baseItem=\"0\" numFmtId=\"10\"/>"
  )
  got <- xml_node(wb$pivotTables, "pivotTableDefinition", "dataFields", "dataField")
  expect_equal(got, exp)

  ## sort by column and row
  df <- mtcars

  ## Create the workbook and the pivot table
  wb <- wb_workbook()$
    add_worksheet("Data")$
    add_data(x = df, start_col = 1, start_row = 2)

  df <- wb_data(wb)
  wb$add_pivot_table(df, dims = "A3", rows = "cyl", cols = "gear",
                     data = c("vs", "am"), params = list(sort_row = 1, sort_col = -2))

  wb$add_pivot_table(df, dims = "A3", rows = "gear",
                     filter = c("cyl"), data = c("vs", "am"),
                     params = list(sort_row = "descending"))


  exp <- c(
    "<pivotField axis=\"axisRow\" showAll=\"0\" sortType=\"ascending\"><items count=\"4\"><item x=\"1\"/><item x=\"0\"/><item x=\"2\"/><item t=\"default\"/></items><autoSortScope><pivotArea dataOnly=\"0\" outline=\"0\" fieldPosition=\"0\"><references count=\"1\"><reference field=\"4294967294\" count=\"1\" selected=\"0\"><x v=\"0\"/></reference></references></pivotArea></autoSortScope></pivotField>",
    "<pivotField axis=\"axisCol\" showAll=\"0\" sortType=\"descending\"><items count=\"4\"><item x=\"1\"/><item x=\"0\"/><item x=\"2\"/><item t=\"default\"/></items><autoSortScope><pivotArea dataOnly=\"0\" outline=\"0\" fieldPosition=\"0\"><references count=\"1\"><reference field=\"4294967294\" count=\"1\" selected=\"0\"><x v=\"1\"/></reference></references></pivotArea></autoSortScope></pivotField>"
  )
  got <- xml_node(wb$pivotTables[1], "pivotTableDefinition", "pivotFields", "pivotField")[c(2, 10)]
  expect_equal(got, exp)

  expect_warning(
    wb$add_pivot_table(df, dims = "A3", rows = "cyl", cols = "gear",
                       data = c("vs", "am"), params = list(sort_row = 1, sort_col = -7)),
    "invalid sort position found"
  )

  expect_error(
    wb$add_pivot_table(df, dims = "A3", rows = "cyl", cols = "gear",
                       data = c("vs", "am"),
                       params = list(numfmts = c(numfmt = 10))),
    "length of numfmts and data does not match"
  )

  ### add sortType only to those pivot fields that are sorted

  ## sort by column and row
  df <- mtcars

  ## Create the workbook and the pivot table
  wb <- wb_workbook()$
    add_worksheet("Data")$
    add_data(x = df, start_col = 1, start_row = 2)

  df <- wb_data(wb)
  wb$add_pivot_table(
    df,
    dims = "A3",
    rows = c("cyl", "am"),
    cols = c("gear", "carb"),
    data = c("disp", "mpg"),
    params = list(sort_row = 1,
                  sort_col = -2)
  )

  exp <- c("", "ascending", "", "", "", "", "", "", "", "descending", "")
  got <- rbindlist(xml_attr(wb$pivotTables, "pivotTableDefinition", "pivotFields", "pivotField"))$sortType
  expect_equal(got, exp)

})

test_that("sort_item with pivot tables works", {

wb <- wb_workbook()$add_worksheet()$add_data(x = mtcars)

df <- wb_data(wb, sheet = 1)

expect_silent(
  wb_add_pivot_table(wb, df, dims = "A3",
                     filter = "am", rows = "cyl", cols = "gear", data = "disp",
                     params = list(sort_item = list(gear = c(3, 2, 1)))
  )
)

expect_warning(
  wb_add_pivot_table(wb, df, dims = "A3",
                     filter = "am", rows = "cyl", cols = "gear", data = "disp",
                     params = list(sort_item = list(gear = seq_len(4)))
  ),
  "Length of sort order for 'gear' does not match required length. Is 4, needs 3."
)

})

test_that("wbWorkbook print works", {

  wb <- wb_workbook()$
    add_worksheet("Sheet 1")$
    add_worksheet("Sheet 1 (1)")$
    add_worksheet("Sheet & NoSheet")

  exp <- c("A Workbook object.",
           " ",
           "Worksheets:",
           " Sheets: Sheet 1, Sheet 1 (1), Sheet & NoSheet ",
           " Write order: 1, 2, 3 ")
  got <- capture.output(wb)
  expect_equal(got, exp)

})

test_that("genBaseWorkbook() works", {

  # kinda superfluous. if it wouldn't work openxlsx2 would be broken

  exp <- c(
    "fileVersion", "fileSharing", "workbookPr", "alternateContent",
    "revisionPtr", "absPath", "workbookProtection", "bookViews",
    "sheets", "functionGroups", "externalReferences", "definedNames",
    "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
    "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects",
    "extLst"
  )
  expect_equal(
    names(genBaseWorkbook()),
    exp
  )

})

test_that("subsetting wb_data() works", {

  wb <- wb_workbook()$
    add_worksheet()$
    add_data(x = head(esoph, 3))

  df1 <- wb_data(wb)

  exp <- data.frame(alcgp = rep("0-39g/day", 3), stringsAsFactors = FALSE)
  got <- df1[, 2, drop = FALSE]
  expect_equal(exp, got, ignore_attr = TRUE)

  exp <- rep("0-39g/day", 3)
  got <- unclass(df1[, 2])
  expect_equal(got, exp)

  exp <- structure(
    list(
      agegp = c("25-34", "25-34"),
      alcgp = c("0-39g/day", "0-39g/day")
    ),
    row.names = 2:3,
    dims = structure(
      list(
        A = c("A1", "A2", "A3"),
        B = c("B1", "B2", "B3")
      ),
      row.names = c(NA, 3L),
      class = "data.frame"),
    sheet = "Sheet 1"
  )
  got <- unclass(df1[1:2, 1:2])
  expect_equal(got, exp)

  expect_null(attributes(df1[c("agegp")]))

  exp <- list(
    names = "agegp",
    row.names = 2:4,
    class = c("wb_data", "data.frame"),
    dims = structure(
      list(A = c("A1", "A2", "A3", "A4")),
      row.names = c(NA, 4L),
      class = "data.frame"
    ),
    sheet = "Sheet 1"
  )
  got <- attributes(df1[c("agegp"), drop = FALSE])
  expect_equal(got, exp)

  exp <- list(
    names = c("alcgp", "tobgp", "ncases"),
    row.names = 2:4,
    class = c("wb_data", "data.frame"),
    dims = structure(
      list(
        B = c("B1", "B2", "B3", "B4"),
        C = c("C1", "C2", "C3", "C4"),
        D = c("D1", "D2", "D3", "D4")
      ),
      row.names = c(NA, 4L),
      class = "data.frame"
    ),
    sheet = "Sheet 1"
  )
  got <- attributes(df1[c("alcgp", "tobgp", "ncases")])
  expect_equal(got, exp)

  exp <- list(
    names = c("agegp", "alcgp", "tobgp", "ncases", "ncontrols"),
    row.names = 3:4,
    class = c("wb_data", "data.frame"),
    dims = structure(
      list(
        A = c("A1", "A3", "A4"),
        B = c("B1", "B3", "B4"),
        C = c("C1", "C3", "C4"),
        D = c("D1", "D3", "D4"),
        E = c("E1", "E3", "E4")
      ),
      row.names = c(1L, 3L, 4L),
      class = "data.frame"
    ),
    sheet = "Sheet 1"
  )
  got <- attributes(df1[-1, ])
  expect_equal(got, exp)

  exp <- list(
    names = c("agegp", "alcgp", "tobgp", "ncases", "ncontrols"),
    row.names = 2:3,
    class = c("wb_data", "data.frame"),
    dims = structure(
      list(
        A = c("A1", "A2", "A3"),
        B = c("B1", "B2", "B3"),
        C = c("C1", "C2", "C3"),
        D = c("D1", "D2", "D3"),
        E = c("E1", "E2", "E3")
      ),
      row.names = c(NA, 3L),
      class = "data.frame"
    ),
    sheet = "Sheet 1")
  got <- attributes(df1[-nrow(df1), ])
  expect_equal(got, exp)

})

test_that("adding mips section works", {

  # helper function to mock a mips section
  create_fake_mips <- function() {
    guid <- st_guid()
    lid  <- tolower(gsub("[{}]", "", guid))

    mips_xml <- sprintf(
      '<property fmtid="%s" pid="2" name="MSIP_Label_%s_Enabled">
      <vt:lpwstr>true</vt:lpwstr>
    </property>
    <property fmtid="%s" pid="3" name="MSIP_Label_%s_SetDate">
      <vt:lpwstr>2024-04-07T14:27:12Z</vt:lpwstr>
    </property>
    <property fmtid="%s" pid="4" name="MSIP_Label_%s_Method">
      <vt:lpwstr>Privileged</vt:lpwstr>
    </property>
    <property fmtid="%s" pid="5" name="MSIP_Label_%s_Name">
      <vt:lpwstr>General</vt:lpwstr>
    </property>
    <property fmtid="%s" pid="6" name="MSIP_Label_%s_SiteId">
      <vt:lpwstr>%s</vt:lpwstr>
    </property>
    <property fmtid="%s" pid="7" name="MSIP_Label_%s_ActionId">
      <vt:lpwstr>%s</vt:lpwstr>
    </property>
    <property fmtid="%s" pid="8" name="MSIP_Label_%s_ContentBits">
      <vt:lpwstr>0</vt:lpwstr>
    </property>',
      guid, lid,
      guid, lid,
      guid, lid,
      guid, lid,
      guid, lid, lid,
      guid, lid, lid,
      guid, lid
    )
    read_xml(mips_xml, pointer = FALSE)
  }

  fmips <- create_fake_mips()

  wb <- wb_workbook()$add_worksheet()$add_mips(xml = fmips)

  expect_message(wb_get_mips(wb, quiet = FALSE), "Found MIPS section: General")

  expect_equal(fmips, wb$get_mips())

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb$save(tmp)

  expect_equal(fmips, wb_load(tmp)$get_mips())

  wb <- wb_load(tmp)

  wb$add_mips(xml = fmips)
  expect_equal(fmips, wb$get_mips())


  op <- options("openxlsx2.mips_xml_string" = fmips)
  on.exit(options(op), add = TRUE)

  wb <- wb_workbook()$add_worksheet()$add_mips(xml = fmips)

  wb <- wb_workbook()$add_worksheet()$add_mips()
  expect_equal(fmips, wb$get_mips())


  wb <- wb_workbook()$
    add_worksheet()$
    set_properties(
      custom = list(
        Software    = "openxlsx2",
        Version     = 1.5,
        ReleaseDate = as.Date("2024-03-26"),
        CRAN        = TRUE,
        DEV         = FALSE
      )
    )

  wb <- wb_workbook()$add_worksheet()$
    set_properties(
      custom = list(int     = 1L)
    )
  expect_silent(wb$add_mips())

  exp <- "3"
  got <- rbindlist(xml_attr(wb$get_mips(single_xml = FALSE)[1], "property"))$pid
  expect_equal(got, exp)

})

test_that("handling mips in docMetadata works", {
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  xml <- '<clbl:labelList xmlns:clbl=\"http://schemas.microsoft.com/office/2020/mipLabelMetadata\"><clbl:label foo="bar"/></clbl:labelList>'
  wb <- wb_workbook()$add_worksheet()$add_mips(xml = xml)
  wb$docMetadata
  wb$save(tmp)
  rm(wb)

  wb <- wb_load(tmp)
  expect_equal(xml, wb$docMetadata)
})

test_that("using and removing secondary bookviews works", {
  wb <- wb_workbook()$add_worksheet()

  # set the first and second bookview (horizontal split)
  wb$set_bookview(window_height = 17600, window_width = 15120, x_window = 15120, y_window = 760)
  wb$set_bookview(window_height = 17600, window_width = 15040, x_window = 0, y_window = 760, view = 2)

  exp <- structure(
    list(windowHeight = c("17600", "17600"), windowWidth = c("15120", "15040"),
         xWindow = c("15120", "0"), yWindow = c("760", "760")),
    row.names = c(NA, 2L), class = "data.frame")
  got <- wb$get_bookview()
  expect_equal(got, exp)

  # remove the first view
  exp <- structure(
    list(windowHeight = c("17600"), windowWidth = c("15040"),
         xWindow = c("0"), yWindow = c("760")),
    row.names = c(NA, 1L), class = "data.frame")
  got <- wb_remove_bookview(wb, view = 1)$get_bookview()
  expect_equal(got, exp)

  # keep only the first view
  exp <- structure(
    list(windowHeight = c("17600"), windowWidth = c("15120"),
         xWindow = c("15120"), yWindow = c("760")),
    row.names = c(NA, 1L), class = "data.frame")
  got <- wb_remove_bookview(wb, view = -1)$get_bookview()
  expect_equal(got, exp)

  wb <- wb_workbook()$add_worksheet()
  exp <- structure(list(), row.names = c(NA, 1L), names = character(0), class = "data.frame")
  got <- wb_remove_bookview(wb, view = 1)$get_bookview()
  expect_equal(got, exp)

  expect_error(
    wb <- wb_workbook()$add_worksheet()$set_bookview(view = 3),
    "There is more than one workbook view missing. Available: 1. Requested: 3"
  )

})

test_that("finalize works", {
  fl <- system.file("extdata", "openxlsx2_example.xlsx", package = "openxlsx2")
  wb <- wb_load(file = fl)

  tmpstr <- wb$tmpDir
  expect_true(dir.exists(tmpstr))
  rm(wb)
  gc()
  expect_false(dir.exists(tmpstr))
})

test_that("pivot tables with formulas work", {
  wb <- wb_workbook()$add_worksheet()$add_data(x = mtcars)

  df <- wb_data(wb, sheet = 1)

  wb <- wb_add_pivot_table(
      wb,
      df,
      dims = "A3",
      cols = NULL,
      rows = "vs",
      # For this case, the formula must return a single value
      data = c("disp", "cyl", "=cyl/disp" = "Field1", "=Field1 * _xlfn.MAX(am)" = "Rand"),
      params = list(
        numfmts = c(
          formatCode = c("#,##0.0"),
          formatCode = c("#,##0.0"),
          formatCode = c("0.0%"),
          formatCode = c("0.0%")
        )
      )
    )

  expect_true(grepl("_xlfn.MAX", wb$pivotDefinitions))

})

test_that("pivot tables downfill works", {
  wb <- wb_workbook()$add_worksheet("Pivot Examples")$add_data(x = mtcars)
  df <- wb_data(wb, sheet = 1)
  wb$add_pivot_table(
    df,
    dims = "B2",
    rows = c("cyl", "vs"),
    data = "mpg",
    params = list(compact = FALSE, downfill = TRUE)
  )
  expect_true(grepl("fillDownLabels", wb$pivotTables))
})

test_that("pivot tables downfill works (pt2)", {
  wb <- wb_workbook()$add_worksheet("Pivot Examples")$add_data(x = mtcars)
  df <- wb_data(wb, sheet = 1)
  wb$add_pivot_table(
    df,
    dims = "B2",
    rows = c("cyl", "vs"),
    data = "mpg",
    params = list(compact = FALSE, downfill = TRUE)
  )
  expect_true(grepl("fillDownLabels", wb$pivotTables))
})

test_that("workbook part: disabling subtotals works", {

  wb <- wb_workbook()$add_worksheet()$add_data(x = mtcars)
  pt <- wb_data(wb)

  # so how am I supposed to order this?
  wb$
    add_pivot_table(
      pt,
      cols = c("am", "carb"),
      data = "disp",
      params = list(
        subtotal_top = FALSE,
        default_subtotal = FALSE,
        rowGrandTotals = FALSE,
        colGrandTotals = FALSE,
        compact = FALSE,
        compact_data = FALSE,
        outline = FALSE
      )
    )

  expect_true(grepl("subtotalTop=\"0\"", wb$pivotTables))
  expect_true(grepl("defaultSubtotal=\"0\"", wb$pivotTables))

})

test_that("data caption works", {

  wb <- wb_workbook()$add_worksheet("DataSheet")$add_data(x = mtcars)

  df <- wb_data(wb, sheet = "DataSheet")

  wb$add_pivot_table(
    df,
    dims = "A3",
    rows = "cyl",
    cols = "gear",
    data = c("disp", "hp"),
    params = list(
      apply_alignment_formats    = TRUE,
      apply_number_formats       = TRUE,
      apply_border_formats       = TRUE,
      apply_font_formats         = TRUE,
      apply_pattern_formats      = TRUE,
      apply_width_height_formats = TRUE,
      auto_format_id             = 4099,
      data_caption = "My Metrics",      # only in compact_data
      row_header_caption = "Cylinders", # w/o compact_data = FALSE
      col_header_caption = "Gears",     # w/o compact_data = FALSE
      # compact_data = FALSE,
      compact = FALSE
    )
  )

  expect_true(grepl("applyAlignmentFormats=\"1\"", wb$pivotTables))
  expect_true(grepl("applyNumberFormats=\"1\"", wb$pivotTables))
  expect_true(grepl("applyBorderFormats=\"1\"", wb$pivotTables))
  expect_true(grepl("applyFontFormats=\"1\"", wb$pivotTables))
  expect_true(grepl("applyPatternFormats=\"1\"", wb$pivotTables))
  expect_true(grepl("applyWidthHeightFormats=\"1\"", wb$pivotTables))
  expect_true(grepl("autoFormatId=\"4099\"", wb$pivotTables))

  expect_true(grepl("dataCaption=\"My Metrics\"", wb$pivotTables))
  expect_true(grepl("rowHeaderCaption=\"Cylinders\"", wb$pivotTables))
  expect_true(grepl("colHeaderCaption=\"Gears\"", wb$pivotTables))

})

test_that("data caption works (pt2)", {

  wb <- wb_workbook()$add_worksheet("DataSheet")$add_data(x = mtcars)

  df <- wb_data(wb, sheet = "DataSheet")

  wb$add_pivot_table(
    df,
    dims = "A3",
    rows = "cyl",
    cols = "gear",
    data = c("disp", "hp"),
    params = list(
      indent = FALSE,
      show_row_headers = FALSE,
      show_col_headers = FALSE,
      show_row_stripes = FALSE,
      show_col_stripes = FALSE,
      show_last_column = FALSE,
      item_print_titles = FALSE,
      multiple_field_filters = FALSE,
      col_grand_totals = FALSE,
      row_grand_totals = FALSE,
      outline = FALSE,
      outline_data = FALSE
    )
  )


  expect_true(grepl("showRowHeaders=\"0\"", wb$pivotTables))
  expect_true(grepl("showColHeaders=\"0\"", wb$pivotTables))
  expect_true(grepl("showRowStripes=\"0\"", wb$pivotTables))
  expect_true(grepl("showColStripes=\"0\"", wb$pivotTables))
  expect_true(grepl("showLastColumn=\"0\"", wb$pivotTables))
  expect_true(grepl("itemPrintTitles=\"0\"", wb$pivotTables))
  expect_true(grepl("colGrandTotals=\"0\"", wb$pivotTables))
  expect_true(grepl("rowGrandTotals=\"0\"", wb$pivotTables))

})

test_that("standardize warning works", {

  wb <- wb_workbook()$add_worksheet("DataSheet")$add_data(x = mtcars)

  df <- wb_data(wb, sheet = "DataSheet")

  expect_warning(
    wb$add_pivot_table(
      df,
      dims = "A3",
      rows = "cyl",
      cols = "gear",
      data = c("disp", "hp"),
      params = list(
        numfmt = "#.0"
      )
    ),
    "unused arguments"
  )
})

test_that("warn on duplicated names", {

  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb, sheet = 'Sheet name')

  expect_warning(
    wb_add_worksheet(wb, sheet = 'Sheet name'),
    "Fixing: a sheet with name \"Sheet name\" already exists. Creating a unique sheetname"
  )

})

test_that("updating app.xml works", {

  skip_online_checks()
  skip_if_not_installed("encharter")

  df_raw <- data.frame(
    Region = rep(c("North", "South", "East", "West"), each = 5),
    Sales = c(1200, 1500, 1100, 1700, 1400, 2100, 2300, 2200, 2500, 2400,
              3100, 3400, 3200, 3500, 3300, 4100, 4500, 4200, 4700, 4400),
    stringsAsFactors = FALSE
  )

  wb <- wb_workbook()
  wb$add_worksheet("Data&Sheet")
  wb$add_worksheet("AnalysisSheet")
  wb$add_data("Data&Sheet", x = df_raw)
  wb$add_data_table("Data&Sheet", x = df_raw, dims = "A1:B21", table_name = "SalesTable")
  wb$add_named_region(
    name = "TotalSalesRange",
    dims = "B2:B21",
    sheet = "Data&Sheet"
  )

  df_wb <- wb_data(wb, sheet = "Data&Sheet", dims = "A1:B21")
  wb$add_pivot_table(
    x = df_wb,
    sheet = "AnalysisSheet",
    dims = "A3",
    rows = "Region",
    data = "Sales",
    fun = "sum"
  )

  chart <- encharter::ec("line")
  chart$set_chart_title("Regional Sales Trend")
  chart$add_series(
    name = "Data&Sheet!$B$1",
    label = "Data&Sheet!$A$2:$A$21",
    data = "Data&Sheet!$B$2:$B$21"
  )

  wb$add_encharter(graph = chart, sheet = "AnalysisSheet", dims = "D1:K15")

  # 7. Add a dedicated Chartsheet
  wb$add_chartsheet("SalesChartSheet")
  wb$add_encharter(graph = chart, sheet = "SalesChartSheet")
  got <- wb_create_app_xml(wb)

  fl <- testfile_path("test_app.xlsx")
  wb2 <- wb_load(fl)

  expect_equal(got$HeadingPairs, wb2$app$HeadingPairs)
  expect_equal(got$TitlesOfParts, wb2$app$TitlesOfParts)

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  wb$save(tmp)

  wb <- wb_load(tmp)

  expect_equal(wb$app$HeadingPairs, wb2$app$HeadingPairs)
  expect_equal(wb$app$TitlesOfParts, wb2$app$TitlesOfParts)

})

test_that("wb_data() reads a header of several rows", {
  wb <- wb_workbook()$add_worksheet()
  wb$add_data(
    x = matrix(c("A", NA, "B", NA, "x", "y", "x", "y"), nrow = 2, byrow = TRUE),
    col_names = FALSE,
    dims = "B2"
  )
  wb$add_data(x = data.frame(1:2, 3:4, 5:6, 7:8), col_names = FALSE, dims = "B4")

  default <- wb_data(wb, 1, dims = "B2:E5")
  expect_null(attr(default, "header"))
  expect_equal(nrow(attr(default, "dims")), nrow(default) + 1L)

  dat <- wb_data(wb, 1, dims = "B2:E5", header_rows = 2)
  expect_s3_class(dat, "wb_data")
  expect_equal(names(dat), c("A x", "A y", "B x", "B y"))
  expect_equal(unname(unlist(dat[1, ])), c(1, 3, 5, 7))
  expect_equal(nrow(dat), 2L)
  expect_equal(nrow(attr(dat, "dims")), 3L)
  expect_equal(attr(dat, "dims")[1, 1], "B3")
  expect_equal(attr(dat, "dims")[3, 1], "B5")
  expect_equal(dim(attr(dat, "header_dims")), c(2L, 4L))
  expect_equal(attr(dat, "header_dims")[, 1], c("B2", "B3"))
  expect_equal(dim(attr(dat, "header")), c(2L, 4L))
  expect_equal(attr(dat, "header")[, 3], c("B", "x"))
  expect_equal(attr(dat, "header")[, 4], c("B", "y"))

  sub <- dat[2, 3:4]
  expect_equal(nrow(attr(sub, "dims")), 2L)
  expect_equal(dim(attr(sub, "header")), c(2L, 2L))
  expect_equal(dim(attr(sub, "header_dims")), c(2L, 2L))
  expect_equal(names(sub), c("B x", "B y"))

  expect_error(wb_data(wb, 1, dims = "B2:E5", header_rows = 0), "header_rows")
  expect_error(wb_data(wb, 1, dims = "B2:E3", header_rows = 2), "more rows")
  expect_error(wb_data(wb, 1, dims = "B2:E3;B5:E5", header_rows = 2), "single range")
})

test_that("wb_data() returns NULL for a worksheet without data", {
  wb <- wb_workbook()$add_worksheet()

  expect_message(got <- wb_data(wb, dims = "B2:C3"), "contains no data")
  expect_null(got)

  expect_message(got <- wb_data(wb, dims = "B2:C4", header_rows = 2), "contains no data")
  expect_null(got)
})

test_that("wb_data() limits full column and full row dims to the used range", {
  wb <- wb_workbook()$add_worksheet()$add_data(x = mtcars)

  dat <- wb_data(wb, dims = "A:K")
  expect_equal(dim(dat), c(33L, 11L))
  expect_true(all(is.na(dat[33, ])))
  expect_equal(dim(attr(dat, "dims")), c(34L, 11L))
  expect_equal(attr(dat, "dims")[34, 11], "K34")
  expect_equal(attr(dat, "dims_requested"), "A:K")

  dat <- wb_data(wb, dims = "$B:$C")
  expect_equal(dim(attr(dat, "dims")), c(34L, 2L))
  expect_equal(attr(dat, "dims")[1, 1], "B1")

  dat <- wb_data(wb, dims = "1:2")
  expect_equal(dim(attr(dat, "dims")), c(2L, 12L))
  expect_equal(attr(dat, "dims")[2, 12], "L2")
  expect_equal(attr(dat, "dims_requested"), "1:2")

  dat <- wb_data(wb, dims = "A1:K33")
  expect_null(attr(dat, "dims_requested"))

  dat <- wb_data(wb, dims = "1:2", used_range = FALSE)
  expect_equal(dim(attr(dat, "dims")), c(2L, 16384L))
  expect_null(attr(dat, "dims_requested"))

  expect_error(wb_data(wb, dims = "A:K", used_range = NA), "used_range")

  wb$add_pivot_table(wb_data(wb, dims = "A:K"), rows = "cyl", data = "mpg")
  expect_match(wb$pivotDefinitions, '<worksheetSource ref="A:K" sheet="Sheet 1"/>', fixed = TRUE)
  expect_match(wb$pivotDefinitions, 'recordCount="33"', fixed = TRUE)
})

test_that("wb_data() with several header rows is a valid single header object for others", {
  skip_if_not_installed("mschart")

  wb <- wb_workbook()$add_worksheet("S")
  wb$add_data(x = "0-14", col_names = FALSE, dims = "B1")
  wb$add_data(x = matrix(c("Region", "Male", "Female"), nrow = 1), col_names = FALSE, dims = "A2")
  wb$add_data(x = data.frame(c("N", "S"), c(4, 6), c(5, 6)), col_names = FALSE, dims = "A3")
  dat <- wb_data(wb, dims = "A1:C4", header_rows = 2)

  ch <- mschart::ms_barchart(data = dat, x = "Region", y = "0-14 Male")
  wb$add_mschart(dims = "E2:L18", graph = ch)
  xml <- paste(wb$charts$chart, collapse = "")
  expect_match(xml, "<c:f>S!$B$2:$B$2</c:f>", fixed = TRUE)
  expect_match(xml, "<c:f>S!$A$3:$A$4</c:f>", fixed = TRUE)
  expect_match(xml, "<c:f>S!$B$3:$B$4</c:f>", fixed = TRUE)

  expect_error(wb$add_pivot_table(x = dat, rows = "Region", data = "0-14 Male"), "single header row")
})

test_that("invalid sheet arguments throw an error", {

  wb <- wb_workbook()$add_worksheet()

  expect_error(wb_add_data(wb, sheet = NA, x = 1), "whole number sheet index")
  expect_error(wb_add_data(wb, sheet = 1.5, x = 1), "whole number sheet index")
  expect_error(wb_add_data(wb, sheet = integer(), x = 1), "must not be empty")
  expect_silent(wb_add_data(wb, sheet = 1, x = 1))

})

test_that("header and footer reject NaN", {

  wb <- wb_workbook()$add_worksheet()
  expect_error(wb$set_header_footer(header = NaN), "must have length 3")
  expect_silent(wb$set_header_footer(header = NA))

})

test_that("remove_named_region() rejects NA names", {

  wb <- wb_workbook()$add_worksheet()$add_named_region(dims = "A1", name = "nr")
  expect_error(wb$remove_named_region(name = NA), "must be a character vector without NA")
  expect_silent(wb$remove_named_region(name = "nr"))

})

test_that("table names must be non-empty strings", {

  wb <- wb_workbook()$add_worksheet()
  expect_error(wb$add_data_table(x = head(iris), table_name = ""), "single non-empty string")
  expect_error(wb$add_data_table(x = head(iris), table_name = NA_character_), "single non-empty string")
  expect_error(wb$add_data_table(x = head(iris), table_name = c("a", "b")), "single non-empty string")

})

test_that("markup in workbook properties is written as text", {

  props <- list(
    title = "a<b>&c", subject = "x & y", creator = "me & you", keywords = "<k>",
    comments = "c&d \"q\"", category = "c<t", manager = "m&n", company = "<co>"
  )
  wb <- do.call(wb_workbook()$add_worksheet()$set_properties, props)

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)
  wb$save(temp)

  got <- wb_load(temp)$get_properties()
  expect_equal(got[names(props)], unlist(props))

  props_dir <- temp_dir("props")
  on.exit(unlink(props_dir, recursive = TRUE), add = TRUE)
  app <- read_xml(unzip(temp, "docProps/app.xml", exdir = props_dir), pointer = FALSE)
  expect_equal(xml_value(app, "Properties", "Company"), "&lt;co&gt;")
})

test_that("wb_set_header_footer() works", {
  wb <- wb_workbook()

  # Add example data
  wb$add_worksheet("S1")$add_data(x = 1:400)
  wb$set_header_footer(
    sheet = 1,
    header = c("&[Date]", "ALL HEAD CENTER 2", "&[Page] / &[Pages]"),
    footer = c("&[Path]&[File]", NA, "&[Tab]"),
    first_header = c(NA, "Center Header of First Page", NA),
    first_footer = c(NA, "Center Footer of First Page", NA)
  )

  exp <- list(
    oddHeader = list("&amp;D", "ALL HEAD CENTER 2", "&amp;P / &amp;N"),
    oddFooter = list("&amp;Z&amp;F", NULL, "&amp;A"),
    evenHeader = list(),
    evenFooter = list(),
    firstHeader = list(NULL, "Center Header of First Page", NULL),
    firstFooter = list(NULL, "Center Footer of First Page", NULL)
  )
  got <- wb$worksheets[[1]]$headerFooter
  expect_equal(exp, got)

})

test_that("shapes of several drawings on a sheet get unique ids", {

  sp <- function(id) {
    sprintf(paste0(
      "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"%s\" name=\"\"/><xdr:cNvSpPr/></xdr:nvSpPr>",
      "<xdr:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>"
    ), id)
  }
  xml <- paste0(
    "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" ",
    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">",
    "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"914400\" cy=\"914400\"/>",
    "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"1\" name=\"\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>",
    sp(2), sp(3),
    "</xdr:grpSp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"
  )

  wb <- wb_workbook()$add_worksheet()$
    add_drawing(xml = xml, dims = "A1")$
    add_drawing(xml = xml, dims = "D1")$
    add_drawing(xml = xml, dims = "G1")

  ids <- regmatches(wb$drawings[[1]], gregexpr("cNvPr id=\"[0-9]+\"", wb$drawings[[1]]))[[1]]
  expect_equal(length(ids), 9L)
  expect_false(anyDuplicated(ids) > 0)
})

test_that("page setup sets outline summary position, tab color and print titles", {
  wb <- wb_workbook()$
    add_worksheet()$
    set_page_setup(summary_row = "Below", summary_col = "Right", tab_color = wb_color("red"))

  exp <- "<sheetPr><tabColor rgb=\"FFFF0000\"/><outlinePr summaryBelow=\"1\" summaryRight=\"1\"/></sheetPr>"
  got <- wb$worksheets[[1]]$sheetPr
  expect_equal(got, exp)

  wb$set_page_setup(summary_row = "Above", summary_col = "Left", tab_color = "")
  exp <- "<sheetPr><outlinePr summaryBelow=\"0\" summaryRight=\"0\"/></sheetPr>"
  got <- wb$worksheets[[1]]$sheetPr
  expect_equal(got, exp)

  wb <- wb_workbook()$add_worksheet()$set_page_setup(print_title_cols = 1:2)
  exp <- "<definedName localSheetId=\"0\" name=\"_xlnm.Print_Titles\">'Sheet 1'!$A:$B</definedName>"
  got <- wb$workbook$definedNames
  expect_equal(got, exp)

  wb <- wb_workbook()$add_worksheet()$set_page_setup(print_title_rows = 1:2, print_title_cols = 1:2)
  exp <- "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">'Sheet 1'!$A:$B,'Sheet 1'!$1:$2</definedName>"
  got <- wb$workbook$definedNames
  expect_equal(got, exp)

  expect_warning(
    wb$set_page_setup(tab_color = "red"),
    "tab_color should be a wb_color() object",
    fixed = TRUE
  )
})

test_that("pivot items of text that differs only in case are counted once", {

  dat <- data.frame(k = c("ab", "AB", "Ab", "x"), v = 1:4, w = 4:1)
  wb <- wb_workbook()$add_worksheet("Data")$add_data(x = dat)
  df <- wb_data(wb)
  wb$add_pivot_table(df, rows = "k", data = "v")
  wb$add_pivot_table(df, cols = "k", data = "v")
  wb$add_pivot_table(df, rows = "k", data = c("v", "w"), params = list(data_on_rows = TRUE))

  # the position of an item in the field has to exist
  items <- xml_node(wb$pivotDefinitions[1], c("pivotCacheDefinition", "cacheFields", "cacheField", "sharedItems", "s"))
  expect_length(items, 2L)
  expect_length(xml_node(wb$pivotTables[1], "pivotTableDefinition", "rowItems", "i"), 3L)
  expect_length(xml_node(wb$pivotTables[2], "pivotTableDefinition", "colItems", "i"), 3L)
  expect_length(xml_node(wb$pivotTables[3], "pivotTableDefinition", "rowItems", "i"), 8L)

})

test_that("logical pivot fields are written as logical items", {

  dat <- data.frame(k = c(TRUE, FALSE, NA, TRUE), v = 1:4)
  wb <- wb_workbook()$add_worksheet("Data")$add_data(x = dat)
  wb$add_pivot_table(wb_data(wb), rows = "k", data = "v")

  exp <- "<sharedItems containsBlank=\"1\" count=\"3\"><b v=\"1\"/><b v=\"0\"/><m/></sharedItems>"
  got <- xml_node(wb$pivotDefinitions[1], c("pivotCacheDefinition", "cacheFields", "cacheField", "sharedItems"))
  expect_equal(got[1], exp)

})

test_that("a page field with a single item does not allow several items", {

  dat <- data.frame(p = c("a", "b", "a"), r = c("x", "y", "y"), v = 1:3)
  wb <- wb_workbook()$add_worksheet("Data")$add_data(x = dat)
  wb$add_pivot_table(
    wb_data(wb), filter = "p", rows = "r", data = "v",
    params = list(page_item = c(p = "a"), choose = c(r = "x == \"x\""))
  )

  fields <- xml_node(wb$pivotTables[1], "pivotTableDefinition", "pivotFields", "pivotField")
  attrs <- xml_attr(fields, "pivotField")
  expect_false("multipleItemSelectionAllowed" %in% names(attrs[[1]]))
  expect_equal(attrs[[2]][["multipleItemSelectionAllowed"]], "1")

})

test_that("the column items of a pivot table without column fields are written", {

  wb <- wb_workbook()$add_worksheet("Data")$add_data(x = mtcars)
  wb$add_pivot_table(wb_data(wb, 1), rows = "cyl", data = "mpg")
  wb$add_pivot_table(wb_data(wb, 1), rows = "cyl", data = c("mpg", "hp", "wt"))

  # a single column
  exp <- "<colItems count=\"1\"><i/></colItems>"
  got <- xml_node(wb$pivotTables[1], "pivotTableDefinition", "colItems")
  expect_equal(got, exp)

  # one column for each value
  exp <- "<colItems count=\"3\"><i><x/></i><i i=\"1\"><x v=\"1\"/></i><i i=\"2\"><x v=\"2\"/></i></colItems>"
  got <- xml_node(wb$pivotTables[2], "pivotTableDefinition", "colItems")
  expect_equal(got, exp)

})

test_that("media files are not shared between clones and names are unique", {
  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  fl1 <- tempfile(fileext = ".jpg")
  fl2 <- tempfile(fileext = ".jpg")
  tmp <- temp_xlsx()
  on.exit(unlink(c(fl1, fl2, tmp)), add = TRUE)
  file.copy(img, fl1)
  writeBin(c(readBin(img, "raw", file.size(img)), as.raw(0)), fl2)

  wb  <- wb_workbook()$add_worksheet()$add_image(file = img)
  wb1 <- wb_add_image(wb, dims = "D1", file = fl1)
  wb2 <- wb_add_image(wb, dims = "D1", file = fl2)
  expect_equal(file.size(wb1$media[["image2.jpg"]]), file.size(fl1))
  expect_equal(file.size(wb2$media[["image2.jpg"]]), file.size(fl2))

  # a loaded workbook with image2.jpg only
  wb <- wb_workbook()$add_worksheet()$add_image(file = fl1)
  names(wb$media) <- "image2.jpg"
  wb$drawings_rels[[1]] <- gsub("image1.jpg", "image2.jpg", wb$drawings_rels[[1]], fixed = TRUE)
  wb$save(tmp)
  wb <- wb_load(tmp)$add_image(dims = "D1", file = fl2)
  expect_named(wb$media, c("image2.jpg", "image3.jpg"))
})

test_that("cells are sorted by row if row heights were set first", {
  wb <- wb_workbook()$add_worksheet()
  wb$set_row_heights(rows = 1:12, heights = 24)
  wb$add_fill(dims = "A1:C12", color = wb_color("red"))

  cc <- wb$worksheets[[1]]$sheet_data$cc
  expect_type(cc$key, "double")
  expect_equal(unique(cc$row_r), as.character(1:12))

  tmp <- temp_xlsx()
  wb$save(tmp)
  tmp_dir <- tempfile()
  unzip(tmp, files = "xl/worksheets/sheet1.xml", exdir = tmp_dir)
  sheet <- read_xml(file.path(tmp_dir, "xl/worksheets/sheet1.xml"))
  rows <- xml_node(sheet, "worksheet", "sheetData", "row")
  cells <- lapply(rows, function(x) rbindlist(xml_attr(x, "row", "c"))$r)
  expect_equal(cells, lapply(1:12, function(i) paste0(c("A", "B", "C"), i)))
})

test_that("cloned sheet styles keep a numeric key", {
  wb <- wb_workbook()$add_worksheet("a")$add_worksheet("b")
  wb$add_fill(sheet = "a", dims = "A1:C12", color = wb_color("red"))
  wb$clone_sheet_style(from = "a", to = "b")
  wb$add_data(sheet = "b", dims = "A13", x = 1)

  cc <- wb$worksheets[[2]]$sheet_data$cc
  expect_type(cc$key, "double")
  expect_equal(unique(cc$row_r), as.character(1:13))
})
