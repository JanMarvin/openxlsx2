
test_that("Loading loadExample.xlsx", {

  fl <- testfile_path("loadExample.xlsx")
  wb <- wb_load(fl)

  sst <- wb$sharedStrings
  attr(sst, "text") <- NULL

  exp <- structure(
    c(
      "<si><t>Species</t></si>", "<si><t>setosa</t></si>",
      "<si><t>versicolor</t></si>", "<si><t>virginica</t></si>", "<si><t>mpg</t></si>",
      "<si><t>cyl</t></si>", "<si><t>disp</t></si>", "<si><t>hp</t></si>",
      "<si><t>drat</t></si>", "<si><t>wt</t></si>", "<si><t>qsec</t></si>",
      "<si><t>vs</t></si>", "<si><t>am</t></si>", "<si><t>gear</t></si>",
      "<si><t>carb</t></si>", "<si><t>Row Labels</t></si>", "<si><t>Grand Total</t></si>",
      "<si><r><rPr><b/><i/><u/><sz val=\"11\"/><color rgb=\"FFFF0000\"/><rFont val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></rPr><t>Some</t></r><r><rPr><b/><i/><u/><sz val=\"11\"/><color theme=\"4\"/><rFont val=\"Calibri\"/><family val=\"2\"/><scheme val=\"minor\"/></rPr><t xml:space=\"preserve\"> text.</t></r></si>",
      "<si><t>Sepal Length</t></si>", "<si><t>Sepal Width</t></si>",
      "<si><t>Petal Length</t></si>", "<si><t>Petal Width</t></si>",
      "<si><t>IrisSample!A1</t></si>", "<si><t>Irrational_number</t></si>",
      "<si><t>Decimal_fractions</t></si>", "<si><t>IrisSample!A2</t></si>",
      "<si><t>Sum of Sepal Length</t></si>", "<si><t>Sum of Sepal Width</t></si>",
      "<si><t>Sum of Petal Length</t></si>", "<si><t>Sum of Petal Width</t></si>",
      "<si><t>Average of mpg</t></si>", "<si><t>Max of wt</t></si>",
      "<si><t>Min of wt</t></si>"
    ),
    uniqueCount = "33"
  )

  # in r/testthat-helpers.R
  expect_equal(sst, exp)

  expect_warning(wb <- wb_load(xlsx_file = fl), "Use \'file\' instead.")
  expect_warning(df <- wb_to_df(xlsx_file = fl), "Use \'file\' instead.")
})

test_that("Loading multiple pivot tables: loadPivotTables.xlsx works", {

  ## loadPivotTables.xlsx is a file with 3 pivot tables and 2 of them have the same reference data (pivotCacheDefinition)
  fl <- testfile_path("loadPivotTables.xlsx")
  wb <- wb_load(fl)

  # Check that wb is correctly loaded
  sheet_names <- c("iris",
                   "iris_pivot",
                   "penguins",
                   "penguins_pivot1",
                   "penguins_pivot2")

  expect_equal(wb$sheet_names, sheet_names)

  # Check number of 'pivotTables'
  expect_equal(length(wb$pivotTables),
               3)
  # Check number of 'pivotCacheDefinition'
  expect_equal(length(wb$pivotDefinitions),
               2)
})

test_that("Load and saving a file with Threaded Comments works", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  ## loadThreadComment.xlsx is a simple xlsx file that uses Threaded Comment.
  fl <- testfile_path("loadThreadComment.xlsx")
  expect_silent(wb <- wb_load(fl))

  exp <- "<t>[Threaded comment]\n\nYo"
  got <- substr(wb$comments[[1]][[1]]$comment, 1, 25)
  expect_equal(exp, got)

  # Check that wb can be saved without error
  expect_silent(wb_save(wb, file = tmp))
  wb <- wb_load(tmp)

  got <- substr(wb$comments[[1]][[1]]$comment, 1, 25)
  expect_equal(exp, got)

})

test_that("Read and save file with inlineStr", {

  fl <- testfile_path("inlineStr.xlsx")
  wb <- wb_load(fl)
  wb_df <- wb_read(wb)
  attr(wb_df, "tt") <- NULL
  attr(wb_df, "types") <- NULL

  df <- data.frame(
    this = c("is an xlsx file", "written with writexl::write_xlsx"),
    it = c("cannot be read", "with open.xlsx::read.xlsx"),
    stringsAsFactors = FALSE)
  rownames(df) <- c(2L, 3L)

  # compare file imported with inlineStr
  expect_equal(df, wb_df)

  df_read_xlsx <- read_xlsx(fl)
  attr(df_read_xlsx, "tt") <- NULL
  attr(df_read_xlsx, "types") <- NULL

  df_wb_read <- wb_read(fl)
  attr(df_wb_read, "tt") <- NULL
  attr(df_wb_read, "types") <- NULL

  expect_equal(df, df_read_xlsx)
  expect_equal(df, df_wb_read)

  tmp_xlsx <- temp_xlsx()
  on.exit(unlink(tmp_xlsx), add = TRUE)

  # Check that wb can be saved without error and reimported
  expect_identical(tmp_xlsx, wb_save(wb, file = tmp_xlsx)$path)
  wb_df_re <- wb_read(wb_load(tmp_xlsx))
  attr(wb_df_re, "tt") <- NULL
  attr(wb_df_re, "types") <- NULL
  expect_equal(wb_df, wb_df_re)

})

# tests for getChildlessNode returns the content of every node, single node or not. the name has only historical meaning
test_that("read nodes", {

  # read single node
  test <- "<xf numFmtId=\"0\" fontId=\"4\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\"/></xf>"
  that <- xml_node(test, "xf")
  expect_equal(test, that)

  # real life example <foo/> and <foo>...</foo> mixed
  cellXfs <- "<cellXfs count=\"8\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/><xf numFmtId=\"0\" fontId=\"3\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/><xf numFmtId=\"0\" fontId=\"5\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/><xf numFmtId=\"0\" fontId=\"6\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/><xf numFmtId=\"0\" fontId=\"2\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/><xf numFmtId=\"0\" fontId=\"7\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/><xf numFmtId=\"0\" fontId=\"4\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\"/></xf><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>"
  that <- xml_node(cellXfs, "cellXfs", "xf")
  test <- c("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>",
            "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>",
            "<xf numFmtId=\"0\" fontId=\"3\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>",
            "<xf numFmtId=\"0\" fontId=\"5\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>",
            "<xf numFmtId=\"0\" fontId=\"6\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>",
            "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>",
            "<xf numFmtId=\"0\" fontId=\"7\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>",
            "<xf numFmtId=\"0\" fontId=\"4\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyAlignment=\"1\"><alignment horizontal=\"center\"/></xf>",
            "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
  )
  expect_equal(test, that)

  # test <foos/>
  test <- "<xfs bla=\"0\"/>"
  that <- xml_node(test, "xf")
  expect_equal(character(0), that)

  # test <foo/>
  test <- "<b/><b/>"
  that <- xml_node(test, "b")
  test <- c(
    "<b/>",
    "<b/>"
  )
  expect_equal(test, that)

  # test <foo>...</foo>
  test <- "<b>a</b><b/>"
  that <- xml_node(test, "b")
  test <- c("<b>a</b>", "<b/>")
  expect_equal(test, that)

  # test <foos><foo/></foos>
  test <- "<xfs><xf/></xfs>"
  that <- xml_node(test, "xfs", "xf")
  test <- "<xf/>"
  expect_equal(test, that)

})

test_that("sheet visibility", {

  # example is rather slow (lots of hidden cols)
  fl <- testfile_path("ColorTabs3.xlsx")
  tmp_dir <- temp_xlsx()
  on.exit(unlink(tmp_dir), add = TRUE)

  exp_sheets <- c("Nums", "Chars", "hidden")
  exp_vis <- c("visible", "visible", "hidden")

  # after load
  wb <- wb_load(fl)
  wb_sheets <- wb$get_sheet_names()
  wb_vis <- wb_get_sheet_visibility(wb)

  # save
  wb_save(wb, tmp_dir)

  # re-import
  wb2 <- wb_load(tmp_dir)
  wb2_sheets <- wb$get_sheet_names()
  wb2_vis <- wb_get_sheet_visibility(wb)

  expect_equal(exp_sheets, names(wb_sheets))
  expect_equal(exp_vis, wb_vis)

  expect_equal(exp_sheets, names(wb2_sheets))
  expect_equal(exp_vis, wb2_vis)
})


test_that("additional wb tests", {

  # no data on sheet
  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")

  expect_message(expect_null(wb_to_df(wb, sheet = "Sheet 1")), "no data")

  # wb_to_df
  xlsxFile <- testfile_path("readTest.xlsx")
  wb1 <- wb_load(xlsxFile)

  # showFormula
  exp <- data.frame(Var7 = "1/0", row.names = "2", stringsAsFactors = FALSE)
  got <- wb_to_df(wb1, show_formula = TRUE, rows = 1:2, cols = 8)
  expect_equal(exp, got, ignore_attr = TRUE)
  expect_equal(names(exp), names(got))

  # detectDates
  exp <- data.frame(Var5 = as.Date("2015-02-07"), row.names = "2", stringsAsFactors = FALSE)
  got <- wb_to_df(wb1, show_formula = TRUE, rows = 1:2, cols = 6)
  expect_equal(exp, got, ignore_attr = TRUE)
  expect_equal(names(exp), names(got))

  # types
  # Var1 is requested as character
  exp <- data.frame(Var1 = c("TRUE", "TRUE", "TRUE", "FALSE"),
                    Var3 = c(1.00, NaN, 1.34, NA),
                    stringsAsFactors = FALSE)
  got <- wb_to_df(wb1, cols = c(1, 4),
                  types = c("Var1" = 0, "Var3" = 1))[seq_len(4), ]
  expect_equal(exp, got, ignore_attr = TRUE)
  expect_equal(names(exp), names(got))
})

test_that("test headerFooter", {

  # Plain text headers and footers
  header <- c('ODD HEAD LEFT', 'ODD HEAD CENTER', 'ODD HEAD RIGHT')
  footer <- c('ODD FOOT RIGHT', 'ODD FOOT CENTER', 'ODD FOOT RIGHT')
  evenHeader <- c('EVEN HEAD LEFT', 'EVEN HEAD CENTER', 'EVEN HEAD RIGHT')
  evenFooter <- c('EVEN FOOT RIGHT', 'EVEN FOOT CENTER', 'EVEN FOOT RIGHT')
  firstHeader <- c('TOP', 'OF FIRST', 'PAGE')
  firstFooter <- c('BOTTOM', 'OF FIRST', 'PAGE')

  # Add Sheet 1
  wb <- wb_workbook()
  wb$add_worksheet(
    'Sheet 1',
    header = header,
    footer = footer,
    even_header = evenHeader,
    even_footer = evenFooter,
    first_header = firstHeader,
    first_footer = firstFooter
  )

  # Modified headers and footers to make them Arial 8
  header <- paste0('&"Arial"&8', header)
  footer <- paste0('&"Arial"&8', footer)
  evenHeader <- paste0('&"Arial"&8', evenHeader)
  evenFooter <- paste0('&"Arial"&8', evenFooter)
  firstHeader <- paste0('&"Arial"&8', firstHeader)
  firstFooter <- paste0('&"Arial"&8', firstFooter)

  # Add Sheet 2
  wb$add_worksheet(
    'Sheet 2',
    header = header,
    footer = footer,
    even_header = evenHeader,
    even_footer = evenFooter,
    first_header = firstHeader,
    first_footer = firstFooter
  )
  wb$add_data(sheet = 1, 1:400)
  wb$add_data(sheet = 2, 1:400)

  tmp1 <- temp_xlsx()
  on.exit(unlink(tmp1), add = TRUE)

  # Save workbook
  wb_save(wb, tmp1, overwrite = TRUE)
  # Load workbook and save again
  wb2 <- wb_load(tmp1)

  expect_equal(lapply(wb$worksheets[[1]]$headerFooter, unlist),
               wb2$worksheets[[1]]$headerFooter)

  expect_equal(lapply(wb$worksheets[[2]]$headerFooter, unlist),
               wb2$worksheets[[2]]$headerFooter)

})

test_that("linebreaks in header footer work", {
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_workbook()$add_worksheet()$
    set_header_footer(header = c("One\nTwo\nThree", NA, NA))
  wb$save(tmp)

  wb <- wb_load(tmp)
  exp <- "One\nTwo\nThree"
  got <- wb$worksheets[[1]]$headerFooter$oddHeader[1]
  expect_equal(exp, got)
})

test_that("headerFooter attributes survive loading", {
  skip_if_not_installed("zip")

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb_workbook()$add_worksheet()$
    set_header_footer(footer = c(NA, "&[Page]", NA))$
    save(tmp)

  unz <- tempfile()
  on.exit(unlink(unz, recursive = TRUE), add = TRUE)
  unzip(tmp, exdir = unz)
  sheet <- file.path(unz, "xl", "worksheets", "sheet1.xml")
  xml <- paste(readLines(sheet, warn = FALSE), collapse = "")

  out <- temp_xlsx()
  on.exit(unlink(out), add = TRUE)
  old <- setwd(unz)
  on.exit(setwd(old), add = TRUE, after = FALSE)

  # attributes only
  writeLines(sub("<headerFooter.*</headerFooter>", "<headerFooter scaleWithDoc=\"0\" alignWithMargins=\"0\"/>", xml), sheet)
  zip::zip(out, files = list.files(unz, recursive = TRUE, all.files = TRUE), mode = "mirror")
  wb <- wb_load(out)
  exp <- "<headerFooter differentOddEven=\"0\" differentFirst=\"0\" scaleWithDoc=\"0\" alignWithMargins=\"0\"></headerFooter>"
  got <- wb$worksheets[[1]]$get_post_sheet_data()
  expect_true(grepl(exp, got, fixed = TRUE))

  # no attributes
  unlink(out)
  writeLines(sub("<headerFooter.*</headerFooter>", "<headerFooter><oddFooter>&amp;C&amp;P</oddFooter></headerFooter>", xml), sheet)
  zip::zip(out, files = list.files(unz, recursive = TRUE, all.files = TRUE), mode = "mirror")
  wb <- wb_load(out)
  expect_true(wb$worksheets[[1]]$scale_with_doc)
  expect_true(wb$worksheets[[1]]$align_with_margins)
})

test_that("load workbook with chartsheet", {

  fl <- testfile_path("mtcars_chart.xlsx")

  expect_silent(z <- wb_load(fl))
  expect_silent(z <- wb_load(fl, sheet = "Chart1"))
  expect_silent(z <- wb_load(fl, sheet = "test"))
  # explicitly request the chartsheet
  expect_silent(z <- wb_load(fl, sheet = 1))
  expect_silent(z <- wb_load(fl, sheet = 2))

  expect_equal(read_xlsx(fl, sheet = "test"), mtcars, ignore_attr = TRUE)
  expect_equal(read_xlsx(fl, sheet = 2), mtcars, ignore_attr = TRUE)

  # sheet found, but contains no data
  expect_error(read_xlsx(fl, sheet = "Chart1"), "Requested sheet is a chartsheet. No data to return")
  expect_error(read_xlsx(fl, sheet = 1), "Requested sheet is a chartsheet. No data to return")
})


test_that("Content Types is not modified", {

  # Content Types should remain identical during saving. All modifications should remain
  # temporary because otherwise they are applied over and over and over again during saving
  wb <- wb_load(file = testfile_path("loadExample.xlsx"))
  pre <- wb$Content_Types

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb$save(tmp)
  post <- wb$Content_Types
  expect_equal(pre, post)

})

test_that("Sheet not found", {
  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  wb <- wb_workbook()$
    add_worksheet("Test")$
    add_worksheet("Test ")$
    add_worksheet("Test & Test")
  wb$save(temp)

  expect_error(
    read_xlsx(temp, "Tes"),
    paste0("No such sheet in the workbook. Workbook contains:\nTest\nTest \nTest & Test")
  )

})

test_that("loading slicers works", {

  fl <- testfile_path("loadExample.xlsx")
  wb <- wb_load(file = fl, calc_chain = TRUE)

  exp <- "<calcPr calcId=\"152511\" fullCalcOnLoad=\"1\"/>"
  got <- wb$workbook$calcPr
  expect_equal(exp, got)

  exp <- c(
    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>",
    "<Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/>",
    "<Relationship Id=\"rId0\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>",
    "<Relationship Id=\"rId0\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/>",
    "<Relationship Id=\"rId0\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet3.xml\"/>",
    "<Relationship Id=\"rId0\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet4.xml\"/>",
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>",
    "<Relationship Id=\"rId8\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain\" Target=\"calcChain.xml\"/>",
    "<Relationship Id=\"rId20001\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" Target=\"pivotCache/pivotCacheDefinition1.xml\"/>",
    "<Relationship Id=\"rId20002\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" Target=\"pivotCache/pivotCacheDefinition2.xml\"/>",
    "<Relationship Id=\"rId100001\" Type=\"http://schemas.microsoft.com/office/2007/relationships/slicerCache\" Target=\"slicerCaches/slicerCache1.xml\"/>"
  )
  got <- wb$workbook.xml.rels
  expect_equal(exp, got)

  wb <- wb_load(file = fl, calc_chain = FALSE)
  got <- wb$workbook.xml.rels
  expect_equal(exp[-8], got)


  op <- options("openxlsx2.disableFullCalcOnLoad" = TRUE)
  on.exit(options(op), add = TRUE)

  wb <- wb_load(file = fl, calc_chain = TRUE)

  exp <- "<calcPr calcId=\"152511\"/>"
  got <- wb$workbook$calcPr
  expect_equal(exp, got)

  wb <- wb_load(file = fl, calc_chain = FALSE)

  got <- wb$workbook$calcPr
  expect_null(got)

  exp <- character()
  got <- wb$calcChain
  expect_equal(exp, got)

  # check the default once again
  wb <- wb_load(file = fl)

  got <- wb$workbook$calcPr
  expect_null(got)

  exp <- character()
  got <- wb$calcChain
  expect_equal(exp, got)

})

test_that("vml target is updated on load", {

  fl <- testfile_path("mtcars_chart.xlsx")
  wb <- wb_load(fl)

  exp <- "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/vmlDrawing1.vml\"/>"
  got <- wb$worksheets_rels[[4]][2]
  expect_equal(exp, got)

})

test_that("sheetView is not switched", {

  wb <- wb_load(file = testfile_path("loadExample.xlsx"))

  exp <- "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>"
  got <- wb$worksheets[[1]]$sheetViews
  expect_equal(exp, got)

  exp <- "<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\"/></sheetViews>"
  got <- wb$worksheets[[2]]$sheetViews
  expect_equal(exp, got)

})

test_that("Loading a workbook with property preserves it.", {
  wb <- wb_workbook(title = "x", creator = "y", subject = "z", category = "aa", keywords = "ab", comments = "ac", manager = "ad", company = "ae")$add_worksheet()
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb$save(file = tmp)

  wb2 <- wb_load(tmp)
  exp <- c(
    `title` = "x", `subject` = "z", `creator` = "y", `keywords` = "ab",
    `comments` = "ac",
    `modifier` = "y", `category` = "aa",
    manager = "ad", company = "ae"
  )
  sel <- names(exp) # ignore creation date
  got <- wb2$get_properties()
  expect_equal(exp, got[sel])

  wb2$set_properties(title = "xyz")
  expect_equal(wb2$get_properties()[["title"]], "xyz")

  wb2$set_properties(subject = "aaa")
  expect_equal(wb2$get_properties()[["subject"]], "aaa")

  wb2$set_properties(creator = "bbb")
  expect_equal(wb2$get_properties()[["creator"]], "bbb")

  wb2$set_properties(keywords = "ccc")
  expect_equal(wb2$get_properties()[["keywords"]], "ccc")

  wb2$set_properties(comments = "ddd")
  expect_equal(wb2$get_properties()[["comments"]], "ddd")

  wb2$set_properties(category = "eee")
  expect_equal(wb2$get_properties()[["category"]], "eee")

  wb2$set_properties(manager = "fff")
  expect_equal(wb2$get_properties()[["manager"]], "fff")

  wb2$set_properties(company = "ggg")
  expect_equal(wb2$get_properties()[["company"]], "ggg")

  wb <- wb_workbook()$
    add_worksheet()$
    set_properties(
      custom = list(
        Software    = "openxlsx2",
        Version     = 1.5,
        ReleaseDate = as.Date("2024-03-26"),
        CRAN        = TRUE
      )
    )

  exp <- "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"Software\"><vt:lpwstr>openxlsx2</vt:lpwstr></property><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"3\" name=\"Version\"><vt:r8>1.5</vt:r8></property><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"4\" name=\"ReleaseDate\"><vt:filetime>2024-03-26T00:00:00Z</vt:filetime></property><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"5\" name=\"CRAN\"><vt:bool>1</vt:bool></property></Properties>"
  got <- wb$custom
  expect_equal(exp, got)

  wb$set_properties(
    custom = list(
      # Software    = "openxlsx2",
      Version     = "1.5.0.9000",
      ReleaseDate = as.Date("2024-03-31"),
      CRAN        = FALSE,
      DEV         = TRUE
    )
  )

  exp <- "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"Software\"><vt:lpwstr>openxlsx2</vt:lpwstr></property><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"3\" name=\"Version\"><vt:lpwstr>1.5.0.9000</vt:lpwstr></property><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"4\" name=\"ReleaseDate\"><vt:filetime>2024-03-31T00:00:00Z</vt:filetime></property><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"5\" name=\"CRAN\"><vt:bool>0</vt:bool></property><property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"6\" name=\"DEV\"><vt:bool>1</vt:bool></property></Properties>"
  got <- wb$custom
  expect_equal(exp, got)

})

test_that("Creation time is not changed by set_property unless specified", {
  op <- options("openxlsx2.datetimeCreated" = NULL)
  on.exit(options(op), add = TRUE)
  t1 <- "2000-01-01T00:00:00Z"
  wb <- wb_workbook(datetime_created = as.POSIXct(t1, tz = "UTC"))
  wb$set_properties()
  t2 <- wb$get_properties()[["datetime_created"]]
  expect_equal(t1, t2)
})

test_that("failing to unzip works as expected", {

  # try to read from single file
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  writeLines("", tmp)
  expect_error(wb <- wb_load(tmp), "Unable to open and load file")

  # working
  wb_workbook()$add_worksheet()$save(tmp)
  expect_silent(wb <- wb_load(tmp))

  # zip file
  tmp_dir <- temp_dir()
  on.exit(unlink(tmp_dir, recursive = TRUE), add = TRUE)

  tmp <- tempfile(tmpdir = tmp_dir, fileext = ".txt")
  on.exit(unlink(tmp), add = TRUE)

  writeLines("", tmp)

  tmp_zip <- tempfile(fileext = ".zip")
  on.exit(unlink(tmp_zip), add = TRUE)

  zip_output(zip_path = tmp_zip, source_dir = tmp_dir, compression_level = 1)
  expect_error(wb <- wb_load(tmp_zip), "File does not appear to be xlsx, xlsm or xlsb")

})

test_that("test utils::zip", {

  skip_if(Sys.which("zip") == "")
  op <- options(
    "openxlsx2.debug" = TRUE,
    "openxlsx2.no_utils_zip" = FALSE,
    "openxlsx2.no_bsdtar" = FALSE
  )
  on.exit(options(op), add = TRUE)

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  expect_message(write_xlsx(x = mtcars, tmp), "utils::zip")

  r_zipcmd <- Sys.getenv("R_ZIPCMD")
  Sys.setenv("R_ZIPCMD" = "")
  on.exit(Sys.setenv("R_ZIPCMD" = r_zipcmd), add = TRUE)

  expect_message(write_xlsx(x = mtcars, tmp), "utils::zip")

})

test_that("test (bsd)tar", {

  skip_if(
    (.Platform$OS.type == "windows" && Sys.which("tar") == "") ||
    (.Platform$OS.type == "unix" && Sys.which("bsdtar") == "")
  )

  op <- options(
    "openxlsx2.debug" = TRUE,
    "openxlsx2.no_utils_zip" = TRUE,
    "openxlsx2.no_bsdtar" = FALSE
  )
  on.exit(options(op), add = TRUE)

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  expect_message(write_xlsx(x = mtcars, tmp), "bsdtar")

})

test_that("test 7zip", {

  skip_if(!file.exists("C:\\Program Files\\7-zip\\7z.exe"))

  r_zipcmd <- Sys.getenv("R_ZIPCMD")
  Sys.setenv("R_ZIPCMD" = "C:\\Program Files\\7-Zip\\7z.exe")
  on.exit(Sys.setenv("R_ZIPCMD" = r_zipcmd), add = TRUE)

  op <- options(
    "openxlsx2.debug" = TRUE,
    "openxlsx2.no_utils_zip" = TRUE,
    "openxlsx2.no_bsdtar" = TRUE
  )
  on.exit(options(op), add = TRUE)

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  expect_message(write_xlsx(x = mtcars, tmp), "7z")

})

test_that("saving using a 7z command line tool", {

  skip_if(Sys.which("7z") == "", "7z is not available")

  r_zipcmd <- Sys.getenv("R_ZIPCMD")
  Sys.setenv("R_ZIPCMD" = Sys.which("7z"))
  on.exit(Sys.setenv("R_ZIPCMD" = r_zipcmd), add = TRUE)

  op <- options(
    "openxlsx2.debug" = TRUE,
    "openxlsx2.no_utils_zip" = TRUE,
    "openxlsx2.no_bsdtar" = TRUE
  )
  on.exit(options(op), add = TRUE)

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  expect_message(write_xlsx(x = mtcars, tmp), "7zip")

  exp <- mtcars
  got <- wb_to_df(tmp)
  expect_equal(got, exp, ignore_attr = TRUE)
})

test_that("saving using zip::zip", {

  skip_if_not_installed("zip")
  op <- options(
    "openxlsx2.debug" = TRUE,
    "openxlsx2.no_utils_zip" = TRUE,
    "openxlsx2.no_bsdtar" = TRUE
  )
  on.exit(options(op), add = TRUE)

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  expect_message(write_xlsx(x = mtcars, tmp), "zip::zip")

})

test_that("Windows can handle unset or blank R_ZIPCMD", {
  skip_on_cran()
  skip_if_not_installed("zip")

  r_zipcmd <- Sys.getenv("R_ZIPCMD")
  on.exit(Sys.setenv("R_ZIPCMD" = r_zipcmd), add = TRUE)

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  op <- options(
    "openxlsx2.debug" = TRUE,
    "openxlsx2.no_maybe_zip" = TRUE,
    "openxlsx2.no_bsdtar" = TRUE
  )
  on.exit(options(op), add = TRUE)

  with_mocked_bindings(
    {
      Sys.unsetenv("R_ZIPCMD")
      expect_equal(Sys.which("zip"), "")
      expect_equal(Sys.getenv("R_ZIPCMD"), "")
      expect_message(write_xlsx(x = mtcars, tmp), "zip::zip")

      Sys.setenv("R_ZIPCMD" = "")
      expect_equal(Sys.getenv("R_ZIPCMD"), "")
      expect_message(write_xlsx(x = mtcars, tmp), "zip::zip")
    },
    Sys.which = function(x) "",
    .package = "base"
  )
})

test_that("file with [trash] folder works", {

  fl <- testfile_path("trash_folder.xlsx")
  expect_silent(wb <- wb_load(fl))

})

test_that("openxlsx2 until release 1.13 used a float for baseColWidth", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  was <- "<sheetFormatPr baseColWidth=\"8.43\" defaultRowHeight=\"16\" x14ac:dyDescent=\"0.2\"/>"
  fix <- "<sheetFormatPr baseColWidth=\"8\" defaultRowHeight=\"16\" x14ac:dyDescent=\"0.2\"/>"

  wb <- wb_workbook()$add_worksheet()
  wb$worksheets[[1]]$sheetFormatPr <- was

  wb$save(tmp)

  wb <- wb_load(tmp)
  got <- wb$worksheets[[1]]$sheetFormatPr
  expect_equal(fix, got)

})

test_that("loading and saving named sheet views works", {

  fl <- testfile_path("named_sv.xlsx")
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_load(fl)
  expect_equal(1, length(wb$namedSheetViews))
  expect_silent(wb$save(tmp))

  wb1 <- wb_load(tmp)
  expect_equal(wb$namedSheetViews, wb1$namedSheetViews)

})

test_that("saving a workbook as xlsm", {

  fl <- temp_xlsx(macros = TRUE)
  write_xlsx(x = cars, file = fl)

  tmpdir <- temp_dir()
  on.exit(unlink(tmpdir, recursive = TRUE), add = TRUE)

  ct <- "[Content_Types].xml"
  unzip(fl, files = ct, exdir = tmpdir)
  tmpxml <- read_xml(file.path(tmpdir, ct), pointer = FALSE)
  expect_true(grepl(pattern = "macroEnabled", tmpxml))

  wb <- wb_load(fl)
  expect_true(grepl(pattern = "macroEnabled", paste0(wb$Content_Types, collapse = "")))

})

test_that("has_drawings is defunct", {
  expect_message(
    wb_workbook()$add_worksheet(has_drawing = TRUE),
    "argument \"has_drawing\" was removed"
  )
})

test_that("loading keeps every vmlDrawing.vml.rels (#1557 regression)", {

  # A comment with a background image produces a vmlDrawing*.vml.rels per
  # sheet. wb$vml_rels used to be re-initialised inside the load loop, so all
  # but the last sheet's .vml.rels were dropped on a load + save round-trip,
  # leaving dangling o:relid references (Excel repair prompt).
  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")

  wb <- wb_workbook()
  for (i in 1:3) {
    wb$add_worksheet(paste0("S", i))
    wb$add_comment(
      sheet   = i,
      dims    = "B2",
      comment = wb_comment(text = paste("comment", i), author = "x"),
      file    = img
    )
  }

  count_vmlrels <- function(f) {
    sum(grepl("xl/drawings/_rels/vmlDrawing.*\\.vml\\.rels$",
              unzip(f, list = TRUE)$Name))
  }

  tmp1 <- temp_xlsx()
  on.exit(unlink(tmp1), add = TRUE)
  wb$save(tmp1)
  expect_equal(count_vmlrels(tmp1), 3)

  wb2 <- wb_load(tmp1)
  # all three entries survive the load (previously only the last was kept)
  expect_equal(sum(vapply(wb2$vml_rels, function(x) !all(x == ""), NA)), 3)

  tmp2 <- temp_xlsx()
  on.exit(unlink(tmp2), add = TRUE)
  wb2$save(tmp2)
  expect_equal(count_vmlrels(tmp2), 3)

})

test_that("dangling pageSetup printerSettings r:id is dropped on load (#1640)", {

  # worksheets in this file carry a pageSetup r:id pointing to printerSettings
  # binary blobs. openxlsx2 intentionally does not keep those blobs, so the
  # reference dangled and triggered a repair prompt on round-trip.
  fl <- testfile_path("unemployment-nrw202208.xlsx")
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  has_rid <- function(wb) {
    ps <- vapply(wb$worksheets, function(ws) paste0(ws$pageSetup, collapse = ""), NA_character_)
    any(grepl("r:id", ps, fixed = TRUE))
  }

  wb <- wb_load(fl)
  expect_false(has_rid(wb))

  expect_silent(wb$save(tmp))
  expect_false(has_rid(wb_load(tmp)))

})

test_that("rows without r attribute continue from the last explicit r", {

  xml <- '<worksheet><sheetData>
<row customHeight="1" ht="15.75"/>
<row customHeight="1" ht="15.75"><c r="C2" s="2" t="s"><v>0</v></c></row>
<row customHeight="1" ht="15.75"><c r="C3" s="3"><v>314</v></c></row>
<row r="5" customHeight="1" ht="15.75"/>
<row customHeight="1" ht="15.75"><c r="C6" s="2" t="s"><v>1</v></c></row>
<row customHeight="1" ht="15.75"><c r="C7" s="3"><v>200000</v></c></row>
</sheetData></worksheet>'

  sd <- new.env()
  loadvals(sd, read_xml(xml, pointer = TRUE))

  expect_equal(sd$row_attr$r, c("1", "2", "3", "5", "6", "7"))
  expect_equal(sd$row_attr$ht, rep("15.75", 6))
  expect_equal(sd$cc$row_r, c("2", "3", "6", "7"))
  expect_equal(sd$cc$v, c("0", "314", "1", "200000"))
})

test_that("cells without r inherit the resolved row number", {

  xml <- '<worksheet><sheetData>
<row customHeight="1" ht="15.75"/>
<row customHeight="1" ht="15.75"><c s="2" t="s"><v>0</v></c></row>
<row customHeight="1" ht="15.75"><c s="3"><v>314</v></c></row>
<row r="5" customHeight="1" ht="15.75"/>
<row customHeight="1" ht="15.75"><c s="2" t="s"><v>1</v></c></row>
<row customHeight="1" ht="15.75"><c s="3"><v>200000</v></c></row>
</sheetData></worksheet>'

  sd <- new.env()
  loadvals(sd, read_xml(xml, pointer = TRUE))

  expect_equal(sd$row_attr$r, c("1", "2", "3", "5", "6", "7"))
  expect_equal(sd$cc$r, c("A2", "A3", "A6", "A7"))
  expect_equal(sd$cc$row_r, c("2", "3", "6", "7"))
})

test_that("optional workbook elements are kept when loading and saving", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  wb_workbook()$add_worksheet()$add_data(x = 1)$save(tmp)

  tmp_dir <- temp_dir("workbook_elements")
  on.exit(unlink(tmp_dir, recursive = TRUE), add = TRUE)
  utils::unzip(tmp, exdir = tmp_dir)

  path <- file.path(tmp_dir, "xl", "workbook.xml")
  xml <- paste(readLines(path, warn = FALSE), collapse = "")

  fileSharing <- "<fileSharing readOnlyRecommended=\"1\"/>"
  workbookProtection <- "<workbookProtection lockStructure=\"1\"/>"
  functionGroups <- "<functionGroups builtInGroupCount=\"16\"/>"
  smartTagPr <- "<smartTagPr embed=\"1\"/>"
  smartTagTypes <- "<smartTagTypes><smartTagType namespaceUri=\"urn:x\" name=\"n\"/></smartTagTypes>"
  webPublishing <- "<webPublishing css=\"0\"/>"
  fileRecoveryPr <- "<fileRecoveryPr autoRecover=\"0\"/>"
  webPublishObjects <- "<webPublishObjects count=\"1\"><webPublishObject id=\"1\" divId=\"d\" sourceObject=\"\" destinationFile=\"x.htm\"/></webPublishObjects>"
  oleSize <- "<oleSize ref=\"A1:B2\"/>"
  customWorkbookViews <- paste0(
    "<customWorkbookViews><customWorkbookView name=\"v\" ",
    "guid=\"{00000000-0000-0000-0000-000000000001}\" windowWidth=\"100\" ",
    "windowHeight=\"100\" activeSheetId=\"1\"/></customWorkbookViews>"
  )

  xml <- sub("<workbookPr", paste0(fileSharing, "<workbookPr"), xml, fixed = TRUE)
  xml <- sub("<bookViews>", paste0(workbookProtection, "<bookViews>"), xml, fixed = TRUE)
  xml <- sub(
    "</sheets>",
    paste0(
      "</sheets>", functionGroups, smartTagPr, smartTagTypes, webPublishing,
      fileRecoveryPr, webPublishObjects, oleSize, customWorkbookViews
    ),
    xml, fixed = TRUE
  )
  writeLines(xml, path)

  tmp_zip <- tempfile(fileext = ".xlsx")
  on.exit(unlink(tmp_zip), add = TRUE)
  zip_output(zip_path = tmp_zip, source_dir = tmp_dir, compression_level = 1)

  wb <- wb_load(tmp_zip)
  expect_equal(wb$workbook$fileSharing, fileSharing)
  expect_equal(wb$workbook$workbookProtection, workbookProtection)
  expect_equal(wb$workbook$functionGroups, functionGroups)
  expect_equal(wb$workbook$smartTagPr, smartTagPr)
  expect_equal(wb$workbook$smartTagTypes, smartTagTypes)
  expect_equal(wb$workbook$webPublishing, webPublishing)
  expect_equal(wb$workbook$fileRecoveryPr, fileRecoveryPr)
  expect_equal(wb$workbook$webPublishObjects, webPublishObjects)
  expect_equal(wb$workbook$oleSize, oleSize)
  expect_equal(wb$workbook$customWorkbookViews, customWorkbookViews)

  tmp_out <- temp_xlsx()
  on.exit(unlink(tmp_out), add = TRUE)
  wb$save(tmp_out)

  out_dir <- temp_dir("workbook_elements_out")
  on.exit(unlink(out_dir, recursive = TRUE), add = TRUE)
  utils::unzip(tmp_out, exdir = out_dir)
  got <- paste(readLines(file.path(out_dir, "xl", "workbook.xml"), warn = FALSE), collapse = "")

  for (exp in c(
    fileSharing, workbookProtection, functionGroups, smartTagPr, smartTagTypes,
    webPublishing, fileRecoveryPr, webPublishObjects, oleSize, customWorkbookViews
  )) {
    expect_true(grepl(exp, got, fixed = TRUE))
  }
})

test_that("a namespace prefix in workbook.xml is removed with a warning", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  wb_workbook()$add_worksheet("a")$add_data(x = data.frame(b = 1:2))$save(tmp)

  tmp_dir <- temp_dir("workbook_namespace")
  on.exit(unlink(tmp_dir, recursive = TRUE), add = TRUE)
  utils::unzip(tmp, exdir = tmp_dir)

  path <- file.path(tmp_dir, "xl", "workbook.xml")
  xml <- paste(readLines(path, warn = FALSE), collapse = "")
  xml <- gsub("<(workbookPr|bookViews|workbookView|sheets|sheet)([ />])", "<x:\\1\\2", xml)
  xml <- gsub("</(bookViews|sheets)>", "</x:\\1>", xml)
  xml <- sub(
    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"",
    "<x:workbook xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"",
    xml, fixed = TRUE
  )
  xml <- sub("</workbook>", "</x:workbook>", xml, fixed = TRUE)
  writeLines(xml, path)

  tmp_zip <- tempfile(fileext = ".xlsx")
  on.exit(unlink(tmp_zip), add = TRUE)
  zip_output(zip_path = tmp_zip, source_dir = tmp_dir, compression_level = 1)

  expect_warning(wb <- wb_load(tmp_zip), "The `{x}` namespace(s) has been removed", fixed = TRUE)

  expect_equal(wb$get_sheet_names(), c(a = "a"))
  expect_equal(wb_to_df(wb), data.frame(b = 1:2), ignore_attr = TRUE)
})

test_that("loading without sheets keeps the sheet names only", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  wb_workbook()$
    add_worksheet("a")$
    add_data(x = data.frame(b = 1:2))$
    add_worksheet("b")$
    save(tmp)

  wb <- wb_load(tmp, sheet = NULL)

  expect_equal(wb$get_sheet_names(), c(a = "a", b = "b"))
  expect_null(wb$worksheets[[1]]$sheet_data$cc)
})

test_that("the Google Sheets extension is removed from the workbook", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  wb_workbook()$add_worksheet("a")$save(tmp)

  tmp_dir <- temp_dir("workbook_extlst")
  on.exit(unlink(tmp_dir, recursive = TRUE), add = TRUE)
  utils::unzip(tmp, exdir = tmp_dir)

  path <- file.path(tmp_dir, "xl", "workbook.xml")
  xml <- paste(readLines(path, warn = FALSE), collapse = "")

  keep <- paste0(
    "<ext uri=\"{00000000-0000-0000-0000-000000000001}\" ",
    "xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\">",
    "<x15:workbookPr chartTrackingRefBase=\"1\"/></ext>"
  )
  google <- paste0(
    "<ext uri=\"GoogleSheetsCustomDataVersion2\" ",
    "xmlns:goog=\"http://customooxmlschemas.google.com/\">",
    "<goog:version>1</goog:version></ext>"
  )
  xml <- sub("</workbook>", paste0("<extLst>", keep, google, "</extLst></workbook>"), xml, fixed = TRUE)
  writeLines(xml, path)

  tmp_zip <- tempfile(fileext = ".xlsx")
  on.exit(unlink(tmp_zip), add = TRUE)
  zip_output(zip_path = tmp_zip, source_dir = tmp_dir, compression_level = 1)

  wb <- wb_load(tmp_zip)

  exp <- paste0("<extLst>", keep, "</extLst>")
  got <- wb$workbook$extLst
  expect_equal(got, exp)
})

test_that("pivot caches without records keep the records of the others", {

  tmp <- temp_xlsx()
  tmp2 <- temp_xlsx()
  on.exit(unlink(c(tmp, tmp2)), add = TRUE)

  wb <- wb_workbook()$add_worksheet("data")$add_data(x = mtcars)
  df <- wb_data(wb, sheet = "data")
  wb$add_pivot_table(df, rows = "cyl", data = "disp")
  wb$add_pivot_table(df, rows = "gear", data = "hp")

  # the source data of the first pivot table is not saved with the file
  root <- xml_attr(wb$pivotDefinitions[[1]], "pivotCacheDefinition")[[1]]
  root <- c(root[names(root) != "r:id"], saveData = "0")
  wb$pivotDefinitions[[1]] <- xml_node_create(
    "pivotCacheDefinition",
    xml_attributes = root,
    xml_children = c(
      xml_node(wb$pivotDefinitions[[1]], "pivotCacheDefinition", "cacheSource"),
      xml_node(wb$pivotDefinitions[[1]], "pivotCacheDefinition", "cacheFields"),
      xml_node(wb$pivotDefinitions[[1]], "pivotCacheDefinition", "extLst")
    )
  )
  wb$pivotRecords <- wb$pivotRecords[2]
  wb$pivotDefinitionsRels <- c("", pivot_def_rel(1))
  wb$Content_Types <- wb$Content_Types[!grepl("pivotCacheRecords2.xml", wb$Content_Types)]
  expect_silent(wb$save(tmp))

  rels_in <- function(file) {
    files <- unzip(file, list = TRUE)$Name
    basename(files[grepl("pivotCache/_rels/.*rels$", files)])
  }
  expect_equal(rels_in(tmp), "pivotCacheDefinition2.xml.rels")

  wb <- wb_load(tmp)
  expect_equal(wb$pivotDefinitionsRels, c("", pivot_def_rel(1)))
  expect_silent(wb$save(tmp2))
  expect_equal(rels_in(tmp2), "pivotCacheDefinition2.xml.rels")

})

test_that("pivot tables can be added if loaded ones share a pivot cache", {

  tmp <- temp_xlsx()
  tmp2 <- temp_xlsx()
  on.exit(unlink(c(tmp, tmp2)), add = TRUE)

  wb <- wb_workbook()$add_worksheet("data")$add_data(x = mtcars)
  df <- wb_data(wb, sheet = "data")
  wb$add_pivot_table(df, rows = "cyl", data = "disp")
  wb$add_pivot_table(df, rows = "cyl", data = "disp")

  # both pivot tables use the first pivot cache
  wb$pivotTables[2] <- gsub("cacheId=\"2\"", "cacheId=\"1\"", wb$pivotTables[2])
  wb$pivotTables.xml.rels[2] <- pivot_xml_rels(1)
  wb$pivotDefinitions <- wb$pivotDefinitions[1]
  wb$pivotDefinitionsRels <- wb$pivotDefinitionsRels[1]
  wb$pivotRecords <- wb$pivotRecords[1]
  wb$workbook$pivotCaches <- "<pivotCaches><pivotCache cacheId=\"1\" r:id=\"rId20001\"/></pivotCaches>"
  wb$workbook.xml.rels <- wb$workbook.xml.rels[!grepl("pivotCacheDefinition2.xml", wb$workbook.xml.rels)]
  wb$Content_Types <- wb$Content_Types[!grepl("pivotCache(Definition|Records)2.xml", wb$Content_Types)]
  expect_silent(wb$save(tmp))

  wb <- wb_load(tmp)
  df <- wb_data(wb, sheet = "data")
  wb$add_pivot_table(df, rows = "gear", data = "hp", slicer = "gear", pivot_table = "new")
  expect_silent(wb$add_slicer(df, slicer = "gear", pivot_table = "new"))

  expect_equal(wb$pivotTables.xml.rels[[3]], pivot_xml_rels(2))
  expect_equal(wb$pivotDefinitionsRels[[2]], pivot_def_rel(2))
  # warns about parts that are missing
  expect_silent(wb$save(tmp2))

  files <- unzip(tmp2, list = TRUE)$Name
  expect_length(grep("pivotCacheDefinition[0-9]+.xml$", files), 2)
  expect_length(grep("pivotCacheRecords[0-9]+.xml$", files), 2)

})

test_that("charts with gaps in the numbering are loaded", {

  chart <- '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea/></c:chart></c:chartSpace>'

  wb <- wb_workbook()$
    add_worksheet()$add_chart_xml(xml = chart)$
    add_worksheet()$add_chart_xml(xml = chart)$
    add_worksheet()$add_chart_xml(xml = chart)

  # remove the first two charts
  wb$charts$chart[1:2] <- ""
  wb$drawings[1:2]     <- ""
  wb$worksheets_rels[[1]]  <- character()
  wb$worksheets_rels[[2]]  <- character()
  wb$worksheets[[1]]$drawing <- character()
  wb$worksheets[[2]]$drawing <- character()

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  wb$save(tmp)

  expect_equal(nzchar(wb_load(tmp)$charts$chart), c(FALSE, FALSE, TRUE))

})

test_that("pivot caches are loaded independent of the attribute order", {

  tmp <- temp_xlsx()
  dir <- tempfile()
  on.exit(unlink(c(tmp, dir), recursive = TRUE), add = TRUE)

  wb <- wb_workbook()$add_worksheet("A")$add_data(x = mtcars)
  wb$add_worksheet("B")$add_pivot_table(x = wb_data(wb, sheet = "A"), sheet = "B", rows = "cyl", data = "disp")
  wb$workbook$pivotCaches <- gsub("(cacheId=\"[0-9]+\") (r:id=\"[^\"]+\")", "\\2 \\1", wb$workbook$pivotCaches)
  wb$save(tmp)

  got <- wb_load(tmp)$workbook$pivotCaches
  expect_match(got, "r:id=\"rId20001\" cacheId=", fixed = TRUE)

})

test_that("comments can be added if comments and vml drawings are numbered differently", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  # a vml drawing without comments
  wb <- wb_workbook()$add_worksheet("A")$add_form_control(dims = "B2")
  wb$add_worksheet("B")$add_comment(dims = "A1", comment = "one")$add_comment(dims = "A2", comment = "two")
  vml_id <- c(wb$worksheets[[1]]$relships$vmlDrawing, wb$worksheets[[2]]$relships$vmlDrawing)
  expect_equal(anyDuplicated(vml_id), 0)

  # comments without a vml drawing at this position
  wb <- wb_workbook()$add_worksheet("A")$add_worksheet("B")
  wb$comments <- list("", "")
  wb$add_comment(sheet = "A", dims = "A1", comment = "one")
  wb$add_comment(sheet = "A", dims = "A2", comment = "two")
  wb$add_comment(sheet = "B", dims = "A1", comment = "three")
  expect_silent(wb$save(tmp))

  wb <- wb_load(tmp)
  expect_equal(nrow(wb$get_comment(sheet = "A")), 2)
  expect_equal(nrow(wb$get_comment(sheet = "B")), 1)

})
