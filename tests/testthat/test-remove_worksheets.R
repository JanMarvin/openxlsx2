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

test_that("charts of removed sheets are removed", {

  chart <- '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:autoTitleDeleted val="%s"/><c:plotArea/></c:chart></c:chartSpace>'
  chart_ex <- '<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"><cx:chart/></cx:chartSpace>'
  color <- '<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" meth="cycle" id="10"/>'
  style <- '<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="201"/>'

  wb <- wb_workbook()$
    add_worksheet("A")$
    add_chart_xml(xml = sprintf(chart, 0), color = color, style = style)$
    add_chartsheet("B")$
    add_chart_xml(xml = sprintf(chart, 1), color = color, style = style)$
    add_worksheet("C")$
    add_chart_xml(xml = sprintf(chart, 0), color = color, style = style)$
    add_worksheet("D")$
    add_chart_xml(xml = chart_ex)

  pre <- wb$charts
  wb$remove_chartsheet("B")

  # only the second chart is removed, the remaining are not moved
  expect_equal(wb$charts[-2, ], pre[-2, ])
  expect_false(any(nzchar(unlist(wb$charts[2, c("chart", "colors", "style", "rels")]))))

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  wb$save(tmp)
  parts <- unzip(tmp, list = TRUE)$Name
  expect_setequal(
    grep("^xl/charts/[^_]", parts, value = TRUE),
    paste0("xl/charts/", c("chart1", "chart3", "chartEx1", "colors1", "colors3", "style1", "style3"), ".xml")
  )

  wb <- wb_load(tmp)
  expect_equal(nzchar(wb$charts$chart), c(TRUE, FALSE, TRUE))

  # the free position is used again
  wb$add_chartsheet("E")$add_chart_xml(xml = sprintf(chart, 1), color = color, style = style)
  expect_equal(wb$charts$rels[2], pre$rels[2])

  wb$remove_worksheet("D")
  expect_false(any(nzchar(wb$charts$chartEx)))

  # a chart used by another drawing is kept
  wb$drawings_rels[[1]] <- wb$drawings_rels[[3]]
  wb$remove_worksheet("A")
  expect_true(nzchar(wb$charts$chart[3]))

})

test_that("shapes on charts of removed sheets are removed", {

  fl <- testfile_path("unemployment-nrw202208.xlsx")
  wb <- wb_load(fl)

  shapes <- grep("c:userShapes", wb$drawings, fixed = TRUE)
  chart  <- grep("chartUserShapes", wb$charts$rels, fixed = TRUE)
  drawing <- grep(sprintf("/chart%s.xml", chart), wb$drawings_rels, fixed = TRUE)
  sheet <- which(vapply(wb$worksheets, function(x) identical(as.integer(x$relships$drawing), drawing), NA))

  expect_length(shapes, 1)
  expect_length(sheet, 1)

  wb$remove_worksheet(sheet)
  expect_equal(wb$charts$chart[chart], "")
  expect_equal(wb$drawings[[shapes]], "")
  expect_length(grep("c:userShapes", wb$drawings, fixed = TRUE), 0)

})

test_that("images of removed sheets are removed", {

  img1 <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  img2 <- tempfile(fileext = ".jpg")
  tmp  <- temp_xlsx()
  on.exit(unlink(c(img2, tmp)), add = TRUE)
  writeBin(c(readBin(img1, "raw", file.size(img1)), as.raw(0)), img2)

  wb <- wb_workbook()$
    add_worksheet("A")$add_image(file = img1)$
    add_worksheet("B")$add_image(file = img2)$
    add_worksheet("C")$add_image(file = img1)

  media <- wb$media
  wb$remove_worksheet("B")
  expect_equal(wb$media, media[-2])

  # a new image does not replace an existing one
  wb$add_worksheet("D")$add_image(file = img2)
  expect_equal(anyDuplicated(names(wb$media)), 0)

  wb$save(tmp)
  expect_length(grep("xl/media/image", unzip(tmp, list = TRUE)$Name, fixed = TRUE), 3)

  # the image is used by another sheet
  wb <- wb_workbook()$
    add_worksheet("A")$add_image(file = img1)$
    add_worksheet("B")$add_image(file = img1)
  wb$drawings_rels[[2]] <- wb$drawings_rels[[1]]
  media <- wb$media
  wb$remove_worksheet("B")
  expect_equal(wb$media[1], media[1])

  # images in cells
  wb <- wb_workbook()$
    add_worksheet("A")$add_cell_image(dims = "A1", file = img1)$
    add_worksheet("B")$add_cell_image(dims = "A1", file = img2)

  media <- wb$media
  wb$remove_worksheet("B")
  expect_equal(wb$media[1], media[1])
  expect_false(media[2] %in% wb$media)

  # the value of the other cell is not changed
  wb$save(tmp)
  wb <- wb_load(tmp)
  rels <- rbindlist(xml_attr(wb$richData$richValueRelrels, "Relationships", "Relationship"))
  expect_equal(nrow(rels), 2)
  expect_equal(basename(rels$Target[1]), names(media)[1])
  expect_lt(file.size(wb$media[[basename(rels$Target[2])]]), 100)

})

test_that("strings of removed sheets are removed", {

  wb <- wb_workbook()$
    add_worksheet("A")$add_data(x = c("both", "only A"), inline_strings = FALSE)$
    add_worksheet("B")$add_data(x = c("only B", "both"), inline_strings = FALSE)

  n <- length(wb$sharedStrings)
  wb$remove_worksheet("A")

  expect_length(wb$sharedStrings, n)
  expect_false(any(grepl("only A", wb$sharedStrings, fixed = TRUE)))
  expect_equal(wb_to_df(wb, col_names = FALSE)[[1]], c("only B", "both"))

  # strings of cells that were cleared before
  wb <- wb_workbook()$
    add_worksheet("A")$add_data(x = "cleared", inline_strings = FALSE)$
    add_worksheet("B")$add_data(x = "B", inline_strings = FALSE)$
    clean_sheet(sheet = "A")$
    remove_worksheet("A")

  expect_false(any(grepl("cleared", wb$sharedStrings, fixed = TRUE)))
  expect_equal(wb_to_df(wb, col_names = FALSE)[[1]], "B")

})

test_that("pivot tables and slicers of removed sheets are removed", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_workbook()$add_worksheet("data")$add_data(x = mtcars)
  df <- wb_data(wb, sheet = "data")
  for (i in c("P1", "P2", "P3")) {
    wb$add_worksheet(i)$
      add_pivot_table(x = df, sheet = i, dims = "A3", rows = "cyl", data = "disp", slicer = c("gear", "vs"), pivot_table = i)$
      add_slicer(x = df, sheet = i, dims = "E1:G8", slicer = "gear", pivot_table = i)
  }
  # a slicer on P3 is connected to the pivot table on P2
  wb$add_slicer(x = df, sheet = "P2", dims = "H1:J8", slicer = "vs", pivot_table = "P2")
  p2 <- xml_node(wb$slicers[[2]], "slicers", "slicer")
  p3 <- xml_node(wb$slicers[[3]], "slicers", "slicer")
  wb$slicers[[2]] <- sub(p2[2], "", wb$slicers[[2]], fixed = TRUE)
  wb$slicers[[3]] <- xml_add_child(wb$slicers[[3]], p2[2])
  # the name can contain any character
  old_name <- sprintf("name=\"%s\"", xml_attr(p2[2], "slicer")[[1]][["name"]])
  p2[2]            <- sub(old_name, "name=\"vs (rate) 1\"", p2[2], fixed = TRUE)
  wb$slicers[[3]]  <- sub(old_name, "name=\"vs (rate) 1\"", wb$slicers[[3]], fixed = TRUE)
  wb$drawings[[2]] <- gsub(old_name, "name=\"vs (rate) 1\"", wb$drawings[[2]], fixed = TRUE)
  p2_shape <- xml_node(wb$drawings[[2]], "xdr:wsDr", "xdr:twoCellAnchor")
  wb$drawings[[2]] <- sub(p2_shape[2], "", wb$drawings[[2]], fixed = TRUE)
  wb$drawings[[3]] <- xml_add_child(wb$drawings[[3]], p2_shape[2])

  pre <- wb$clone(deep = TRUE)
  wb$remove_worksheet("P2")

  expect_equal(nzchar(wb$pivotTables), c(TRUE, FALSE, TRUE))
  expect_equal(wb$pivotTables[-2], pre$pivotTables[-2])
  expect_equal(wb$pivotRecords[-2], pre$pivotRecords[-2])
  expect_equal(nzchar(wb$pivotRecords), c(TRUE, FALSE, TRUE))
  expect_equal(nzchar(wb$slicerCaches), c(TRUE, FALSE, TRUE, FALSE))
  expect_equal(xml_node(wb$slicers[[3]], "slicers", "slicer"), p3)
  expect_length(xml_node(wb$drawings[[3]], "xdr:wsDr", "xdr:twoCellAnchor"), 1)
  expect_length(xml_node(wb$workbook$pivotCaches, "pivotCaches", "pivotCache"), 2)

  # the position is kept when loading the file
  wb$save(tmp)
  wb2 <- wb_load(tmp)
  expect_equal(nzchar(wb2$pivotTables), c(TRUE, FALSE, TRUE))
  expect_equal(nzchar(wb2$slicerCaches), c(TRUE, FALSE, TRUE))
  wb2$save(tmp)

  cache_id <- function(x) vapply(xml_attr(x, "pivotCache"), function(y) y[["cacheId"]], "")
  caches <- xml_node(wb_load(tmp)$workbook$pivotCaches, "pivotCaches", "pivotCache")
  expect_equal(cache_id(caches), cache_id(xml_node(wb$workbook$pivotCaches, "pivotCaches", "pivotCache")))

  # the original workbook is not modified by the wrapper
  pre2 <- pre$clone(deep = TRUE)
  out <- wb_remove_worksheet(pre, "P1")
  expect_equal(pre$worksheets_rels, pre2$worksheets_rels)
  expect_equal(pre$worksheets[[2]]$relships, pre2$worksheets[[2]]$relships)

})

test_that("names local to a removed sheet are removed", {

  wb <- wb_workbook()$add_worksheet("A")$add_worksheet("B")
  wb$workbook$definedNames <- c(
    '<definedName name="x" localSheetId="0">#REF!</definedName>',
    '<definedName name="x" localSheetId="1">#REF!</definedName>',
    '<definedName name="x">1</definedName>'
  )
  wb$remove_worksheet("A")
  expect_equal(
    wb$workbook$definedNames,
    c('<definedName name="x" localSheetId="0">#REF!</definedName>', '<definedName name="x">1</definedName>')
  )

})

test_that("removing sheets of a file leaves no unused parts", {

  tmp <- temp_xlsx()
  dir <- tempfile()
  on.exit(unlink(c(tmp, dir), recursive = TRUE), add = TRUE)

  files <- c(
    "connection.xlsx", "diagram.xlsx", "form_control.xlsx", "loadExample.xlsx",
    "loadThreadComment.xlsx", "mtcars_chart.xlsx", "named_sv.xlsx",
    "pivot_notes.xlsx", "timeline.xlsx"
  )

  for (fl in files) {
    for (sheet in wb_load(testfile_path(fl))$sheet_names) {
      wb <- wb_load(testfile_path(fl))$remove_worksheet(sheet)
      suppressWarnings(wb$save(tmp))

      unlink(dir, recursive = TRUE)
      unzip(tmp, exdir = dir)
      all   <- list.files(dir, recursive = TRUE, all.files = TRUE)
      rels  <- grep("\\.rels$", all, value = TRUE)
      parts <- setdiff(all, c(rels, "[Content_Types].xml"))

      used <- unlist(lapply(rels, function(x) {
        xml <- rbindlist(xml_attr(read_xml(file.path(dir, x)), "Relationships", "Relationship"))
        if (!is.null(xml$TargetMode)) xml <- xml[xml$TargetMode != "External", ]
        basename(xml$Target)
      }))

      info <- paste(fl, sheet)
      expect_equal(setdiff(basename(parts), used), character(), info = info)
      # relationships to a location in the workbook begin with a hash
      expect_equal(setdiff(grep("#", used, value = TRUE, invert = TRUE), basename(parts)), character(), info = info)
    }
  }

})

test_that("no content of a removed sheet is left in the file", {

  tmp <- temp_xlsx()
  dir <- tempfile()
  on.exit(unlink(c(tmp, dir), recursive = TRUE), add = TRUE)

  chart <- '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>%s</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea/></c:chart></c:chartSpace>'

  sheets <- c("KEEPA", "REMOVED", "KEEPB")
  wb <- wb_workbook()
  for (x in sheets) {
    df <- data.frame(grp = paste(x, 1:2), val = 1:2, flag = paste(x, c("on", "off")))
    wb$add_worksheet(x, header = c(NA, x, NA))$
      add_data(x = df, inline_strings = FALSE)$
      add_data(dims = "A6", x = x, inline_strings = TRUE)$
      add_data_table(dims = "A10", x = df, table_name = paste0(x, "_table"))$
      add_comment(dims = "A6", comment = wb_comment(text = x, author = x))$
      add_hyperlink(dims = "A7", target = paste0("https://example.com/", x))$
      add_data_validation(dims = "B7", type = "list", value = sprintf('"%s"', x))$
      add_named_region(dims = "A1:C3", name = paste0(x, "_name"))$
      add_chart_xml(dims = "E10:K22", xml = sprintf(chart, x))

    data <- wb_data(wb, sheet = x, dims = "A1:C3")
    wb$add_pivot_table(x = data, sheet = x, dims = "A16", rows = "grp", data = "val", slicer = "flag", pivot_table = x)
    wb$add_slicer(x = data, sheet = x, dims = "A24:B32", slicer = "flag", pivot_table = x)
    wb$add_chartsheet(paste(x, "chart"))$add_chart_xml(xml = sprintf(chart, x))
  }

  count <- function(wb) {
    wb$save(tmp)
    unlink(dir, recursive = TRUE)
    unzip(tmp, exdir = dir)
    txt <- unlist(lapply(
      list.files(dir, recursive = TRUE, all.files = TRUE, full.names = TRUE),
      readLines, warn = FALSE
    ))
    vapply(sheets, function(x) sum(lengths(regmatches(txt, gregexpr(x, txt, fixed = TRUE)))), NA_integer_)
  }

  before <- count(wb)
  expect_gt(before[["REMOVED"]], 0)

  wb$remove_chartsheet("REMOVED chart")$remove_worksheet("REMOVED")
  after <- count(wb)
  expect_equal(after[["REMOVED"]], 0)
  expect_equal(after[c("KEEPA", "KEEPB")], before[c("KEEPA", "KEEPB")])

  again <- count(wb_load(tmp))
  expect_equal(again, after)

})

test_that("strings can be written after removing a sheet", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_workbook()$
    add_worksheet("A")$add_data(x = c("a1", "a2"), inline_strings = FALSE)$
    add_worksheet("B")$add_data(x = c("b1", "b2"), inline_strings = FALSE)$
    remove_worksheet("A")

  wb$save(tmp)
  for (x in list(wb, wb_load(tmp))) {
    x$add_data(sheet = "B", dims = "C1", x = c("new", "b1"), inline_strings = FALSE)
    got <- wb_to_df(x, sheet = "B", col_names = FALSE)
    expect_equal(got$A, c("b1", "b2"))
    expect_equal(got$C, c("new", "b1"))
  }

})

test_that("removing sheets works with many sheets", {

  wb <- wb_workbook()
  for (i in 1:21) wb$add_worksheet(paste0("S", i))$add_data(x = mtcars)
  df <- wb_data(wb, sheet = "S1")
  wb$add_pivot_table(x = df, sheet = "S10", dims = "N3", rows = "cyl", data = "disp", slicer = "gear", pivot_table = "pt")
  wb$add_slicer(x = df, sheet = "S10", dims = "R1:T8", slicer = "gear", pivot_table = "pt")

  wb$remove_worksheet("S1")
  rid <- vapply(xml_attr(wb$workbook$sheets, "sheet"), function(x) x[["r:id"]], "")
  expect_equal(rid, paste0("rId", 1:20))

  wb$remove_worksheet("S21")
  expect_true(nzchar(wb$slicers))
  expect_true(nzchar(wb$slicerCaches))

  wb$remove_worksheet("S10")
  expect_false(any(nzchar(wb$slicers)))

})

test_that("slicers with a wrong sheet id are not removed", {

  wb <- wb_workbook()$add_worksheet("A")$add_data(x = mtcars)$add_worksheet("B")
  x <- wb_data(wb, sheet = "A")
  for (i in c("A", "B")) {
    wb$add_pivot_table(x = x, sheet = i, dims = "N3", rows = "cyl", data = "disp", slicer = "gear", pivot_table = paste0("pt", i))
    wb$add_slicer(x = x, sheet = i, dims = "R1:T8", slicer = "gear", pivot_table = paste0("pt", i))
  }
  wb$slicerCaches[2] <- sub("tabId=\"2\"", "tabId=\"1\"", wb$slicerCaches[2], fixed = TRUE)

  wb$remove_worksheet("A")
  expect_equal(nzchar(wb$slicers), c(FALSE, TRUE))
  expect_equal(nzchar(wb$slicerCaches), c(FALSE, TRUE))

})

test_that("table slicers on other sheets are removed", {

  wb <- wb_load(testfile_path("table_slicer.xlsx"))$add_worksheet("other")

  # move the slicer to the other sheet
  rels <- wb$worksheets_rels[[1]]
  sel  <- grepl("relationships/slicer\"|relationships/drawing\"", rels)
  wb$worksheets_rels[[2]] <- rels[sel]
  wb$worksheets_rels[[1]] <- rels[!sel]
  for (i in c("slicer", "drawing")) {
    wb$worksheets[[2]]$relships[[i]] <- wb$worksheets[[1]]$relships[[i]]
    wb$worksheets[[1]]$relships[[i]] <- integer()
  }
  for (i in c("drawing", "extLst")) {
    wb$worksheets[[2]][[i]] <- wb$worksheets[[1]][[i]]
    wb$worksheets[[1]][[i]] <- character()
  }
  expect_true(any(grepl("sle:slicer ", wb$drawings, fixed = TRUE)))

  wb$remove_worksheet(1)
  expect_false(any(nzchar(wb$slicers)))
  expect_false(any(nzchar(wb$slicerCaches)))
  expect_false(any(grepl("sle:slicer ", wb$drawings, fixed = TRUE)))

})
