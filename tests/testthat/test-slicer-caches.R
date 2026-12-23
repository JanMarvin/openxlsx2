slicer_book <- function() {
  wb <- wb_workbook()$add_worksheet("data")$
    add_data(x = data.frame(a = c("x", "y"), d = as.Date("2024-01-01") + 0:1, v = 1:2))
  df <- wb_data(wb, sheet = "data")
  for (s in c("one", "two")) {
    wb$add_worksheet(s)$add_pivot_table(
      df, sheet = s, rows = "a", data = "v", slicer = "a", timeline = "d", pivot_table = s
    )
    wb$add_slicer(df, dims = "E1:F9", sheet = s, slicer = "a", pivot_table = s)
    wb$add_timeline(df, dims = "H1:L7", sheet = s, timeline = "d", pivot_table = s)
  }
  wb
}

test_that("removing slicers and timelines of the second sheet keeps the first", {
  wb <- slicer_book()
  first <- c(wb$slicerCaches[1], wb$timelineCaches[1])
  wb$remove_slicer(sheet = "two")$remove_timeline(sheet = "two")
  expect_identical(wb$slicerCaches, c(first[1], ""))
  expect_identical(wb$timelineCaches, c(first[2], ""))
  expect_length(grep("slicerCache1.xml", wb$workbook.xml.rels, fixed = TRUE), 1L)
  expect_length(grep("slicerCache2.xml", wb$workbook.xml.rels, fixed = TRUE), 0L)
})

test_that("slicers and timelines are added next to other workbook extensions", {
  x14 <- '<ext uri="{79F54976-1DA5-4618-B147-4CDE4B953A38}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:workbookPr/></ext>'
  x15 <- '<ext uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:workbookPr chartTrackingRefBase="1"/></ext>'
  wb <- wb_workbook()$add_worksheet("data")$
    add_data(x = data.frame(a = c("x", "y"), b = c("p", "q"), d = as.Date("2024-01-01") + 0:1, v = 1:2))
  wb$workbook$extLst <- paste0("<extLst>", x14, x15, "</extLst>")
  df <- wb_data(wb, sheet = "data")
  wb$add_worksheet("p")$add_pivot_table(df, sheet = "p", rows = "a", data = "v", slicer = c("a", "b"), timeline = "d", pivot_table = "p")
  wb$add_slicer(df, dims = "E1:F9", sheet = "p", slicer = "a", pivot_table = "p")
  wb$add_slicer(df, dims = "E11:F19", sheet = "p", slicer = "b", pivot_table = "p")
  wb$add_timeline(df, dims = "H1:L7", sheet = "p", timeline = "d", pivot_table = "p")
  ext <- xml_node(wb$workbook$extLst, "extLst", "ext")
  expect_length(ext, 4L)
  expect_identical(ext[1:2], c(x14, x15))
  expect_length(xml_node(ext[3], "ext", "x14:slicerCaches", "x14:slicerCache"), 2L)
  expect_length(xml_node(ext[4], "ext", "x15:timelineCacheRefs", "x15:timelineCacheRef"), 1L)
})

test_that("large whole numbers are not written in scientific notation", {
  expect_identical(as_xml_attr(300000), "300000")
  expect_identical(as_xml_attr(c(1, 0.5, 1e5, NA)), c("1", "0.5", "100000", NA))
  expect_identical(as_xml_attr(100000L), "100000")
  expect_identical(as_xml_attr(TRUE), "1")
  expect_identical(as_xml_attr(factor("a")), "a")
  wb <- wb_workbook()$add_worksheet("data")$add_data(x = data.frame(a = c("x", "y"), v = 1:2))
  df <- wb_data(wb, sheet = "data")
  wb$add_worksheet("p")$add_pivot_table(df, sheet = "p", rows = "a", data = "v", slicer = "a", pivot_table = "p")
  wb$add_slicer(df, sheet = "p", slicer = "a", pivot_table = "p", params = list(row_height = 300000))
  expect_identical(xml_attr(wb$slicers, "slicers", "slicer")[[1]][["rowHeight"]], "300000")
})
