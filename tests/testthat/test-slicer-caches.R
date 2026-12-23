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
