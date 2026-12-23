test_that("fill merged cells", {
  wb <- wb_workbook()
  wb$add_worksheet("sheet1")
  wb$add_data(1, data.frame("A" = 1, "B" = 2))
  wb$add_data(1, 2, start_row = 2, start_col = 2)
  wb$add_data(1, 3, start_row = 2, start_col = 3)
  wb$add_data(1, 4, start_row = 2, start_col = 4)
  wb$add_data(1, t(matrix(1:4, 4, 4)), start_row = 3, start_col = 1, col_names = FALSE)

  wb$merge_cells(1, wb_dims(rows = 1, cols = 2:4))
  wb$merge_cells(1, wb_dims(rows = 3, cols = 2:4))
  wb$merge_cells(1, wb_dims(rows = 4, cols = 2:4))
  wb$merge_cells(1, wb_dims(rows = 5, cols = 2:4))

  tmp_file <- temp_xlsx()
  on.exit(unlink(tmp_file), add = TRUE)

  wb_save(wb, tmp_file)

  # in openxlsx X3 and X4 because of name fixing
  expect_equal(names(read_xlsx(tmp_file, fill_merged_cells = FALSE)), c("A", "B", NA_character_, NA_character_))
  expect_equal(names(read_xlsx(tmp_file, fill_merged_cells = TRUE)), c("A", "B", "B", "B"))

  r1 <- data.frame("A" = rep(1, 5), "B" = rep(2, 5), "NA1" = rep(3, 5), "NA2" = rep(4, 5))
  rnams <- as.character(seq(2, length.out = nrow(r1)))
  dimnames(r1) <-  list(rnams, c("A", "B", NA_character_, NA_character_))

  r2 <- data.frame("A" = rep(1, 5), "B" = rep(2, 5), "B1" = c(3, 2, 2, 2, 3), "B2" = c(4, 2, 2, 2, 4))
  dimnames(r2) <-  list(rnams, c("A", "B", "B", "B"))

  r2_1 <- r2[1:5, 1:3]
  names(r2_1) <- c("A", "B", "B")

  expect_equal(read_xlsx(tmp_file, fill_merged_cells = FALSE), r1, ignore_attr = TRUE)
  expect_equal(read_xlsx(tmp_file, fill_merged_cells = TRUE), r2, ignore_attr = TRUE)

  expect_equal(read_xlsx(tmp_file, cols = 1:3, fill_merged_cells = TRUE), r2_1, ignore_attr = TRUE)
  expect_equal(read_xlsx(tmp_file, rows = 1:3, fill_merged_cells = TRUE), r2[1:2, ], ignore_attr = TRUE)
  expect_equal(read_xlsx(tmp_file, cols = 1:3, rows = 1:4, fill_merged_cells = TRUE), r2_1[1:3, ], ignore_attr = TRUE)
})

test_that("merge and unmerge cells", {

  wb <- wb_workbook()$add_worksheet()$merge_cells(dims = wb_dims(rows = 1:2, cols = 1:2))

  expect_error(wb$merge_cells(dims = wb_dims(rows = 1:2, cols = 1:2)), "Remove existing merge first.")
  expect_silent(wb$unmerge_cells(dims = wb_dims(rows = 1:2, cols = 1:2)))
  expect_silent(wb$merge_cells(dims = wb_dims(rows = 1:2, cols = 1:2)))

})

test_that("fill merged NA cells", {
  wb <- wb_workbook()
  wb$add_worksheet("sheet1")
  wb$add_data(1, t(matrix(c(1:3, NA_real_), 4, 4)), start_row = 3, start_col = 1, col_names = FALSE)

  wb$merge_cells(1, wb_dims(rows = 1:4, cols = 4))

  tmp_file <- temp_xlsx()
  on.exit(unlink(tmp_file), add = TRUE)

  wb_save(wb, tmp_file)

  r1 <- t(matrix(c(1:3, NA_real_), 4, 4))
  expect_equal(as.matrix(read_xlsx(tmp_file, fill_merged_cells = FALSE,
                                   row_names = FALSE, col_names = FALSE)),
               r1,
               ignore_attr = TRUE)

  expect_equal(as.matrix(read_xlsx(tmp_file, fill_merged_cells = TRUE,
                                   row_names = FALSE, col_names = FALSE)),
               r1,
               ignore_attr = TRUE)
})

test_that("solving merge conflicts works", {
  wb <- wb_workbook()$add_worksheet()
  wb$merge_cells(dims = "A1:B2")
  wb$merge_cells(dims = "G1:K2")

  # first solve replacing A1:B2
  wb$merge_cells(dims = "A1:C3", solve = TRUE)

  exp <- c("<mergeCell ref=\"G1:K2\"/>", "<mergeCell ref=\"A1:C3\"/>")
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(exp, got)

  # second solve replace A1:C3 and parts of G1:K2
  wb$merge_cells(dims = "A1:J7", solve = TRUE)

  exp <- c("<mergeCell ref=\"K1:K2\"/>", "<mergeCell ref=\"A1:J7\"/>")
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(exp, got)

  # third solve replace both parts with single merge
  wb$merge_cells(dims = "A1:Z8", solve = TRUE)

  exp <- "<mergeCell ref=\"A1:Z8\"/>"
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(exp, got)

  # fourth solve insert into merged cell region
  wb$merge_cells(dims = "B2:D4", solve = TRUE)

  exp <- c(
    "<mergeCell ref=\"A1:A8\"/>", "<mergeCell ref=\"E1:Z8\"/>",
    "<mergeCell ref=\"B1:D1\"/>", "<mergeCell ref=\"B5:D8\"/>",
    "<mergeCell ref=\"B2:D4\"/>"
  )
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(exp, got)

})

test_that("merging with direction works", {
  wb <- wb_workbook()$add_worksheet()$
    merge_cells(dims = "A1:C3", direction = "row")$
    merge_cells(dims = "A4:C6", direction = "col")

  exp <- c("<mergeCell ref=\"A1:C1\"/>", "<mergeCell ref=\"A2:C2\"/>",
           "<mergeCell ref=\"A3:C3\"/>", "<mergeCell ref=\"A4:A6\"/>",
           "<mergeCell ref=\"B4:B6\"/>", "<mergeCell ref=\"C4:C6\"/>")
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(exp, got)
})

test_that("solving merges that overlap an existing merge", {
  wb <- wb_workbook()$add_worksheet()$merge_cells(dims = "A1:C5")
  wb$merge_cells(dims = "A2:C3", solve = TRUE)
  exp <- c('<mergeCell ref="A1:C1"/>', '<mergeCell ref="A4:C5"/>', '<mergeCell ref="A2:C3"/>')
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(got, exp)

  wb <- wb_workbook()$add_worksheet()$merge_cells(dims = "A1:C5")
  wb$merge_cells(dims = "A1:C2", solve = TRUE)
  exp <- c('<mergeCell ref="A3:C5"/>', '<mergeCell ref="A1:C2"/>')
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(got, exp)

  wb <- wb_workbook()$add_worksheet()$merge_cells(dims = "A1:E3")
  wb$merge_cells(dims = "B1:C3", solve = TRUE)
  exp <- c('<mergeCell ref="A1:A3"/>', '<mergeCell ref="D1:E3"/>', '<mergeCell ref="B1:C3"/>')
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(got, exp)

  wb <- wb_workbook()$add_worksheet()$merge_cells(dims = "A1:E5")
  wb$merge_cells(dims = "B2:C3", solve = TRUE)
  exp <- c(
    '<mergeCell ref="A1:A5"/>', '<mergeCell ref="D1:E5"/>',
    '<mergeCell ref="B1:C1"/>', '<mergeCell ref="B4:C5"/>',
    '<mergeCell ref="B2:C3"/>'
  )
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(got, exp)
})

test_that("filling merged cells preserves dates", {
  dates <- as.Date(c("2025-03-05", NA, NA, "2025-03-07"))
  wb <- wb_workbook()$add_worksheet()$
    add_data(x = data.frame(dt = dates))$
    merge_cells(dims = "A2:A4")

  got <- wb_to_df(wb, fill_merged_cells = TRUE)$dt
  exp <- dates[c(1, 1, 1, 4)]
  expect_equal(got, exp)
})

test_that("filling merged cells reads the first cell outside dims", {
  wb <- wb_workbook()$add_worksheet()$
    add_data(x = "a", dims = "A1")$
    add_data(x = as.Date("2025-03-05"), dims = "A2")$
    merge_cells(dims = "A1:B1")$
    merge_cells(dims = "A2:C2")

  got <- wb_to_df(wb, dims = "B1", col_names = FALSE, fill_merged_cells = TRUE)$B
  expect_equal(got, "a")

  got <- wb_to_df(wb, dims = "C2", col_names = FALSE, fill_merged_cells = TRUE)$C
  expect_equal(got, as.Date("2025-03-05"))
})

test_that("filling merged cells keeps the type of the first cell", {
  wb <- wb_workbook()$add_worksheet()$
    add_data(dims = "A1", x = "text", col_names = FALSE)$
    add_data(dims = "A3", x = 3.5, col_names = FALSE)$
    add_data(dims = "A5", x = TRUE, col_names = FALSE)$
    add_data(dims = "A7", x = as.POSIXct("2024-05-06 07:08:09", tz = "UTC"), col_names = FALSE)$
    add_numfmt(dims = "A7", numfmt = "yyyy-mm-dd hh:mm:ss")$
    merge_cells(dims = "A1:A2")$
    merge_cells(dims = "A3:A4")$
    merge_cells(dims = "A5:A6")$
    merge_cells(dims = "A7:A8")

  got <- wb_to_df(wb, dims = "A1:A8", col_names = FALSE, fill_merged_cells = TRUE, convert = FALSE, detect_dates = FALSE)$A
  exp <- c("text", "text", "3.5", "3.5", "TRUE", "TRUE", "45418.2973263889", "45418.2973263889")
  expect_equal(got, exp)

  got <- wb_to_df(wb, dims = "A1:A4", col_names = FALSE, fill_merged_cells = TRUE)$A
  expect_equal(got, c("text", "text", "3.5", "3.5"))

  got <- wb_to_df(wb, dims = "A7:A8", col_names = FALSE, fill_merged_cells = TRUE)$A
  expect_equal(got, rep(as.POSIXct("2024-05-06 07:08:09", tz = "UTC"), 2), ignore_attr = TRUE)

  got <- wb_to_df(wb, dims = "A7:A8", col_names = FALSE, fill_merged_cells = FALSE)$A
  expect_true(is.na(got[2]))
})

test_that("filling merged cells reads cached formula results", {
  wb <- wb_workbook()$add_worksheet()$
    add_formula(dims = "A1", x = "1+2")$
    add_formula(dims = "A3", x = "\"ab\"&\"c\"")$
    add_formula(dims = "A5", x = "1=1")$
    add_formula(dims = "A7", x = "1/0")

  cc <- wb$worksheets[[1]]$sheet_data$cc
  cc$v[cc$r == "A1"] <- "3"
  cc$v[cc$r == "A3"] <- "abc"
  cc$c_t[cc$r == "A3"] <- "str"
  cc$v[cc$r == "A5"] <- "1"
  cc$c_t[cc$r == "A5"] <- "b"
  cc$v[cc$r == "A7"] <- "#DIV/0!"
  cc$c_t[cc$r == "A7"] <- "e"
  wb$worksheets[[1]]$sheet_data$cc <- cc

  wb$merge_cells(dims = "A1:A2")$
    merge_cells(dims = "A3:A4")$
    merge_cells(dims = "A5:A6")$
    merge_cells(dims = "A7:A8")

  got <- wb_to_df(wb, dims = "A1:A8", col_names = FALSE, fill_merged_cells = TRUE)$A
  expect_equal(got, c("3", "3", "abc", "abc", "TRUE", "TRUE", "#DIV/0!", "#DIV/0!"))

  got <- wb_to_df(wb, dims = "A1:A8", col_names = FALSE, fill_merged_cells = TRUE, show_formula = TRUE)$A
  expect_equal(as.character(got), c("1+2", "1+2", "\"ab\"&\"c\"", "\"ab\"&\"c\"", "1=1", "1=1", "1/0", "1/0"))
})

test_that("filling merged cells works with empty and hidden first cells", {
  wb <- wb_workbook()$add_worksheet()$
    add_data(x = data.frame(k = c("a", "b", "c", "d"), d = as.Date("2024-03-01") + 0:3))$
    merge_cells(dims = "B3:B4")$
    merge_cells(dims = "A6:B6")$
    set_row_heights(rows = 3, hidden = TRUE)

  got <- wb_to_df(wb, rows = 1:5, skip_hidden_rows = TRUE, fill_merged_cells = TRUE)
  expect_equal(rownames(got), c("2", "4", "5"))
  expect_equal(got$d[2], as.Date("2024-03-02"))

  got <- wb_to_df(wb, dims = "A6:B6", col_names = FALSE, fill_merged_cells = TRUE)
  expect_equal(dim(got), c(1L, 2L))
  expect_true(all(is.na(got)))
})

test_that("filling merged cells reads each sheet's own merges", {
  wb <- wb_workbook()$add_worksheet()$add_worksheet()$
    add_data(sheet = 1, dims = "A1", x = as.Date("2024-03-01"), col_names = FALSE)$
    add_data(sheet = 2, dims = "A1", x = "two", col_names = FALSE)$
    merge_cells(sheet = 1, dims = "A1:A2")$
    merge_cells(sheet = 2, dims = "A1:B1")

  expect_equal(wb_to_df(wb, sheet = 1, dims = "A1:A2", col_names = FALSE, fill_merged_cells = TRUE)$A, rep(as.Date("2024-03-01"), 2))
  expect_equal(unname(unlist(wb_to_df(wb, sheet = 2, dims = "A1:B1", col_names = FALSE, fill_merged_cells = TRUE))), c("two", "two"))
})

test_that("merging several dims in one call works", {
  wb <- wb_workbook()$add_worksheet()
  wb$merge_cells(dims = "A1:C3,E1:F2")

  # the dims must not intersect with each other
  expect_error(wb$merge_cells(dims = "H1:I2,I2:J3"), "Remove existing merge first.")

  exp <- c("<mergeCell ref=\"A1:C3\"/>", "<mergeCell ref=\"E1:F2\"/>")
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(got, exp)

  # merges added in the same call are kept
  wb$merge_cells(dims = "B1:B5,C1:C5", solve = TRUE)

  exp <- c(
    "<mergeCell ref=\"A1:A3\"/>", "<mergeCell ref=\"E1:F2\"/>",
    "<mergeCell ref=\"B1:B5\"/>", "<mergeCell ref=\"C1:C5\"/>"
  )
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(got, exp)

  wb$unmerge_cells(dims = "A1:B1,F2")
  got <- wb$worksheets[[1]]$mergeCells
  expect_equal(got, exp[4])

  wb$unmerge_cells(dims = "A1:Z9")
  expect_length(wb$worksheets[[1]]$mergeCells, 0)
})
