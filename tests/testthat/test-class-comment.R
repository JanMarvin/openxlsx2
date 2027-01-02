testsetup()

test_that("class wbComment works", {
  expect_null(assert_comment(wb_comment()))
})

test_that("wb_comment() works", {
  # error checking
  expect_error(wb_comment("hi", width = 1:2), regexp = "width must be a")

  expect_error(wb_comment("hi", height = 1:2))

  expect_error(wb_comment(text = "x", author = "", width = c(1, 2)), "width must be a single")
})


test_that("comments", {
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")

  # write comment without author
  c1 <- wb_comment(text = "this is a comment", author = "")
  wb <- wb_add_comment(wb, 1, dims = "B10", comment = c1)

  # Write another comment with author information
  c2 <- wb_comment(text = "this is another comment", author = "Marco Polo")
  wb <- wb_add_comment(wb, 1, dims = "C10", comment = c2)

  # write a styled comment with system author
  s1 <- create_font(b = "true", color = wb_colour(hex = "FFFF0000"), sz = "12")
  s2 <- create_font(color = wb_colour(hex = "FF000000"), sz = "9")
  c3 <- wb_comment(text = c("This Part Bold red\n\n", "This part black"), style = c(s1, s2))

  expect_silent(wb$add_comment(1, dims = "F1", comment = c3))

  expect_length(wb$comments, 1)
  expect_length(wb$comments[[1]], 3)

  expect_silent(wb$remove_comment(1, dims = "B10"))

  expect_length(wb$comments, 1)
  expect_length(wb$comments[[1]], 2)

  expect_silent(wb_save(wb, tmp))

  # write on second sheet
  wb <- wb_workbook()
  wb$add_worksheet()
  wb$add_worksheet()

  # write comment without author
  c1 <- wb_comment(text = "this is a comment", author = "")
  wb$add_comment(dims = "B10", comment = c1)

  expect_silent(wb$save(tmp))
})


test_that("load comments", {

  fl <- testfile_path("pivot_notes.xlsx")
  wb <- wb_load(fl)

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  wb$save(temp)

  tempd <- temp_dir("comment_ext")

  unzip(temp, exdir = tempd)
  comments <- dir(path = paste0(tempd, "/xl"), pattern = "comment")

  expect_equal(c("comments1.xml", "comments2.xml"), comments)
  unlink(tempd, recursive = TRUE)

  ## add a new comment to a workbook that has comments
  c1 <- wb_comment(text = "this is a comment", author = "")
  expect_silent(wb$add_comment(5, dims = "B10", comment = c1))

  wb$save(temp)

  tempd <- temp_dir("comment_ext")
  unzip(temp, exdir = tempd)
  comments <- dir(path = paste0(tempd, "/xl"), pattern = "comment")

  expect_equal(c("comments1.xml", "comments2.xml", "comments3.xml"), comments)
  unlink(tempd, recursive = TRUE)

})

test_that("wb_add_comment", {

  c1 <- wb_comment(text = "this is a comment", author = "")

  wb <- wb_workbook()$add_worksheet()$add_comment(dims = "A1", comment = c1)

  wb2 <- wb_workbook()$
    add_worksheet()$
    add_comment(dims = "A1", comment = c1)

  expect_equal(wb$comments, wb2$comments)


  expect_error(
    wb_workbook()$add_worksheet()$add_comment(dims = "A1"),
    'argument "comment" is missing, with no default'
  )
})

test_that("wb_add_comment() works without supplying a wbComment object.", {
  # Do not alter the workspace

  op <- options("openxlsx2.creator" = "user")
  on.exit(options(op), add = TRUE)

  # Using the new default values of wb_comment() (options("openxlsx2.creators))
  wb <- wb_workbook()$add_worksheet()$add_comment(comment = "this is a comment", dims = "A1")

  c2 <- wb_comment(text = "this is a comment")
  wb2 <- wb_workbook()$
    add_worksheet()$
    add_comment(dims = "A1", comment =  c2)
  # wb_comment() defaults and comment = "text" defaults are the same.
  expect_equal(wb$comments, wb2$comments)

  # The wrapper behaves the same
  wb3 <- wb_workbook()$add_worksheet()$add_comment(comment = "this is a comment")
  expect_equal(wb$comments, wb3$comments)

})


test_that("wb_remove_comment", {

  c1 <- wb_comment(text = "this is a comment", author = "")
  wb <- wb_workbook()$
    add_worksheet()$
    add_comment(dims = "A1", comment = c1)$
    remove_comment(dims = "A1")

  # deprecated col / row code
  wb2 <- wb_workbook()$add_worksheet()
  expect_warning(
    wb2$add_comment(col = "A", row = 1, comment = c1),
    "'col/row' is deprecated."
  )
  expect_warning(
    wb2$remove_comment(col = "A", row = 1),
    "'col/row/gridExpand' is deprecated."
  )

  expect_equal(wb$comments, wb2$comments)

})

test_that("print comment", {

  c2 <- wb_comment(text = "this is another comment",
                   author = "Marco Polo")
  got <- capture_output(print(c2), print = TRUE)
  exp <- "Author: Marco Polo\nText:\n Marco Polo:\nthis is another comment\n\nStyle:\nFont name: Aptos Narrow\nFont size: 11\nFont color: #000000"
  expect_equal(got, exp)

})

test_that("removing comment sheet works", {

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  c1 <- wb_comment(text = "this is a comment", author = "")

  wb <- wb_workbook()$
    add_worksheet("Sheet 1")$
    add_comment(dims = "B10", comment = c1)$
    add_worksheet()$
    remove_worksheet(1)

  expect_silent(wb$save(temp))

})

test_that("fmt_txt in comment", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  txt <- fmt_txt("Hello ", bold = TRUE) + fmt_txt("World")
  c1 <- wb_comment(text = txt, author = "bla")

  wb <- wb_workbook()$add_worksheet()$add_comment(dims = "B10", comment = c1)
  expect_silent(wb$save(tmp))

  wb <- wb$load(tmp)

  exp <- c(
    "<t xml:space=\"preserve\">bla:</t>", "<t xml:space=\"preserve\">\n</t>",
    "<t xml:space=\"preserve\">Hello </t>", "<t>World</t>"
  )
  got <- wb$comments[[1]][[1]]$comment
  expect_equal(exp, got)

})

test_that("threaded comments work", {

  wb <- wb_workbook()$add_worksheet()

  wb$add_person(name = "Kirk")
  wb$add_person(name = "Uhura")
  wb$add_person(name = "Spock")
  wb$add_person(name = "Scotty")

  kirk_id <- wb$get_person(name = "Kirk")$id
  uhura_id <- wb$get_person(name = "Uhura")$id
  spock_id <- wb$get_person(name = "Spock")$id
  scotty_id <- wb$get_person(name = "Scotty")$id

  # write a comment to a thread, reply to one and solve some
  wb$
    add_thread(dims = "A1", comment = "wow it works!", person_id = kirk_id)$
    add_thread(dims = "A2", comment = "indeed", person_id = uhura_id, resolve = TRUE)$
    add_thread(dims = "A1", comment = "fascinating", person_id = spock_id, reply = TRUE)

  exp <- data.frame(
    ref = c("A1", "A1"),
    displayName = c("Kirk", "Spock"),
    text = c("wow it works!", "fascinating"),
    done = c("0", ""),
    stringsAsFactors = FALSE
  )
  got <- wb_get_thread(wb, dims = "A1")[, -1]
  # somehow the row ordering differs for parallel and non-parallel testthat runs
  expect_equal(exp[order(got$displayName), ], got, ignore_attr = TRUE)

  exp <- "[Threaded comment]\n\nYour spreadsheet software allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of a certain spreadsheet software.\n\nComment: wow it works!\nReplie:fascinating"
  got <- wb_get_comment(wb, dims = "A1")$comment
  expect_equal(exp, got)

  # start a new thread
  wb$add_thread(dims = "A1", comment = "oops", person_id = kirk_id)

  exp <- data.frame(
    ref = "A1",
    displayName = "Kirk",
    text = "oops",
    done = "0",
    stringsAsFactors = FALSE
  )
  got <- wb_get_thread(wb, dims = "A1")[, -1]
  expect_equal(exp, got)

  wb$add_worksheet()$
    add_thread(dims = "A1", comment = "hmpf", person_id = scotty_id)

  exp <- data.frame(
    ref = "A1",
    displayName = "Scotty",
    text = "hmpf",
    done = "0",
    stringsAsFactors = FALSE
  )
  got <- wb_get_thread(wb, dims = "A1")[, -1]
  expect_equal(exp, got)

  wb <- wb_workbook()$add_worksheet()
  expect_equal(wb$get_thread(), NULL)

})

test_that("thread option works", {

  wb <- wb_workbook()$add_worksheet()
  wb$add_person(name = "Kirk")
  wb$add_thread(comment = "works")

  exp <- "works"
  got <- wb_get_thread(wb)$text
  expect_equal(exp, got)

})

test_that("background images work", {

  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")

  # file extension must be png or jpeg, not jpg?
  tmp <- tempfile(fileext = ".png")
  png(filename = tmp, bg = "transparent")
  plot(1:10)
  rect(1, 5, 3, 7, col = "white")
  dev.off()

  # write comment without author
  c1 <- wb_comment(text = "this is a comment", author = "", visible = TRUE)
  wb$add_comment(dims = "B12", comment = c1, file = tmp)

  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  wb$add_worksheet()$add_image(dims = "C5", file = img, width = 6, height = 5)
  wb$add_comment(dims = "B12", comment = c1)

  wb$add_worksheet()

  # file extension must be png or jpeg, not jpg?
  tmp2 <- tempfile(fileext = ".png")
  png(filename = tmp2, bg = "transparent")
  barplot(1:10)
  dev.off()

  # write comment without author
  c1 <- wb_comment(text = "this is a comment", author = "", visible = TRUE)
  wb$add_comment(dims = "G12", comment = c1, file = tmp2)
  wb$add_comment(dims = "G12", sheet = 1, comment = c1, file = tmp2)

  expect_length(wb$vml, 3)
  expect_length(wb$vml_rels, 3)
  expect_length(wb$vml_rels[[1]], 2)
  expect_null(wb$vml_rels[[2]])
  expect_length(wb$vml_rels[[3]], 1)

})

test_that("More than two background images work", {

  tmp <- tempfile(fileext = ".png")
  png(filename = tmp, bg = "transparent")
  plot(1:10)
  dev.off()

  c1 <- wb_comment(text = "Comm1", author = "", visible = TRUE)

  wb <- wb_workbook()$
    add_worksheet()$
    add_comment(dims = "A2", comment = c1, file = tmp)$
    add_comment(dims = "A3", comment = c1, file = tmp)$
    add_comment(dims = "A4", comment = c1, file = tmp)$
    add_worksheet()$
    add_comment(dims = "A2", comment = c1, file = tmp)

  exp <- list(
    c(
      "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image1.png\"/>",
      "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image2.png\"/>",
      "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image3.png\"/>"
    ),
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image4.png\"/>"
  )
  got <- wb$vml_rels
  expect_equal(exp, got)

})

test_that("background colors work", {

  wb <- wb_workbook()$add_worksheet()

  txt <- fmt_txt("This Part Bold red\n\n", bold = TRUE, size = 12, color = wb_color("red")) +
    fmt_txt("This part black", size = 9, color = wb_color("black"))

  wb$add_comment(sheet = 1, dims = wb_dims(3, 6), comment = wb_comment(text = txt), color = wb_color("green"))

  expect_match(wb$vml[[1]], "fillcolor=\"#00FF00\"")

})

test_that("wb_get_comment works", {
  wb <- wb_workbook()$
    add_worksheet()

  # Add a comment to cell A1
  c1 <- wb_comment(text = "This is a sample comment.", author = "openxlsx2 authors")

  wb$add_comment(
    dims = "B2",
    comment = c1
  )

  exp <- data.frame(ref = "B2",
                    author = "openxlsx2 authors",
                    comment = "openxlsx2 authors: \n This is a sample comment.",
                    cmmt_id = 1L,
                    stringsAsFactors = FALSE)
  got <- wb$get_comment(dims = "B2")
  expect_equal(exp, got)

  wb$remove_comment(dims = "B2")
  expect_equal(list(), wb$get_comment(dims = "B2"))

  wb$add_comment(
    dims = "B2",
    comment = "foo"
  )
  got <- wb$get_comment(dims = "B2")
  expect_equal(1L, nrow(got))
})

test_that("removing comment from second sheet works", {

  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  c1 <- wb_comment(text = "this is a comment", author = "")

  wb <- wb_workbook()$
    add_worksheet("Sheet 1")$
    add_worksheet("Sheet 2")$
    add_comment(dims = "B10", comment = c1)$
    remove_comment(dims = "B10")

  expect_silent(wb$save(temp))

  wb <- wb_workbook()$
    add_worksheet("Sheet 1")$
    add_worksheet("Sheet 2")$
    add_comment(dims = "B10", comment = c1)$
    add_comment(dims = "D10", comment = c1)$
    add_comment(dims = "B12", comment = c1)

  wb$remove_comment(sheet = "Sheet 2", dims = "B10")
  wb$remove_comment(sheet = "Sheet 2", dims = "D10")
  expect_warning(wb$remove_comment(sheet = "Sheet 2", dims = "G12"), "no comment to remove")
  wb$remove_comment(sheet = "Sheet 2", dims = "B12")

  expect_silent(wb$save(temp))
  expect_equal(list(), wb$comments)
  expect_equal(list(), wb$vml)

})

test_that("get_comment works", {

  c1 <- wb_comment(text = "this is a comment", author = "")
  c2 <- wb_comment(text = "this too", author = "")

  wb <- wb_workbook()$
    add_worksheet("s1")$
    add_comment(dims = "A1", comment = c1)$
    add_worksheet("s2")$
    add_comment(dims = "A1", comment = c2)

  exp <- data.frame(
    ref = "A1", author = "", comment = "this is a comment", cmmt_id = 1L,
    stringsAsFactors = FALSE
  )
  got <- wb$get_comment(sheet = "s1", dims = "A1")
  expect_equal(got, exp)

  exp <- data.frame(
    ref = "A1", author = "", comment = "this too", cmmt_id = 2L,
    stringsAsFactors = FALSE
  )
  got <- wb$get_comment(sheet = "s2", dims = "A1")
  expect_equal(got, exp)

})

test_that("threaded comment: excaping XML works", {
  wb <- wb_workbook(creator = "John Doe")
  wb <- wb_add_worksheet(wb)
  wb <- wb_add_person(wb, name = "John Doe")
  pid <- wb$get_person("John Doe")$id

  cmt <- 'Five is < Twenty'
  wb <- wb_add_thread(wb, sheet = 1, dims = "A1", person_id = pid, comment = cmt)

  expect_equal(wb$get_thread()$text, cmt)
  expect_true(grepl(cmt, wb$get_comment()$comment))
})

test_that("comments can be added to several cells at once", {

  wb <- wb_workbook()$add_worksheet()
  wb$add_comment(dims = c("A1", "A1", "C3"), comment = "x")
  expect_equal(wb_get_comment(wb)$ref, c("A1", "C3"))

  wb <- wb_workbook()$add_worksheet()
  wb$add_comment(dims = "A1:B2", comment = "x")
  expect_equal(wb_get_comment(wb)$ref, c("A1", "A2", "B1", "B2"))

  wb <- wb_workbook()$add_worksheet()
  wb$add_comment(dims = "A1,B2", comment = "x")
  expect_equal(wb_get_comment(wb)$ref, c("A1", "B2"))

  wb$remove_comment(dims = c("A1", "B2"))
  expect_length(wb_get_comment(wb), 0L)

  expect_error(wb$add_comment(dims = NA_character_, comment = "x"), "must be a character vector")

})

test_that("comment text with several elements uses one style per element", {

  s1 <- create_font(b = "true")
  s2 <- create_font(i = "true")
  s3 <- create_font(u = "single")

  cmt <- wb_comment(text = c("a", "b", "c"), style = c(s1, s2, s3), author = "")
  wb <- wb_workbook()$add_worksheet()$add_comment(dims = "A1", comment = cmt)

  got <- wb$comments[[1]][[1]]
  expect_equal(got$comment, c("a", "b", "c"))
  expect_match(got$style[1], "<b val=\"true\"/>", fixed = TRUE)
  expect_match(got$style[2], "<i val=\"true\"/>", fixed = TRUE)
  expect_match(got$style[3], "<u val=\"single\"/>", fixed = TRUE)

  cmt <- wb_comment(text = c("a", "b", "c"), author = "")
  wb <- wb_workbook()$add_worksheet()$add_comment(dims = "A1", comment = cmt)

  got <- wb$comments[[1]][[1]]
  expect_equal(got$comment, c("a", "b", "c"))
  expect_equal(length(got$style), 3L)
  expect_equal(length(unique(got$style)), 1L)

  expect_error(
    wb_comment(text = c("a", "b", "c"), style = c(s1, s2), author = ""),
    "`style` must be of length one or of the same length as `text`"
  )

})

test_that("threads check reply and resolve", {

  wb <- wb_workbook()$add_worksheet()$add_person(name = "me")

  expect_error(wb$add_thread(dims = "A1", comment = "x", reply = -1), "`reply` must be TRUE or FALSE")
  expect_error(wb$add_thread(dims = "A1", comment = "x", resolve = NA), "`resolve` must be TRUE or FALSE")

})

test_that("relationship ids of threads are unique", {

  wb <- wb_workbook()$
    add_worksheet()$
    add_data_table(x = data.frame(a = 1:2), table_name = "tbl_a")$
    add_data_table(dims = "C1", x = data.frame(b = 1:2), table_name = "tbl_b")$
    remove_tables(table = "tbl_a")$
    add_person(name = "someone")
  wb$add_thread(dims = "E1", comment = "text", person_id = wb$get_person(name = "someone")$id)

  rels <- rbindlist(xml_attr(wb$worksheets_rels[[1]], "Relationship"))
  expect_equal(anyDuplicated(rels$Id), 0)

})

test_that("comments and form controls can share a sheet", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)
  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")

  # the vml drawing of sheet B has no relationship
  wb <- wb_workbook()$
    add_worksheet("A")$
    add_comment(dims = "A1", comment = wb_comment("A"), file = img)$
    add_worksheet("B")$
    add_form_control(dims = "E2")
  suppressWarnings(wb$clone_worksheet(old = "B", new = "C"))
  expect_length(wb$vml_rels, 3)

  wb$add_comment(sheet = "B", dims = "A1", comment = wb_comment("B"), file = img)
  wb$add_comment(sheet = "B", dims = "A2", comment = wb_comment("B"), file = img)
  expect_match(wb$vml_rels[[2]][2], "rId2", fixed = TRUE)
  expect_silent(wb$save(tmp))

  # one of the images is removed with its comment
  wb$remove_comment(sheet = "B", dims = "A1")
  expect_length(wb$vml_rels[[2]], 1)
  expect_length(wb$media, 2)

  # the form control remains
  expect_true(any(grepl("Extension=\"vml\"", wb$Content_Types, fixed = TRUE)))
  wb$remove_comment(sheet = "B", dims = "A2")
  expect_match(wb$vml[[2]], "_x0000_t201", fixed = TRUE)
  expect_length(wb$media, 1)
  expect_silent(wb$save(tmp))

  wb$add_comment(sheet = "B", dims = "A3", comment = "again")
  expect_silent(wb$save(tmp))
  expect_equal(wb_load(tmp)$get_comment(sheet = "B")$ref, "A3")

})

test_that("an image is removed with the only comment", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")
  wb <- wb_workbook()$
    add_worksheet()$
    add_comment(dims = "A1", comment = wb_comment("text"), file = img)$
    remove_comment(dims = "A1")

  expect_length(wb$media, 0)
  expect_silent(wb$save(tmp))

  # the image is used in a chart
  chart <- '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea/></c:chart></c:chartSpace>'
  wb <- wb_workbook()$
    add_worksheet()$
    add_comment(dims = "A1", comment = wb_comment("text"), file = img)$
    add_chart_xml(dims = "F2", xml = chart)
  wb$charts$rels[1] <- sprintf(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/%s"/></Relationships>',
    names(wb$media)
  )
  wb$remove_comment(dims = "A1")
  expect_length(wb$media, 1)
  expect_silent(wb$save(tmp))

  expect_warning(wb$remove_comment(dims = "A1"), "no comment to remove")

})

test_that("comments can be added after removing all comments of a sheet", {

  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_workbook()$
    add_worksheet("A")$
    add_comment(dims = "A1", comment = "A")$
    add_worksheet("B")$
    add_comment(dims = "A1", comment = "B")$
    remove_comment(sheet = "A", dims = "A1")$
    add_comment(sheet = "A", dims = "A2", comment = "again")

  expect_silent(wb$save(tmp))
  wb <- wb_load(tmp)
  expect_equal(wb$get_comment(sheet = "A")$ref, "A2")
  expect_equal(wb$get_comment(sheet = "B")$ref, "A1")

})
