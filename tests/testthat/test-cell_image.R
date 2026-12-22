img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")

test_that("wb_add_cell_image() is a wrapper", {
  wb <- wb_workbook()$add_worksheet()
  # media contains a reference tmpDir
  expect_wrapper("add_cell_image", wb = wb, params = list(file = img), ignore_fields = c("tmpDir", "media"))
})

test_that("images in cells are written and read", {
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb <- wb_workbook()$add_worksheet()$add_fill(dims = "B2", color = wb_color("yellow"))
  style <- wb$get_cell_style(dims = "B2")
  wb$add_cell_image(dims = "B2:B3", file = img, alt_text = c("a & <b>", NA))

  cc <- wb$worksheets[[1]]$sheet_data$cc
  expect_equal(cc$r, c("B2", "B3"))
  expect_equal(cc$c_t, c("e", "e"))
  expect_equal(cc$v, c("#VALUE!", "#VALUE!"))
  expect_equal(cc$c_vm, c("1", "2"))
  expect_equal(wb$get_cell_style(dims = "B2"), style)
  expect_length(wb$media, 1L)

  expect_equal(
    xml_node(wb$richData$rdrichvalue, "rvData", "rv"),
    c('<rv s="0"><v>0</v><v>5</v><v>a &amp; &lt;b&gt;</v></rv>', '<rv s="1"><v>0</v><v>5</v></rv>')
  )
  expect_equal(
    xml_node(wb$metadata, "metadata", "valueMetadata"),
    '<valueMetadata count="2"><bk><rc t="1" v="0"/></bk><bk><rc t="1" v="1"/></bk></valueMetadata>'
  )

  wb$save(tmp)
  files <- unzip(tmp, list = TRUE)$Name
  parts <- c(
    "xl/metadata.xml", "xl/media/image1.jpg", "xl/richData/richValueRel.xml",
    "xl/richData/_rels/richValueRel.xml.rels", "xl/richData/rdrichvalue.xml",
    "xl/richData/rdrichvaluestructure.xml", "xl/richData/rdRichValueTypes.xml"
  )
  expect_true(all(parts %in% files))

  wb2 <- wb_load(tmp)
  expect_equal(wb2$richData, wb$richData)
  expect_equal(wb2$metadata, wb$metadata)
  expect_equal(wb2$worksheets[[1]]$sheet_data$cc$c_vm, c("1", "2"))
  expect_false(anyDuplicated(wb2$Content_Types) > 0)

  # extend a loaded workbook, parts are registered once
  wb2$add_cell_image(dims = "D1", file = img)
  expect_equal(wb2$worksheets[[1]]$sheet_data$cc$c_vm, c("3", "1", "2"))
  expect_equal(xml_node(wb2$richData$rdrichvalue, "rvData", "rv")[3], '<rv s="1"><v>1</v><v>5</v></rv>')
  expect_length(xml_node(wb2$richData$rdrichvaluestr, "rvStructures", "s"), 2L)
  expect_length(grep("richData", wb2$Content_Types), 4L)
  expect_length(grep("richData", wb2$workbook.xml.rels), 4L)
  expect_length(grep("metadata.xml", wb2$Content_Types, fixed = TRUE), 1L)
})

test_that("images in cells work with multiple files, NA and other content", {
  fl <- tempfile(fileext = ".jpg")
  on.exit(unlink(fl), add = TRUE)
  file.copy(img, fl)

  wb <- wb_workbook()$add_worksheet()$add_data(x = 1:5)
  wb$add_formula(dims = "C1", x = "_xlfn.UNIQUE(A1:A3)", cm = TRUE)
  wb$add_cell_image(dims = "A1:A4", file = c(fl, NA, img, fl))

  cc <- wb$worksheets[[1]]$sheet_data$cc
  cc <- cc[cc$c_r == "A", ]
  expect_equal(cc$c_vm, c("1", "", "2", "1", ""))
  expect_equal(cc$v, c("#VALUE!", "2", "#VALUE!", "#VALUE!", "5"))
  expect_length(wb$media, 2L)
  expect_equal(
    xml_node(wb$metadata, "metadata", "valueMetadata", "bk"),
    c('<bk><rc t="2" v="0"/></bk>', '<bk><rc t="2" v="1"/></bk>')
  )

  wb$add_data(dims = "A1", x = 1)
  expect_equal(wb$worksheets[[1]]$sheet_data$cc$c_vm[1], "")

  before <- wb$worksheets[[1]]$sheet_data$cc
  wb$add_cell_image(dims = "A1", file = NA_character_)
  expect_equal(wb$worksheets[[1]]$sheet_data$cc, before)
})

test_that("images in cells check their arguments", {
  wb <- wb_workbook()$add_worksheet()
  expect_error(wb$add_cell_image(file = 1), "`file` must be a character vector")
  expect_error(wb$add_cell_image(file = img, alt_text = 1), "`alt_text` must be NULL or a character vector")
  expect_error(wb$add_cell_image(dims = "A1:A3", file = c(img, img)), "must be of length one or match")
  expect_error(wb$add_cell_image(file = "not_a_file.png"), "does not exist")
  expect_null(wb$richData)
})

test_that("images in cells can be added to a file with other rich values", {
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  wb  <- wb_load(testfile_path("richData_datatypes.xlsx"))
  n   <- length(xml_node(wb$richData$rdrichvalue, "rvData", "rv"))
  cc  <- wb$worksheets[[1]]$sheet_data$cc
  wb$add_cell_image(dims = "Z2", file = img)
  got <- wb$worksheets[[1]]$sheet_data$cc

  expect_equal(got$c_vm[match(cc$r, got$r)], cc$c_vm)
  expect_length(xml_node(wb$richData$rdrichvalue, "rvData", "rv"), n + 1L)
  expect_silent(wb$save(tmp))
  expect_equal(wb_load(tmp)$richData, wb$richData)
})
