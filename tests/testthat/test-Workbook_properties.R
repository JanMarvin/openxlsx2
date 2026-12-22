test_that("Workbook properties", {
  # TODO check datetimeCreated field

  ## check creator
  wb <- wb_workbook(
    creator  = "Alex",
    title    = "title here",
    subject  = "this & that",
    category = "some category"
  )

  expect_match(wb$core, "<dc:creator>Alex</dc:creator>")
  expect_match(wb$core, "<dc:title>title here</dc:title>")
  expect_match(wb$core, "<dc:subject>this &amp; that</dc:subject>")
  expect_match(wb$core, "<cp:category>some category</cp:category>")

  temp_file <- temp_xlsx()
  on.exit(unlink(temp_file), add = TRUE)

  wb <- write_xlsx(
    x        = iris,
    file     = temp_file,
    creator  = "Alex 2",
    title    = "title here 2",
    subject  = "this & that 2",
    category = "some category 2"
  )

  expect_match(wb$core, "<dc:creator>Alex 2</dc:creator>")
  expect_match(wb$core, "<dc:title>title here 2</dc:title>")
  expect_match(wb$core, "<dc:subject>this &amp; that 2</dc:subject>")
  expect_match(wb$core, "<cp:category>some category 2</cp:category>")

  ## maintain on load
  wb_loaded <- wb_load(temp_file)
  expect_equal(wb_loaded$core, paste0(wb$core, collapse = ""))

  wb <- wb_workbook(
    creator  = "Philipp",
    title    = "title here",
    subject  = "this & that",
    category = "some category"
  )

  wb <- wb_add_creators(wb, "test")
  expect_match(wb$core, "<dc:creator>Philipp;test</dc:creator>")

  res <- wb_get_creators(wb)
  exp <- c("Philipp", "test")
  expect_identical(res, exp)

  res <- wb_get_creators(wb_remove_creators(wb, "test"))
  expect_identical(res, "Philipp")


  wb <- wb_set_last_modified_by(wb, "Philipp 2")
  expect_match(wb$core, "<cp:lastModifiedBy>Philipp 2</cp:lastModifiedBy>")

  creators <- c("person", "place", "thing")
  wb <- wb_workbook(creator = creators)
  res <- wb_get_creators(wb)
  expect_identical(res, creators)

})

test_that("escaping in wbWorkbooks genBaseCore works as expected", {

  got <- "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"><dc:creator>crea &amp; tor</dc:creator><cp:lastModifiedBy>crea &amp; tor</cp:lastModifiedBy><dcterms:created xsi:type=\"dcterms:W3CDTF\">2023-08-31T23:13:43Z</dcterms:created><dc:title>ti &amp; tle</dc:title><dc:subject>sub &amp; ject</dc:subject><cp:category>cate &amp; gory</cp:category></cp:coreProperties>"

  wb <- wb_workbook(
    creator = "crea & tor",
    title = "ti & tle",
    subject = "sub & ject",
    category = "cate & gory"
  )

  nms <- xml_node_name(got, "cp:coreProperties")

  for (nm in nms[!nms %in% c("cp:lastModifiedBy", "dcterms:created")]) {
    expect_equal(
      xml_node(got, "cp:coreProperties", nm),
      xml_node(wb$core, "cp:coreProperties", nm)
    )
  }

})

test_that("calc_version works", {
  tmp <- temp_xlsx()
  on.exit(unlink(tmp), add = TRUE)

  version <- function(wb) {
    xml_attr(wb$workbook$extLst, "extLst", "ext", "xlwcv:version")[[1]]
  }

  expect_null(wb_workbook()$workbook$extLst)

  wb <- wb_workbook(calc_version = 2)$add_worksheet()$
    add_data(dims = "A1", x = intToUtf8(129300))$
    add_formula(dims = "B1", x = "LEN(A1)")
  expect_equal(version(wb), c(warnBelowVersion = "2", setVersion = "2"))

  wb$save(tmp)
  wb2 <- wb_load(tmp)
  expect_equal(wb2$workbook$extLst, wb$workbook$extLst)

  # the extension list is shared with slicers
  wb$add_worksheet()$add_data(x = mtcars)
  df <- wb_data(wb)
  wb$add_pivot_table(df, dims = "A3", rows = "cyl", data = "mpg", slicer = "vs", pivot_table = "pt")
  wb$add_slicer(x = df, sheet = 3, slicer = "vs", pivot_table = "pt")
  expect_length(xml_node(wb$workbook$extLst, "extLst", "ext"), 2L)
  expect_equal(version(wb), c(warnBelowVersion = "2", setVersion = "2"))
  wb$remove_slicer(sheet = 3)
  expect_equal(wb$workbook$extLst, wb2$workbook$extLst)

  msg <- "`calc_version` must be NULL or a single positive whole number"
  expect_error(wb_workbook(calc_version = 0), msg)
  expect_error(wb_workbook(calc_version = 1.5), msg)
  expect_error(wb_workbook(calc_version = "2"), msg)
  expect_error(wb_workbook(calc_version = 1:2), msg)
  expect_error(wb_workbook(calc_version = NA_real_), msg)
})
