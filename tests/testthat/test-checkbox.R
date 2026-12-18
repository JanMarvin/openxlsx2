# Helpers ------------------------------------------------------------------
# These read the saved file directly, so they test what Excel would see and
# do not depend on how the workbook stores things internally.

cb_save <- function(wb) {
  file <- tempfile(fileext = ".xlsx")
  wb_save(wb, file)
  dir <- tempfile("cb_unzip")
  utils::unzip(file, exdir = dir)
  list(file = file, dir = dir)
}

cb_read <- function(saved, part) {
  paste(readLines(file.path(saved$dir, part), warn = FALSE), collapse = "\n")
}

cb_count <- function(pattern, x) {
  m <- gregexpr(pattern, x, perl = TRUE)[[1]]
  if (m[1] == -1) 0L else length(m)
}

cb_xml_items <- function(x, tag) {
  pat <- sprintf("<%1$s[ >][^>]*?/>|<%1$s[ >][^>]*>.*?</%1$s>", tag)
  regmatches(x, gregexpr(pat, x, perl = TRUE))[[1]]
}

cb_attr <- function(x, name) {
  m <- regmatches(x, regexpr(sprintf(' %s="[^"]*"', name), x))
  if (!length(m)) NA_character_ else sub('.*="([^"]*)"', "\\1", m)
}

cb_bag_xml <- function(saved) cb_read(saved, "xl/featurePropertyBag/featurePropertyBag.xml")

cb_bags <- function(saved) cb_xml_items(cb_bag_xml(saved), "bag")

cb_bag_type <- function(bag) cb_attr(sub(">.*", ">", bag), "type")

# bagId child values of a bag, in order, as integers
cb_bag_ids <- function(bag, k = NULL) {
  m <- regmatches(bag, gregexpr("<bagId[^>]*>[0-9]+</bagId>", bag))[[1]]
  if (!is.null(k)) m <- m[grepl(sprintf('k="%s"', k), m, fixed = TRUE)]
  as.integer(sub("<bagId[^>]*>([0-9]+)</bagId>", "\\1", m))
}

# all MappedFeaturePropertyBags entries, over all XFComplements bags, in order
cb_mapped <- function(saved) {
  bags <- cb_bags(saved)
  bags <- bags[vapply(bags, cb_bag_type, "") == "XFComplements"]
  unlist(lapply(bags, cb_bag_ids))
}

# the cellXfs entries of styles.xml
cb_xfs <- function(saved) {
  styles <- cb_read(saved, "xl/styles.xml")
  cell_xfs <- sub(".*<cellXfs[^>]*>(.*)</cellXfs>.*", "\\1", styles)
  cb_xml_items(cell_xfs, "xf")
}

cb_cell <- function(saved, ref, sheet = 1) {
  xml <- cb_read(saved, sprintf("xl/worksheets/sheet%s.xml", sheet))
  pat <- sprintf('<c r="%s"( [^>]*?)?(/>|>.*?</c>)', ref)
  m <- regmatches(xml, regexpr(pat, xml, perl = TRUE))
  if (!length(m)) NA_character_ else m
}

cb_xf_of <- function(saved, ref, sheet = 1) {
  cell <- cb_cell(saved, ref, sheet)
  s <- cb_attr(sub(">.*", ">", cell), "s")
  s <- if (is.na(s)) 0L else as.integer(s)
  cb_xfs(saved)[[s + 1L]]
}

# the xfComplement index of a cell's xf, NA if it has none
cb_complement_i <- function(saved, ref, sheet = 1) {
  xf <- cb_xf_of(saved, ref, sheet)
  m <- regmatches(xf, regexpr("<xfpb:xfComplement[^>]*/>", xf))
  if (!length(m)) NA_integer_ else as.integer(cb_attr(m, "i"))
}

# does the complement index resolve, through the bag chain, to a Checkbox bag?
cb_resolves_to_checkbox <- function(saved, i) {
  if (is.na(i)) return(FALSE)
  bags <- cb_bags(saved)
  mapped <- cb_mapped(saved)
  if (i + 1L > length(mapped)) return(FALSE)
  at <- function(id) if (id + 1L > length(bags)) NA_character_ else bags[[id + 1L]]
  complement <- at(mapped[i + 1L])
  if (is.na(complement) || cb_bag_type(complement) != "XFComplement") return(FALSE)
  controls <- at(cb_bag_ids(complement, "XFControls")[1])
  if (is.na(controls) || cb_bag_type(controls) != "XFControls") return(FALSE)
  checkbox <- at(cb_bag_ids(controls, "CellControl")[1])
  !is.na(checkbox) && cb_bag_type(checkbox) == "Checkbox"
}

cb_is_checkbox <- function(saved, ref, sheet = 1) {
  cb_resolves_to_checkbox(saved, cb_complement_i(saved, ref, sheet))
}

cb_has_ext <- function(saved, ref, sheet = 1) {
  grepl("xfComplement", cb_xf_of(saved, ref, sheet), fixed = TRUE)
}

cb_expect_package_wiring <- function(saved) {
  testthat::expect_true(file.exists(file.path(saved$dir, "xl/featurePropertyBag/featurePropertyBag.xml")))
  rels <- cb_read(saved, "xl/_rels/workbook.xml.rels")
  testthat::expect_equal(cb_count(
    'Type="http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag"',
    rels
  ), 1L)
  testthat::expect_true(grepl('Target="featurePropertyBag/featurePropertyBag.xml"', rels, fixed = TRUE))
  ct <- cb_read(saved, "[Content_Types].xml")
  testthat::expect_equal(cb_count("/xl/featurePropertyBag/featurePropertyBag.xml", ct), 1L)
  testthat::expect_true(grepl("application/vnd.ms-excel.featurepropertybag+xml", ct, fixed = TRUE))
}

cb_is_false_cell <- function(cell) {
  grepl('t="b"', cell, fixed = TRUE) && grepl("<v>0</v>", cell, fixed = TRUE)
}

cb_is_true_cell <- function(cell) {
  grepl('t="b"', cell, fixed = TRUE) && grepl("<v>1</v>", cell, fixed = TRUE)
}

# a bag part with unrelated bag types, and an unrelated mapping entry
cb_other_bags <- paste0(
  '<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag">',
  '<bag type="OtherThing"/>',
  '<bag type="OtherRef"><bagId k="Target">0</bagId></bag>',
  '<bag type="XFComplements" extRef="XFComplementsMapperExtRef">',
  '<a k="MappedFeaturePropertyBags"><bagId>1</bagId></a></bag>',
  "</FeaturePropertyBags>"
)

# Fixture sanity -----------------------------------------------------------

test_that("the hand-built bag fixture is well formed", {
  expect_no_error(read_xml(cb_other_bags, pointer = FALSE))
  bags <- cb_xml_items(cb_other_bags, "bag")
  expect_equal(unname(vapply(bags, cb_bag_type, "")), c("OtherThing", "OtherRef", "XFComplements"))
})

# wb_add_checkbox(): new workbook -------------------------------------------

test_that("wb_add_checkbox() on a new workbook writes the whole chain once", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_checkbox(wb, dims = "B2")
  expect_s3_class(wb, "wbWorkbook")

  saved <- cb_save(wb)
  cb_expect_package_wiring(saved)

  # exactly one Checkbox bag and a resolvable chain
  bags <- cb_bags(saved)
  expect_equal(sum(vapply(bags, cb_bag_type, "") == "Checkbox"), 1L)
  expect_true(cb_has_ext(saved, "B2"))
  expect_true(cb_is_checkbox(saved, "B2"))

  # the extension is written as Excel writes it
  xf <- cb_xf_of(saved, "B2")
  expect_true(grepl("{C7286773-470A-42A8-94C5-96B5CB345126}", xf, fixed = TRUE))
  expect_true(grepl(
    "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag", xf,
    fixed = TRUE
  ))

  # an empty cell becomes a FALSE boolean
  expect_true(cb_is_false_cell(cb_cell(saved, "B2")))
})

test_that("wb_add_checkbox() uses A1 and the current sheet by default", {
  wb <- wb_workbook()$add_worksheet("one")$add_worksheet("two")
  wb <- wb_add_checkbox(wb)
  saved <- cb_save(wb)
  expect_true(cb_is_checkbox(saved, "A1", sheet = 2))
  expect_true(is.na(cb_cell(saved, "A1", sheet = 1)))
})

test_that("wb_add_checkbox() works on a range", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_checkbox(wb, dims = "A1:B2")
  saved <- cb_save(wb)
  for (ref in c("A1", "B1", "A2", "B2")) {
    expect_true(cb_is_checkbox(saved, ref), info = ref)
    expect_true(cb_is_false_cell(cb_cell(saved, ref)), info = ref)
  }
  expect_true(is.na(cb_cell(saved, "C1")))
})

test_that("wb_add_checkbox() writes value across cells, NA leaves an empty cell", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_checkbox(wb, dims = "A1:A3", value = c(TRUE, FALSE, NA))
  saved <- cb_save(wb)

  expect_true(cb_is_true_cell(cb_cell(saved, "A1")))
  expect_true(cb_is_false_cell(cb_cell(saved, "A2")))
  na_cell <- cb_cell(saved, "A3")
  expect_false(is.na(na_cell))
  expect_false(grepl("<v>", na_cell, fixed = TRUE))
  expect_false(grepl('t="b"', na_cell, fixed = TRUE))
  for (ref in c("A1", "A2", "A3")) expect_true(cb_is_checkbox(saved, ref), info = ref)

  got <- wb_to_df(wb_load(saved$file), dims = "A1:A3", col_names = FALSE)
  expect_equal(got[[1]], c(TRUE, FALSE, NA))
})

test_that("wb_add_checkbox() recycles a scalar value", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_checkbox(wb, dims = "A1:A3", value = TRUE)
  saved <- cb_save(wb)
  for (ref in c("A1", "A2", "A3")) {
    expect_true(cb_is_true_cell(cb_cell(saved, ref)), info = ref)
  }
})

test_that("wb_add_checkbox() with value = NULL keeps existing values", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_data(wb, dims = "A1", x = TRUE, col_names = FALSE)
  wb <- wb_add_data(wb, dims = "A2", x = "keep me", col_names = FALSE)
  wb <- wb_add_checkbox(wb, dims = "A1:A3")
  saved <- cb_save(wb)

  expect_true(cb_is_true_cell(cb_cell(saved, "A1")))
  expect_true(cb_is_false_cell(cb_cell(saved, "A3")))
  for (ref in c("A1", "A2", "A3")) expect_true(cb_is_checkbox(saved, ref), info = ref)

  got <- wb_to_df(wb_load(saved$file), dims = "A1:A3", col_names = FALSE)
  expect_equal(got[[1]][[2]], "keep me")
  expect_true(got[[1]][[1]] %in% c(TRUE, "TRUE"))
})

test_that("an explicit value overwrites existing values", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_data(wb, dims = "A1", x = TRUE, col_names = FALSE)
  wb <- wb_add_checkbox(wb, dims = "A1", value = FALSE)
  saved <- cb_save(wb)
  expect_true(cb_is_false_cell(cb_cell(saved, "A1")))
})

# Styles ---------------------------------------------------------------------

test_that("wb_add_checkbox() keeps the cell's existing style", {
  make <- function() {
    wb <- wb_workbook()$add_worksheet("Sheet 1")
    wb <- wb_add_font(wb, dims = "A1", bold = TRUE, size = 14)
    wb <- wb_add_fill(wb, dims = "A1", color = wb_color("yellow"))
    wb <- wb_add_numfmt(wb, dims = "A1", numfmt = "0.00")
    wb_add_cell_style(wb, dims = "A1", horizontal = "center")
  }
  control <- cb_save(make())
  wb <- wb_add_checkbox(make(), dims = "A1")
  saved <- cb_save(wb)

  keep <- c("numFmtId", "fontId", "fillId", "borderId", "xfId")
  before <- cb_xf_of(control, "A1")
  after  <- cb_xf_of(saved, "A1")
  for (a in keep) expect_equal(cb_attr(after, a), cb_attr(before, a), info = a)
  expect_false(identical(cb_attr(after, "fontId"), "0"))
  expect_false(identical(cb_attr(after, "fillId"), "0"))
  expect_false(identical(cb_attr(after, "numFmtId"), "0"))
  expect_true(grepl('horizontal="center"', after, fixed = TRUE))
  expect_true(cb_is_checkbox(saved, "A1"))
  expect_false(cb_has_ext(control, "A1"))
})

test_that("identical base styles share one xf, across calls and sheets", {
  wb <- wb_workbook()$add_worksheet("one")$add_worksheet("two")
  wb <- wb_add_font(wb, sheet = 1, dims = "C1:C2", bold = TRUE)
  wb <- wb_add_checkbox(wb, sheet = 1, dims = "A1")
  wb <- wb_add_checkbox(wb, sheet = 1, dims = "A3:A4")
  wb <- wb_add_checkbox(wb, sheet = 2, dims = "B2")
  wb <- wb_add_checkbox(wb, sheet = 1, dims = "C1")
  wb <- wb_add_checkbox(wb, sheet = 1, dims = "C2")
  saved <- cb_save(wb)

  s_of <- function(ref, sheet) cb_attr(sub(">.*", ">", cb_cell(saved, ref, sheet)), "s")
  plain <- c(s_of("A1", 1), s_of("A3", 1), s_of("A4", 1), s_of("B2", 2))
  bold  <- c(s_of("C1", 1), s_of("C2", 1))
  expect_equal(length(unique(plain)), 1L)
  expect_equal(length(unique(bold)), 1L)
  expect_false(plain[1] == bold[1])

  # one bag chain: one Checkbox bag, and one complement index for both styles
  expect_equal(sum(vapply(cb_bags(saved), cb_bag_type, "") == "Checkbox"), 1L)
  expect_equal(
    length(unique(c(cb_complement_i(saved, "A1"), cb_complement_i(saved, "C1")))), 1L
  )
  # exactly two xfs carry the extension
  xfs <- cb_xfs(saved)
  expect_equal(sum(grepl("xfComplement", xfs, fixed = TRUE)), 2L)
  cb_expect_package_wiring(saved)
})

test_that("calling wb_add_checkbox() twice on the same cell changes nothing", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_checkbox(wb, dims = "A1")
  once <- cb_save(wb)
  wb <- wb_add_checkbox(wb, dims = "A1")
  twice <- cb_save(wb)
  expect_equal(cb_bag_xml(twice), cb_bag_xml(once))
  expect_equal(cb_xfs(twice), cb_xfs(once))
})

# Loaded workbooks -----------------------------------------------------------

test_that("the maintainer's checkboxes.xlsx loads with its checkboxes intact", {
  fl <- testfile_path("checkboxes.xlsx")
  wb <- wb_load(fl)
  saved <- cb_save(wb)
  cb_expect_package_wiring(saved)
  expect_true(cb_is_checkbox(saved, "B2"))
  expect_true(cb_is_checkbox(saved, "B4"))
  expect_equal(wb_to_df(wb, dims = "B2:B4", col_names = FALSE)[[1]], c(TRUE, TRUE, FALSE))
})

test_that("adding to a workbook that already has a Checkbox chain reuses it", {
  fl <- testfile_path("checkboxes.xlsx")
  orig <- cb_save(wb_load(fl))

  wb <- wb_load(fl)
  wb <- wb_add_checkbox(wb, dims = "E2:E3")
  saved <- cb_save(wb)

  expect_equal(cb_complement_i(saved, "E2"), cb_complement_i(orig, "B2"))
  expect_equal(cb_complement_i(saved, "E2"), 0L)
  expect_true(cb_is_checkbox(saved, "E2"))
  expect_true(cb_is_checkbox(saved, "E3"))
  expect_true(cb_is_false_cell(cb_cell(saved, "E3")))

  # the part is unchanged (apart from serialization whitespace)
  squash <- function(x) gsub("\\s+", "", sub("^<\\?xml[^>]*\\?>", "", x))
  expect_equal(squash(cb_bag_xml(saved)), squash(cb_bag_xml(orig)))
  cb_expect_package_wiring(saved)

  # the existing checkbox cells share the new cells' xf (same base style)
  s_of <- function(ref) cb_attr(sub(">.*", ">", cb_cell(saved, ref)), "s")
  expect_equal(s_of("E2"), s_of("B2"))
  expect_equal(sum(grepl("xfComplement", cb_xfs(saved), fixed = TRUE)), 1L)
})

test_that("a part with other bag types is extended, not replaced", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb$featurePropertyBag <- cb_other_bags
  wb <- wb_add_checkbox(wb, dims = "A1")
  saved <- cb_save(wb)
  cb_expect_package_wiring(saved)

  bags <- cb_bags(saved)
  types <- unname(vapply(bags, cb_bag_type, ""))

  # the original bags keep their positions and content, so ids still resolve
  expect_equal(types[1:2], c("OtherThing", "OtherRef"))
  expect_equal(bags[[1]], '<bag type="OtherThing"/>')
  expect_equal(bags[[2]], '<bag type="OtherRef"><bagId k="Target">0</bagId></bag>')
  expect_true(length(bags) > 3L)
  expect_equal(sum(types == "Checkbox"), 1L)
  expect_equal(sum(types == "XFControls"), 1L)
  expect_equal(sum(types == "XFComplement"), 1L)

  # the original mapping entry still points at bag 1, and the new one resolves
  mapped <- cb_mapped(saved)
  expect_equal(mapped[1], 1L)
  i <- cb_complement_i(saved, "A1")
  expect_false(i == 0L)
  expect_true(cb_is_checkbox(saved, "A1"))
})

test_that("a part with other bag types and no mapper gets one", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb$featurePropertyBag <- paste0(
    '<FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag">',
    '<bag type="OtherThing"/></FeaturePropertyBags>'
  )
  wb <- wb_add_checkbox(wb, dims = "A1")
  saved <- cb_save(wb)
  cb_expect_package_wiring(saved)
  expect_equal(cb_bags(saved)[[1]], '<bag type="OtherThing"/>')
  expect_true(cb_is_checkbox(saved, "A1"))
  expect_no_error(read_xml(cb_bag_xml(saved), pointer = FALSE))
})

test_that("a loaded workbook without a bag part gets one", {
  tmp <- temp_xlsx()
  wb_workbook()$add_worksheet("Sheet 1")$add_data(x = 1:3)$save(tmp)
  wb <- wb_load(tmp)
  wb <- wb_add_checkbox(wb, dims = "C1")
  saved <- cb_save(wb)
  cb_expect_package_wiring(saved)
  expect_true(cb_is_checkbox(saved, "C1"))
})

# Round trips ------------------------------------------------------------------

test_that("save, load, save, load keeps checkboxes and the wiring exactly once", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_checkbox(wb, dims = "A1:A3", value = c(TRUE, FALSE, TRUE))

  first <- cb_save(wb)
  wb2 <- wb_load(first$file)
  second <- cb_save(wb2)
  wb3 <- wb_load(second$file)
  third <- cb_save(wb3)

  for (s in list(first, second, third)) {
    cb_expect_package_wiring(s)
    for (ref in c("A1", "A2", "A3")) expect_true(cb_is_checkbox(s, ref), info = ref)
  }
  expect_equal(cb_xfs(third), cb_xfs(second))
  expect_equal(wb_to_df(wb3, dims = "A1:A3", col_names = FALSE)[[1]], c(TRUE, FALSE, TRUE))
  expect_equal(
    read_xlsx(third$file, col_names = FALSE)[[1]], c(TRUE, FALSE, TRUE)
  )
})

test_that("read_xlsx() returns checkbox cells as logicals", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_checkbox(wb, dims = "A1:A2", value = c(FALSE, TRUE))
  saved <- cb_save(wb)
  got <- read_xlsx(saved$file, col_names = FALSE)
  expect_type(got[[1]], "logical")
  expect_equal(got[[1]], c(FALSE, TRUE))
})

# wb_remove_checkbox() --------------------------------------------------------

test_that("wb_remove_checkbox() drops the extension, keeps style and value", {
  make <- function() {
    wb <- wb_workbook()$add_worksheet("Sheet 1")
    wb_add_font(wb, dims = "A1:A2", bold = TRUE, size = 14)
  }
  control <- cb_save(make())

  wb <- wb_add_checkbox(make(), dims = "A1:A2", value = c(TRUE, FALSE))
  wb <- wb_remove_checkbox(wb, dims = "A1")
  saved <- cb_save(wb)

  expect_false(cb_has_ext(saved, "A1"))
  expect_true(cb_has_ext(saved, "A2"))
  expect_true(cb_is_true_cell(cb_cell(saved, "A1")))
  expect_true(cb_is_false_cell(cb_cell(saved, "A2")))

  keep <- c("numFmtId", "fontId", "fillId", "borderId", "xfId")
  before <- cb_xf_of(control, "A1")
  after  <- cb_xf_of(saved, "A1")
  for (a in keep) expect_equal(cb_attr(after, a), cb_attr(before, a), info = a)

  # the bag part stays
  cb_expect_package_wiring(saved)
})

test_that("wb_remove_checkbox() keeps the bag chain that unused xfs still point to", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_checkbox(wb, dims = "A1:A2", value = c(TRUE, FALSE))
  wb <- wb_remove_checkbox(wb, dims = "A1:A2")
  saved <- cb_save(wb)

  xfs <- cb_xfs(saved)
  idx <- as.integer(vapply(
    xfs[grepl("xfComplement", xfs, fixed = TRUE)],
    function(x) cb_attr(regmatches(x, regexpr("<xfpb:xfComplement[^>]*/>", x)), "i"),
    ""
  ))
  expect_true(length(idx) > 0L)
  for (i in idx) expect_true(cb_resolves_to_checkbox(saved, i))
})

test_that("wb_remove_checkbox() works over a range and on a loaded file", {
  fl <- testfile_path("checkboxes.xlsx")
  wb <- wb_load(fl)
  wb <- wb_remove_checkbox(wb, dims = "B2:B3")
  saved <- cb_save(wb)
  expect_false(cb_has_ext(saved, "B2"))
  expect_false(cb_has_ext(saved, "B3"))
  expect_true(cb_is_checkbox(saved, "B4"))
  expect_equal(wb_to_df(wb, dims = "B2:B4", col_names = FALSE)[[1]], c(TRUE, TRUE, FALSE))
  cb_expect_package_wiring(saved)
})

test_that("wb_remove_checkbox() then wb_add_checkbox() restores a checkbox", {
  wb <- wb_workbook()$add_worksheet("Sheet 1")
  wb <- wb_add_checkbox(wb, dims = "A1", value = TRUE)
  wb <- wb_remove_checkbox(wb, dims = "A1")
  wb <- wb_add_checkbox(wb, dims = "A1")
  saved <- cb_save(wb)
  expect_true(cb_is_checkbox(saved, "A1"))
  expect_true(cb_is_true_cell(cb_cell(saved, "A1")))
})

# Wrappers ---------------------------------------------------------------------

test_that("wb_add_checkbox() is a wrapper", {
  wb <- wbWorkbook$new()$add_worksheet("sheet")
  expect_wrapper(
    "add_checkbox", wb = wb,
    params = list(sheet = "sheet", dims = "A1:A3", value = c(TRUE, NA, FALSE))
  )
})

test_that("wb_remove_checkbox() is a wrapper", {
  wb <- wbWorkbook$new()$add_worksheet("sheet")$add_checkbox("sheet", dims = "A1:A3")
  expect_wrapper("remove_checkbox", wb = wb, params = list(sheet = "sheet", dims = "A1:A2"))
})

test_that("the R6 methods are chainable and agree with the wrappers", {
  a <- wb_workbook()$add_worksheet("s")$add_checkbox("s", dims = "A1:A2", value = c(TRUE, FALSE))
  b <- wb_add_checkbox(wb_workbook()$add_worksheet("s"), "s", dims = "A1:A2", value = c(TRUE, FALSE))
  expect_s3_class(a, "wbWorkbook")
  expect_equal(cb_xfs(cb_save(a)), cb_xfs(cb_save(b)))
  expect_equal(cb_bag_xml(cb_save(a)), cb_bag_xml(cb_save(b)))
  a <- a$remove_checkbox("s", dims = "A1")
  expect_s3_class(a, "wbWorkbook")
  expect_false(cb_has_ext(cb_save(a), "A1"))
})
