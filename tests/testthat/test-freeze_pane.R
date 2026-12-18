test_that("Freeze Panes", {
  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")
  wb$freeze_pane(1, first_active_row = 3, first_active_col = 3)
  expected <- "<pane ySplit=\"2\" xSplit=\"2\" topLeftCell=\"C3\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  expect_equal(wb$worksheets[[1]]$freezePane, expected)

  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")
  wb$freeze_pane(1, first_active_row = 1, first_active_col = 3)
  expected <- "<pane xSplit=\"2\" topLeftCell=\"C1\" activePane=\"topRight\" state=\"frozen\"/><selection pane=\"topRight\"/>"
  expect_equal(wb$worksheets[[1]]$freezePane, expected)

  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")
  wb$freeze_pane(1, first_active_row = 2, first_active_col = 1)
  expected <- "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\"/>"
  expect_equal(wb$worksheets[[1]]$freezePane, expected)

  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")
  wb$freeze_pane(1, first_active_row = 2, first_active_col = 4)
  expected <- "<pane ySplit=\"1\" xSplit=\"3\" topLeftCell=\"D2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  expect_equal(wb$worksheets[[1]]$freezePane, expected)

  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")
  wb$freeze_pane(1, first_col = TRUE)
  expected <- "<pane xSplit=\"1\" topLeftCell=\"B1\" activePane=\"topRight\" state=\"frozen\"/>"
  expect_equal(wb$worksheets[[1]]$freezePane, expected)

  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")
  wb$freeze_pane(1, first_row = TRUE)

  expected <- "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/>"
  expect_equal(wb$worksheets[[1]]$freezePane, expected)

  wb <- wb_workbook()
  wb$add_worksheet("Sheet 1")
  wb$freeze_pane(1, first_row = TRUE, first_col = TRUE)

  expected <- "<pane ySplit=\"1\" xSplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  expect_equal(wb$worksheets[[1]]$freezePane, expected)


  wb <- wb_workbook()
  # TODO can we add multiple at a time?
  wb$add_worksheet("Sheet 1")
  wb$add_worksheet("Sheet 2")
  wb$add_worksheet("Sheet 3")
  wb$add_worksheet("Sheet 4")
  wb$add_worksheet("Sheet 5")
  wb$add_worksheet("Sheet 6")
  wb$add_worksheet("Sheet 7")

  wb$freeze_pane(sheet = 1, first_active_row = 3, first_active_col = 3)
  wb$freeze_pane(sheet = 2, first_active_row = 1, first_active_col = 3)
  wb$freeze_pane(sheet = 3, first_active_row = 2, first_active_col = 1)
  wb$freeze_pane(sheet = 4, first_active_row = 2, first_active_col = 4)
  wb$freeze_pane(sheet = 5, first_col = TRUE)
  wb$freeze_pane(sheet = 6, first_row = TRUE)
  wb$freeze_pane(sheet = 7, first_row = TRUE, first_col = TRUE)


  expected <- "<pane ySplit=\"2\" xSplit=\"2\" topLeftCell=\"C3\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  expect_equal(wb$worksheets[[1]]$freezePane, expected)

  expected <- "<pane xSplit=\"2\" topLeftCell=\"C1\" activePane=\"topRight\" state=\"frozen\"/><selection pane=\"topRight\"/>"
  expect_equal(wb$worksheets[[2]]$freezePane, expected)

  expected <- "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\"/>"
  expect_equal(wb$worksheets[[3]]$freezePane, expected)

  expected <- "<pane ySplit=\"1\" xSplit=\"3\" topLeftCell=\"D2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  expect_equal(wb$worksheets[[4]]$freezePane, expected)

  expected <- "<pane xSplit=\"1\" topLeftCell=\"B1\" activePane=\"topRight\" state=\"frozen\"/>"
  expect_equal(wb$worksheets[[5]]$freezePane, expected)

  expected <- "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/>"
  expect_equal(wb$worksheets[[6]]$freezePane, expected)

  expected <- "<pane ySplit=\"1\" xSplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  expect_equal(wb$worksheets[[7]]$freezePane, expected)

  # check that pre and post saving match
  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)

  wb$save(temp)

  wb2 <- wb_load(temp)

  for (i in seq_along(wb$worksheets)) {
    expect_equal(
      wb$worksheets[[i]]$sheetViews,
      wb2$worksheets[[i]]$sheetViews
    )

    expect_equal(
      wb$worksheets[[i]]$freezePane,
      wb2$worksheets[[i]]$freezePane
    )
  }

})

test_that("Freeze Panes keeps the active selection and other sheetView children", {
  ext <- '<extLst><ext uri="{00000000-0000-0000-0000-000000000000}"/></extLst>'

  # Unfrozen sheet as written by spreadsheet software
  wb <- wb_workbook()$add_worksheet()
  wb$worksheets[[1]]$freezePane <- paste0(
    '<selection activeCell="B5" sqref="B5:C6"/>',
    '<pivotSelection showHeader="1" axis="axisRow"><pivotArea/></pivotSelection>',
    ext
  )
  wb$freeze_pane(first_row = TRUE)
  expect_equal(
    wb$worksheets[[1]]$freezePane,
    paste0(
      '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>',
      '<selection pane="bottomLeft" activeCell="B5" sqref="B5:C6"/>',
      '<pivotSelection showHeader="1" axis="axisRow"><pivotArea/></pivotSelection>',
      ext
    )
  )

  # Re-freezing moves the active selection and drops the old pane and its
  # pane-scoped nodes, for frozen and split panes alike
  for (state in c("frozen", "split")) {
    wb <- wb_workbook()$add_worksheet()
    wb$worksheets[[1]]$freezePane <- paste0(
      '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="', state, '"/>',
      '<selection activeCell="B1" sqref="B1"/>',
      '<selection pane="bottomLeft" activeCell="D7" sqref="D7"/>',
      '<pivotSelection pane="bottomLeft" showHeader="1" axis="axisRow"><pivotArea/></pivotSelection>'
    )
    wb$freeze_pane(first_active_row = 3, first_active_col = 3)
    expect_equal(
      wb$worksheets[[1]]$freezePane,
      paste0(
        '<pane ySplit="2" xSplit="2" topLeftCell="C3" activePane="bottomRight" state="frozen"/>',
        '<selection pane="bottomRight" activeCell="D7" sqref="D7"/>'
      )
    )
  }

  wb <- wb_workbook()$add_worksheet()
  wb$worksheets[[1]]$freezePane <- paste0(
    '<pane ySplit="10" topLeftCell="A11" activePane="bottomLeft" state="frozen"/>',
    '<selection pane="bottomLeft" activeCell="B5" sqref="B5"/>'
  )
  wb$freeze_pane(first_active_row = 11)
  expect_equal(
    wb$worksheets[[1]]$freezePane,
    '<pane ySplit="10" topLeftCell="A11" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B5" sqref="B5"/>'
  )

  # Save and reload keeps the selection
  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)
  wb <- wb_workbook()$add_worksheet()
  wb$worksheets[[1]]$freezePane <- '<selection activeCell="B5" sqref="B5:C6"/>'
  wb$save(temp)
  wb <- wb_load(temp)$freeze_pane(first_col = TRUE)
  wb$save(temp)
  expect_equal(
    wb_load(temp)$worksheets[[1]]$freezePane,
    '<pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozen"/><selection pane="topRight" activeCell="B5" sqref="B5:C6"/>'
  )
})

test_that("Freeze Panes accepts rows beyond the column limit", {
  wb <- wb_workbook()$add_worksheet()$freeze_pane(first_active_row = 20000)
  expect_equal(
    wb$worksheets[[1]]$freezePane,
    '<pane ySplit="19999" topLeftCell="A20000" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/>'
  )
  expect_error(
    wb_workbook()$add_worksheet()$freeze_pane(first_active_row = "C"),
    "first_active_row"
  )
  expect_error(
    wb_workbook()$add_worksheet()$freeze_pane(first_active_row = 2.5),
    "first_active_row"
  )
})

test_that("Unfreeze Panes", {
  # first_row, first_col, and combined active row/col
  wb <- wb_workbook()$
    add_worksheet("Sheet 1")$
    add_worksheet("Sheet 2")$
    add_worksheet("Sheet 3")$
    freeze_pane("Sheet 1", first_row = TRUE)$
    freeze_pane("Sheet 2", first_col = TRUE)$
    freeze_pane("Sheet 3", first_active_row = 3, first_active_col = 4)

  wb$unfreeze_pane("Sheet 1")
  expect_identical(wb$worksheets[[1]]$freezePane, character())

  wb_u2 <- wb_unfreeze_pane(wb, "Sheet 2")
  expect_identical(wb_u2$worksheets[[2]]$freezePane, character())
  # wrapper does not mutate original workbook
  expect_true(nzchar(wb$worksheets[[2]]$freezePane))
  # multi-sheet isolation: Sheet 3 stays frozen
  expect_equal(
    wb_u2$worksheets[[3]]$freezePane,
    "<pane ySplit=\"2\" xSplit=\"3\" topLeftCell=\"D3\" activePane=\"bottomRight\" state=\"frozen\"/><selection pane=\"bottomRight\"/>"
  )

  wb_u3 <- wb_unfreeze_pane(wb_u2, "Sheet 3")
  expect_identical(wb_u3$worksheets[[3]]$freezePane, character())

  # idempotency on already-unfrozen sheet (both character() and "")
  expect_identical(wb_u3$unfreeze_pane("Sheet 1")$worksheets[[1]]$freezePane, character())
  wb_empty <- wb_workbook()$add_worksheet("Empty")
  expect_identical(wb_empty$unfreeze_pane("Empty")$worksheets[[1]]$freezePane, character())

  # unfreeze then re-freeze works cleanly
  wb_refreeze <- wb_u3$clone(deep = TRUE)$freeze_pane("Sheet 1", first_col = TRUE)
  expect_equal(
    wb_refreeze$worksheets[[1]]$freezePane,
    "<pane xSplit=\"1\" topLeftCell=\"B1\" activePane=\"topRight\" state=\"frozen\"/>"
  )

  # save and reload roundtrip has no frozen pane XML
  temp <- temp_xlsx()
  on.exit(unlink(temp), add = TRUE)
  wb_u3$save(temp)

  sheet_dir <- temp_dir("sheet")
  on.exit(unlink(sheet_dir, recursive = TRUE), add = TRUE)
  sheet1_xml <- read_xml(unzip(temp, files = "xl/worksheets/sheet1.xml", exdir = sheet_dir), pointer = FALSE)
  expect_length(xml_node(sheet1_xml, "worksheet", "sheetViews", "sheetView"), 1L)
  expect_false(grepl("<pane", sheet1_xml, fixed = TRUE))
  expect_false(grepl("pane=", sheet1_xml, fixed = TRUE))

  wb_reloaded <- wb_load(temp)
  expect_identical(wb_reloaded$worksheets[[1]]$freezePane, "")
  expect_identical(wb_reloaded$unfreeze_pane("Sheet 1")$worksheets[[1]]$freezePane, "")
})

test_that("Unfreeze Panes on loaded workbook preserves non-pane settings and split panes", {
  temp_frozen <- temp_xlsx()
  temp_unfrozen <- temp_xlsx()
  on.exit(unlink(c(temp_frozen, temp_unfrozen)), add = TRUE)

  wb <- wb_workbook()$
    add_worksheet("Frozen", grid_lines = FALSE, zoom = 85)$
    add_worksheet("StillFrozen")$
    add_worksheet("Split")

  # Simulate Excel-saved frozen pane with both ordinary selection, pane-scoped selection, and extLst
  wb$worksheets[[1]]$freezePane <- paste0(
    "<pane ySplit=\"2\" xSplit=\"1\" topLeftCell=\"B3\" activePane=\"bottomRight\" state=\"frozen\"/>",
    "<selection activeCell=\"A1\" sqref=\"A1\"/>",
    "<selection pane=\"bottomRight\" activeCell=\"B5\" sqref=\"B5:C6\"/>",
    "<selection pane=\"topRight\" activeCell=\"D1\" sqref=\"D1\"/>",
    "<extLst><ext uri=\"{00000000-0000-0000-0000-000000000000}\"/></extLst>"
  )
  wb$freeze_pane("StillFrozen", first_row = TRUE)
  # Non-frozen split pane (default OOXML state is "split")
  wb$worksheets[[3]]$freezePane <- paste0(
    "<pane xSplit=\"7320\" ySplit=\"1640\"/>",
    "<selection pane=\"topRight\"/>",
    "<selection pane=\"bottomLeft\"/>"
  )

  wb$save(temp_frozen)
  wb_loaded <- wb_load(temp_frozen)
  sheet1_views_before <- wb_loaded$worksheets[[1]]$sheetViews

  # Unfreeze Sheet 1 and attempt unfreeze on Split sheet
  wb_loaded$unfreeze_pane("Frozen")
  wb_loaded$unfreeze_pane("Split")

  # The active pane selection replaces A1 and loses only its pane reference.
  expect_identical(wb_loaded$worksheets[[1]]$sheetViews, sheet1_views_before)
  expect_equal(
    wb_loaded$worksheets[[1]]$freezePane,
    "<selection activeCell=\"B5\" sqref=\"B5:C6\"/><extLst><ext uri=\"{00000000-0000-0000-0000-000000000000}\"/></extLst>"
  )
  # Sheet 2 remains frozen
  expect_equal(
    wb_loaded$worksheets[[2]]$freezePane,
    "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/>"
  )
  # Split sheet (non-frozen) is untouched
  expect_equal(
    wb_loaded$worksheets[[3]]$freezePane,
    "<pane xSplit=\"7320\" ySplit=\"1640\"/><selection pane=\"topRight\"/><selection pane=\"bottomLeft\"/>"
  )

  # Save and reload after unfreezing
  wb_loaded$save(temp_unfrozen)
  wb_after <- wb_load(temp_unfrozen)

  expect_identical(wb_after$worksheets[[1]]$sheetViews, sheet1_views_before)
  expect_equal(
    wb_after$worksheets[[1]]$freezePane,
    "<selection activeCell=\"B5\" sqref=\"B5:C6\"/><extLst><ext uri=\"{00000000-0000-0000-0000-000000000000}\"/></extLst>"
  )
  expect_equal(
    wb_after$worksheets[[2]]$freezePane,
    "<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/>"
  )

  # Also verify frozenSplit and pane-scoped pivotSelection are removed,
  # while ordinary pivotSelection without a pane attribute is preserved
  wb_fs <- wb_workbook()$add_worksheet("FS")
  wb_fs$worksheets[[1]]$freezePane <- paste0(
    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozenSplit"/>',
    '<selection pane="bottomLeft"/>',
    '<pivotSelection pane="bottomLeft" showHeader="1" axis="axisRow"/>',
    '<pivotSelection showHeader="1" axis="axisCol"/>'
  )
  wb_fs$unfreeze_pane()
  expect_equal(
    wb_fs$worksheets[[1]]$freezePane,
    '<pivotSelection showHeader="1" axis="axisCol"/>'
  )
})

test_that("Unfreeze Panes handles loaded worksheets with multiple sheetViews", {
  temp_in <- temp_xlsx()
  temp_out <- temp_xlsx()
  on.exit(unlink(c(temp_in, temp_out)), add = TRUE)

  wb <- wb_workbook()$
    add_worksheet("Sheet")$
    set_bookview(view = 1, active_tab = 0)$
    set_bookview(view = 2, active_tab = 0)
  wb$worksheets[[1]]$sheetViews <- paste0(
    '<sheetViews><sheetView workbookViewId="0" showGridLines="0" tabSelected="1" zoomScale="85">',
    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>',
    '<selection activeCell="C3" sqref="C3"/>',
    '<selection pane="bottomLeft"/></sheetView>',
    '<sheetView workbookViewId="1" zoomScale="110"><pane xSplit="1000" activePane="topRight" state="split"/>',
    '<selection pane="topRight" activeCell="B1" sqref="B1"/></sheetView></sheetViews>'
  )

  wb_save(wb, temp_in)
  loaded <- wb_load(temp_in)
  expect_equal(nrow(loaded$get_bookview()), 2L)

  unfrozen <- wb_unfreeze_pane(loaded, "Sheet")
  wb_save(unfrozen, temp_out)
  reloaded <- wb_load(temp_out)

  expect_equal(nrow(reloaded$get_bookview()), 2L)
  views <- xml_node(reloaded$worksheets[[1]]$sheetViews, "sheetViews", "sheetView")
  expect_length(views, 2L)

  expect_false(grepl("<pane", views[1], fixed = TRUE))
  expect_false(grepl("pane=\"bottomLeft\"", views[1], fixed = TRUE))
  expect_true(grepl("showGridLines=\"0\"", views[1], fixed = TRUE))
  expect_true(grepl("tabSelected=\"1\"", views[1], fixed = TRUE))
  expect_true(grepl("zoomScale=\"85\"", views[1], fixed = TRUE))
  expect_true(grepl("activeCell=\"C3\"", views[1], fixed = TRUE))

  expect_true(grepl("state=\"split\"", views[2], fixed = TRUE))
  expect_true(grepl("pane=\"topRight\"", views[2], fixed = TRUE))
  expect_true(grepl("zoomScale=\"110\"", views[2], fixed = TRUE))

  # Empty container attributes (e.g. mc:PreserveAttributes + empty attr) survive round trip
  temp_attr_in <- temp_xlsx()
  temp_attr_out <- temp_xlsx()
  on.exit(unlink(c(temp_attr_in, temp_attr_out)), add = TRUE)
  wb_attr <- wb_workbook()$
    add_worksheet("Sheet")$
    set_bookview(view = 1, active_tab = 0)$
    set_bookview(view = 2, active_tab = 0)
  wb_attr$worksheets[[1]]$sheetViews <- paste0(
    '<sheetViews mc:PreserveAttributes="x:flag" x:flag="">',
    '<sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>',
    '<selection pane="bottomLeft"/></sheetView>',
    '<sheetView workbookViewId="1"/></sheetViews>'
  )
  wb_save(wb_attr, temp_attr_in)
  loaded_attr <- wb_load(temp_attr_in)
  wb_save(wb_unfreeze_pane(loaded_attr, "Sheet"), temp_attr_out)
  svs_xml <- wb_load(temp_attr_out)$worksheets[[1]]$sheetViews
  expect_true(grepl('x:flag=""', svs_xml, fixed = TRUE))
  expect_false(grepl('state="frozen"', svs_xml, fixed = TRUE))

  # Multi-view mixed split + frozen keeps surviving <pane> before <selection>
  mixed_views <- paste0(
    '<sheetViews><sheetView workbookViewId="0">',
    '<pane ySplit="1" state="frozen"/><selection activeCell="A1"/><pane xSplit="100" state="split"/>',
    '<pivotSelection pane="topRight"/></sheetView>',
    '<sheetView workbookViewId="1"/></sheetViews>'
  )
  cleaned_views <- openxlsx2:::unfreeze_sheet_views_xml(mixed_views)
  first_view <- xml_node(cleaned_views, "sheetViews", "sheetView")[1]
  expect_identical(xml_node_name(first_view, "sheetView"), c("pane", "selection", "pivotSelection"))
})
