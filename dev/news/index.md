# Changelog

## openxlsx2 (development version)

### New features

- [`wb_add_pivot_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_pivot_table.md)
  gains the `params` `filters` (label, value and top/bottom filters),
  `insert_blank_row`, `show_all`, `item_names` and `page_item`. `choose`
  now also works for fields that are not used on an axis.
- [`wb_add_pivot_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_pivot_table.md)
  gains the `params` `base_field` and `base_item` for `show_data_as`
  values that compare with another item (`difference`, `percent`,
  `percentDiff`, `runTotal`). Before, the base field and item were
  always the first ones.
- Add
  [`wb_unfreeze_pane()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_freeze_pane.md)
  and `wbWorkbook$unfreeze_pane()` to remove frozen panes from a
  worksheet (Part of
  [\#1010](https://github.com/JanMarvin/openxlsx2/issues/1010),
  [@greglum](https://github.com/greglum)).
- Add
  [`wb_add_checkbox()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_checkbox.md)
  and
  [`wb_remove_checkbox()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_checkbox.md)
  to add or remove in-cell checkboxes. These differ from the form
  control checkboxes of
  [`wb_add_form_control()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_form_control.md).
  The `featurePropertyBag` part is now registered in the content types
  when saving, for workbooks that were created as well as loaded.
  ([\#1753](https://github.com/JanMarvin/openxlsx2/pull/1753),
  [@vorpalvorpal](https://github.com/vorpalvorpal))

### Fixes

- References in shared formulas are now moved correctly for ranges with
  fixed rows (`A$1:A$2`), whole columns and rows, and columns past `Z`.
  Function names such as `LOG10()`, strings and quoted sheet names are
  left as they are, and formulas with a `%` no longer fail. This
  affected `wb_to_df(show_formula = TRUE)` and the formulas that were
  saved after overwriting the first cell of a shared formula.
  [\#1761](https://github.com/JanMarvin/openxlsx2/pull/1761)
- Formulas of `xlsb` files that call `XIRR()` were imported as
  `XIRR(,,)(...)`, and a `%s` inside a string, sheet name or table
  column of an `xlsb` or `xls` formula was dropped. Both are imported
  unchanged now.
- [`wb_add_pivot_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_pivot_table.md)
  minor cleanups for edge cases, where the pivot table previously would
  refuse to load.
- [`wb_remove_hyperlink()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_hyperlink.md)
  with `dims` replaced the remaining hyperlinks with their bare cell
  references, removed all hyperlinks if `dims` matched none, and reset
  the font of the wrong cell.
  ([\#1754](https://github.com/JanMarvin/openxlsx2/pull/1754),
  [@greglum](https://github.com/greglum))
- [`apply_numfmt()`](https://janmarvin.github.io/openxlsx2/dev/reference/apply_numfmt.md)
  formats each distinct value only once. This speeds up
  `wb_set_col_widths(widths = "auto")` and
  `write_xlsx(col_widths = "auto")` on date columns, which had become
  much slower since
  [\#1501](https://github.com/JanMarvin/openxlsx2/pull/1501). `-0` is
  now formatted like `0` in scientific formats.
  ([\#1756](https://github.com/JanMarvin/openxlsx2/pull/1756),
  [@greglum](https://github.com/greglum))
- `wb_to_df(fill_merged_cells = TRUE)` returned `NA` for merged dates
  and times. It now keeps them and is faster on sheets with many merges.
  ([\#1757](https://github.com/JanMarvin/openxlsx2/pull/1757),
  [@greglum](https://github.com/greglum))
- `wb_to_df(na = list(numbers = ))` also matched the index of shared
  strings, so `numbers = 0` removed the first shared string, for example
  a column name. It now skips shared strings.
  ([\#1755](https://github.com/JanMarvin/openxlsx2/pull/1755),
  [@greglum](https://github.com/greglum))
- [`wb_freeze_pane()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_freeze_pane.md)
  now keeps the active cell and selected range of a loaded worksheet.
  Other `<sheetView>` children such as `<pivotSelection>` and `<extLst>`
  are kept as well.
  ([\#1752](https://github.com/JanMarvin/openxlsx2/pull/1752),
  [@greglum](https://github.com/greglum))
- [`wb_freeze_pane()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_freeze_pane.md)
  checked `first_active_row` against the column limit, so rows above
  16384 failed with “Column exceeds valid range”. It now accepts rows up
  to 1048576.
  ([\#1752](https://github.com/JanMarvin/openxlsx2/pull/1752),
  [@greglum](https://github.com/greglum))
- Several wrapper functions still altered the input workbook, for
  example
  [`wb_freeze_pane()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_freeze_pane.md),
  [`wb_set_grid_lines()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_set_grid_lines.md),
  [`wb_remove_hyperlink()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_hyperlink.md)
  and
  [`wb_unmerge_cells()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_merge_cells.md).
  They now work on a deep clone.
  ([\#1758](https://github.com/JanMarvin/openxlsx2/pull/1758),
  [@greglum](https://github.com/greglum))

------------------------------------------------------------------------

## openxlsx2 1.32

CRAN release: 2026-12-08

### Fixes

- Speedup
  [`wb_add_border()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_border.md).
  [\#1728](https://github.com/JanMarvin/openxlsx2/pull/1728)
- Speedup for
  [`wb_add_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_comment.md).
  [\#1731](https://github.com/JanMarvin/openxlsx2/pull/1731)
- `wb_merge_cells(..., solve = TRUE)` failed if the new range was inside
  the rows of an existing merged range.
  [\#1735](https://github.com/JanMarvin/openxlsx2/pull/1735)
- [`wb_remove_col_widths()`](https://janmarvin.github.io/openxlsx2/dev/reference/col_widths-wb.md)
  was not functional at all.
  [\#1735](https://github.com/JanMarvin/openxlsx2/pull/1735)
- Behavior of
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  with `start_row` or `start_col` in regions without data has been
  aligned. [\#1735](https://github.com/JanMarvin/openxlsx2/pull/1735)
- [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  now has a selection argument.
  [\#1742](https://github.com/JanMarvin/openxlsx2/pull/1742)

### Internal Changes

- Instead of importing `stringi`, a set of shims was added.
  [\#1734](https://github.com/JanMarvin/openxlsx2/pull/1734)

### Breaking changes

- [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  errors now, if [`integer()`](https://rdrr.io/r/base/integer.html) is
  passed to either rows or cols. Previously it would have warned and
  returned either `1` or `"A"`.

------------------------------------------------------------------------

## openxlsx2 1.31

CRAN release: 2026-11-07

### New features

- Initial support for `xls` parsing. This is similar to how we handle
  `xlsb` files. We create some pseudo XML from the binary file and
  import this with
  [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md)
  as if the input was provided as `xlsx`/`xlsm` file.
  [\#1698](https://github.com/JanMarvin/openxlsx2/pull/1698)
  [\#1701](https://github.com/JanMarvin/openxlsx2/pull/1701)
- Pivot caches of `xlsb` files are imported with their records.
  `options("openxlsx2.pivot_refresh" = TRUE)` leaves them empty to be
  refreshed on open.
- [`wb_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_data.md)
  gains `header_rows` to read a header that spans more than one row. The
  default is unchanged.
  [\#1706](https://github.com/JanMarvin/openxlsx2/pull/1706)
- [`wb_clean_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clean_sheet.md)
  gains a new attribute to fully remove tables from a sheet.
  [\#1709](https://github.com/JanMarvin/openxlsx2/pull/1709)
- Several inputs are now validated more thoroughly to avoid creating
  invalid output files. These were added based on fuzzing checks using
  [OOXMLValidator](https://github.com/JanMarvin/OOXMLValidator).
  [\#1718](https://github.com/JanMarvin/openxlsx2/pull/1718)

### Fixes

- `wb_add_data_table(..., total_row = ...)` checked for max column
  length instead of max row length and refused to write anything beyond
  the maximum number of columns.
  [\#1700](https://github.com/JanMarvin/openxlsx2/pull/1700)
- Several improvements to `xlsb` imports. This includes new features and
  some minor bugfixes.
  [\#1702](https://github.com/JanMarvin/openxlsx2/pull/1702)
- [`wb_clone_worksheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clone_worksheet.md)
  was improved. Cloning is still experimental: a warning is only thrown
  if the sheet contains elements like pivot tables, slicers, timelines,
  named regions, chart extensions, query tables, custom table styles,
  cell metadata or rich values.
  [\#1721](https://github.com/JanMarvin/openxlsx2/pull/1721)
- Fixed issues with
  [`wb_set_active_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/active_sheet-wb.md)
  ignoring
  [`wb_set_order()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_order.md).
  [\#1725](https://github.com/JanMarvin/openxlsx2/issues/1725)

### Breaking changes

- The options `openxlsx2.force_utf8_encoding` and
  `openxlsx2.native_encoding` were removed. Strings are now converted to
  UTF-8 when they are passed to C++, so the options are no longer
  needed. [\#1715](https://github.com/JanMarvin/openxlsx2/pull/1715)
- [`wb_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_data.md)
  gains `used_range` to limit reading ranges like `"A:B"` or `"1:2"` to
  only the required columns and rows plus one.
- [`wb_get_sheet_visibility()`](https://janmarvin.github.io/openxlsx2/dev/reference/sheet_visibility-wb.md)
  now returns the visibility in sheet order, matching
  [`wb_get_sheet_names()`](https://janmarvin.github.io/openxlsx2/dev/reference/sheet_names-wb.md).
  [`wb_set_order()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_order.md)
  keeps the active sheet instead of the active tab position.
  [\#1725](https://github.com/JanMarvin/openxlsx2/issues/1725)
- [`wb_set_selected()`](https://janmarvin.github.io/openxlsx2/dev/reference/active_sheet-wb.md)
  with numeric input now refers to the position of the tab, similar to
  how
  [`wb_set_active_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/active_sheet-wb.md)
  does.
  [`wb_set_order()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_order.md)
  keeps the active sheet active, instead of whichever sheet moved to its
  tab position.

------------------------------------------------------------------------

## openxlsx2 1.30

CRAN release: 2026-10-11

### New features

- [`wb_add_conditional_formatting()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_conditional_formatting.md)
  now covers a non consecutive `dims` with a single rule and writes its
  ranges into one `sqref` (`"A1:B2 C2:D3"`), so only the selected cells
  are formatted: `"A1:B2,C2:D3"`, the example
  [\#1347](https://github.com/JanMarvin/openxlsx2/pull/1347) introduced
  the feature with, used to become a single `A1:D3`. Overlapping blocks
  are cut apart, because a cell named twice in a `sqref` is counted
  twice ([\#1688](https://github.com/JanMarvin/openxlsx2/issues/1688),
  [\#1689](https://github.com/JanMarvin/openxlsx2/pull/1689),
  [@SchmidtPaul](https://github.com/SchmidtPaul)).
- Add `use_modification_date` argument to
  [`wb_save()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_save.md).
  This allows the resulting xlsx file to be cryptographically
  deterministic when given the same `wbWorkbook` object and when using
  the same zipping utility, which may prove to be convenient if the file
  is tracked within a Git repository
  ([\#1696](https://github.com/JanMarvin/openxlsx2/pull/1696),
  [@jistria](https://github.com/jistria)).

### Fixes

- A logic bug in `apply_numfmts()` was fixed that occurred in
  combination with `cols` used via
  [`wb_set_col_widths()`](https://janmarvin.github.io/openxlsx2/dev/reference/col_widths-wb.md).
  In addition automatic sizing can now be tweaked via an offset
  `"auto+n"`. [\#1683](https://github.com/JanMarvin/openxlsx2/pull/1683)
- [`wb_add_conditional_formatting()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_conditional_formatting.md)
  no longer builds every block but the first from the previous block’s
  leftovers when `dims` is non consecutive. `rule` was overwritten
  inside the loop over the blocks, so a `"colorScale"` got the colors as
  `cfvo` values, a `"containsText"` searched for the style name and a
  `"dataBar"` failed with `subscript out of bounds`. Broken for every
  type but `"expression"` since
  [\#1347](https://github.com/JanMarvin/openxlsx2/pull/1347)
  ([\#1684](https://github.com/JanMarvin/openxlsx2/pull/1684),
  [@SchmidtPaul](https://github.com/SchmidtPaul)).

### Breaking changes

- A non consecutive `dims` in
  [`wb_add_conditional_formatting()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_conditional_formatting.md)
  is covered by one rule instead of one per block. An aggregating type
  such as `"colorScale"` gets a single scale over the whole selection,
  and a relative reference in a rule is anchored to the top left cell of
  the first range rather than restarting in every block
  ([\#1688](https://github.com/JanMarvin/openxlsx2/issues/1688),
  [\#1689](https://github.com/JanMarvin/openxlsx2/pull/1689),
  [@SchmidtPaul](https://github.com/SchmidtPaul)).

------------------------------------------------------------------------

## openxlsx2 1.29

CRAN release: 2026-08-20

### New features

- `col2int` allows splitting on “,” and “;”.
  [\#1659](https://github.com/JanMarvin/openxlsx2/pull/1659)
- It is now possible to filter columns and rows with negative integer
  values passed to `cols` and `rows` in
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md).
  [\#1666](https://github.com/JanMarvin/openxlsx2/pull/1666)

### Fixes

- [`wb_clone_sheet_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clone_sheet_style.md)
  was missing a `key` column.
  [\#1663](https://github.com/JanMarvin/openxlsx2/pull/1663)
- Changing the order with
  [`wb_set_order()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_order.md)
  now changes the local sheet id in named regions.
  [\#1668](https://github.com/JanMarvin/openxlsx2/pull/1668)
- Fixes to XLSB parser, including a typo in external references and some
  nulled `XLWideString`.
  [\#1670](https://github.com/JanMarvin/openxlsx2/pull/1670)
- Row attributes for input files without explicit row attribute in the
  internal XML were imported with incorrect order. While omitting the
  row attribute is a feature of the standard, it is rarely used.
  [\#1677](https://github.com/JanMarvin/openxlsx2/pull/1677)

### Breaking changes

- Default value for `scheme` was changed to `""` in
  [`create_font()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_font.md).
  Documentation regarding `scheme` argument was updated.
  [\#1673](https://github.com/JanMarvin/openxlsx2/pull/1673)

------------------------------------------------------------------------

## openxlsx2 1.28

CRAN release: 2026-07-02

### New features

- Initial support for files with diagrams.
  [\#1643](https://github.com/JanMarvin/openxlsx2/pull/1643)

### Fixes

- Build vignette if `encharter` is not available.
- Enhanced `df_to_xml()` speed and prevented double-escaping of XML
  entities, resolving an issue where hyperlinks with ampersands (`&`)
  were broken.
  [\#1636](https://github.com/JanMarvin/openxlsx2/pull/1636),
  [\#1637](https://github.com/JanMarvin/openxlsx2/pull/1637)
- It is now possible to pass custom formula arguments to total rows when
  writing data tables.
  [\#1638](https://github.com/JanMarvin/openxlsx2/pull/1638)
- Add `builtins` argument to
  [`wb_get_named_regions()`](https://janmarvin.github.io/openxlsx2/dev/reference/named_region-wb.md).
  [\#1639](https://github.com/JanMarvin/openxlsx2/pull/1639)
- [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md)
  no longer drops all but the last worksheet’s `vmlDrawing*.vml.rels` on
  a load + save round-trip. The `wb$vml_rels` initialisation was inside
  the read loop and wiped on every iteration
  ([\#1641](https://github.com/JanMarvin/openxlsx2/pull/1641),
  [@SchmidtPaul](https://github.com/SchmidtPaul)).
- [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md)
  now drops the `pageSetup` `r:id` reference pointing to the
  intentionally unshipped `printerSettings` binary blob, avoiding a
  dangling relationship that triggered a repair prompt on round-trip
  ([\#1640](https://github.com/JanMarvin/openxlsx2/issues/1640),
  [@SchmidtPaul](https://github.com/SchmidtPaul))
- `wb_add_font(update = )` no longer corrupts the worksheet when the
  targeted range spans two or more distinct cell styles. The loop over
  styles reused the `sel` variable for the font-element selector,
  clobbering the numeric cell index it also depends on (regression from
  [\#1625](https://github.com/JanMarvin/openxlsx2/pull/1625),
  [@SchmidtPaul](https://github.com/SchmidtPaul)).
- `wb_color(name = , format = "RGBA")` no longer returns the wrong
  colour. `name` and `hex` are alternative inputs, but both
  `validate_color()` calls fired, applying the RGBA alpha-swap twice
  (e.g. `name = "blue"` came out as red); the calls are now mutually
  exclusive ([\#1649](https://github.com/JanMarvin/openxlsx2/pull/1649),
  [@SchmidtPaul](https://github.com/SchmidtPaul)).
- [`wb_add_conditional_formatting()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_conditional_formatting.md),
  [`wb_merge_cells()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_merge_cells.md),
  [`wb_unmerge_cells()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_merge_cells.md)
  and
  [`wb_set_base_colors()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_base_colors.md)
  now warn about unknown or misspelled arguments instead of silently
  dropping them, bringing them in line with the other `wb_add_*`
  functions
  ([\#1646](https://github.com/JanMarvin/openxlsx2/issues/1646),
  [@SchmidtPaul](https://github.com/SchmidtPaul)).
- The
  [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  documentation stated that `rows = 0` would affect only the column
  names, but that combination has always raised an error; the line now
  points to `select = "col_names"` instead
  ([\#1651](https://github.com/JanMarvin/openxlsx2/pull/1651),
  [@SchmidtPaul](https://github.com/SchmidtPaul)).
- Fixed
  [`wb_set_row_heights()`](https://janmarvin.github.io/openxlsx2/dev/reference/row_heights-wb.md)
  which did not set the key variable.
- `wb_add_conditional_formatting(type = "beginsWith")` tested a string
  literal instead of `rule`, so a `rule` that is not text slipped
  through. It is now rejected like in the other text types.

### Breaking changes

- Long deprecated argument `x` was removed from
  [`wb_get_named_regions()`](https://janmarvin.github.io/openxlsx2/dev/reference/named_region-wb.md).

### Internal Changes

- Bump `pugixml` to 1.16

------------------------------------------------------------------------

## openxlsx2 1.27

CRAN release: 2026-05-25

### Fixes

- [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  no longer slows down when called with large data frames.
  [\#1624](https://github.com/JanMarvin/openxlsx2/pull/1624)

### Internal Changes

- `cc` gained a `key` column
  (`as.numeric(row) * 16384L + col2int(col))`). This avoids recreating
  this key various times.
- [`wb_get_cell_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_cell_style.md)
  no longer clones.

------------------------------------------------------------------------

## openxlsx2 1.26

CRAN release: 2026-04-17

### New features

- Tables now accept a new `params` argument that can be used for
  filtering. [\#1126](https://github.com/JanMarvin/openxlsx2/pull/1126)
- Added support for `encharter`.
  [\#1602](https://github.com/JanMarvin/openxlsx2/pull/1602)

### Fixes

- Restore
  [`wb_add_image()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_image.md)
  that was broken in 1.24
  [\#1598](https://github.com/JanMarvin/openxlsx2/pull/1598)
- Formulas with `array = TRUE` now extend over the selected `dims`
  range. The `cm = TRUE` warning was removed.

------------------------------------------------------------------------

## openxlsx2 1.25

CRAN release: 2026-03-07

### Fixes

- Fixed missing header for older clang. This fixes the CRAN Mac builds
  [\#1585](https://github.com/JanMarvin/openxlsx2/pull/1585)
- Fixed `finalize()` calls after `clone()` and `clone(deep = TRUE)`.
  [\#1587](https://github.com/JanMarvin/openxlsx2/pull/1587) (Same bug
  report as the previous fix for `finalize()`.)
- If no zip tool is available (e.g., in R without Rtools on Windows and
  `R_ZIPCMD` is unset), the package no longer attempts to use
  [`utils::zip()`](https://rdrr.io/r/utils/zip.html).
  [\#1591](https://github.com/JanMarvin/openxlsx2/pull/1591)

### Internal Changes

- [`read_xml()`](https://janmarvin.github.io/openxlsx2/dev/reference/read_xml.md)
  got a `comments` argument that can either read XML comments or return
  only XML comments

### Breaking changes

- [`create_dxfs_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_dxfs_style.md)
  and
  [`wb_add_dxfs_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_dxfs_style.md)
  gained a new argument `format_code` to allow varying number format
  ids. If not set, the function behaves similarly to before. But the
  argument order has changed.

------------------------------------------------------------------------

## openxlsx2 1.24

CRAN release: 2026-02-21

### New features

- Provide new SHA base password hash based on `openssl`. This will be
  used if `openssl` is installed, otherwise the legacy implementation
  will be used.
  [\#1538](https://github.com/JanMarvin/openxlsx2/pull/1538)
- Add `path` argument to
  [`xml_attr_mod()`](https://janmarvin.github.io/openxlsx2/dev/reference/xml_attr_mod.md).
  This allows changing the attribute of an XML node nested deeper in
  code.

### Fixes

- In certain environments a zip tool is available via
  `Sys.which("zip")`, but `Sys.getenv("R_ZIPCMD")` is not configured.
  When writing, we would detect the first and continue trying
  [`utils::zip()`](https://rdrr.io/r/utils/zip.html), but never passed
  `Sys.which("zip")`. This has been corrected.
  [\#1533](https://github.com/JanMarvin/openxlsx2/pull/1533)
- Fix reading uninitialized cells.
  [\#1546](https://github.com/JanMarvin/openxlsx2/pull/1546)
- Various changes to comment and thread handling code.
- Fixed immediate `finalize()` calls after
  [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md).
  [\#1576](https://github.com/JanMarvin/openxlsx2/pull/1576)

### Internal Changes

- Cleanup and remove `waldo` from `testthat` helper functions.
- Update many manual pages.
- Cleanups for consistency in internal XML handler code.

------------------------------------------------------------------------

## openxlsx2 1.23.1

CRAN release: 2026-01-19

### Fixes

- Fix UBSAN error triggered by a test added in 1.23
- Avoid `format(dt_val, "%p")` in
  [`apply_numfmt()`](https://janmarvin.github.io/openxlsx2/dev/reference/apply_numfmt.md)

------------------------------------------------------------------------

## openxlsx2 1.23

CRAN release: 2026-01-16

### New features

- Check valid ranges and inputs in
  [`col2int()`](https://janmarvin.github.io/openxlsx2/dev/reference/col2int.md)
  and `int2row()`.
  [\#1491](https://github.com/JanMarvin/openxlsx2/pull/1491)
- With
  [`validate_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/dims_helper.md),
  a new validation helper for `dims` has been added.
  [\#1498](https://github.com/JanMarvin/openxlsx2/pull/1498)
- The argument `na` replaces `na.strings` and `na.numbers` in read and
  write functions. Per default this is either a waiver in write
  functions or a character vector in read functions. If strings and
  numbers should be passed to a read function
  `na = list(strings = ..., numbers = ...)` should be used. In addition
  a matching option was added `option("openxlsx2.na")`. The previous
  default values and option remain for the foreseeable future.
  [\#1499](https://github.com/JanMarvin/openxlsx2/pull/1499)
- It is now possible to apply numeric formats via
  `wb_to_df(apply_numfmts = TRUE)` to preview numeric formats. The
  function is still experimental and incomplete. There is limited
  support for builtin styles. But this should improve setting the
  automatic column width for worksheets with numeric styles.
  [\#1501](https://github.com/JanMarvin/openxlsx2/pull/1501)
- Removal of `border`, `fill`, `font` and `numfmt` is possible setting
  these to `NULL`.
  [\#1511](https://github.com/JanMarvin/openxlsx2/pull/1511)
- Extend conditional formatting for databars.
  ([\#1523](https://github.com/JanMarvin/openxlsx2/pull/1523),
  [@balthasars](https://github.com/balthasars))

### Fixes

- It is now possible to add filters via
  [`write_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_xlsx.md)
  without tables.
  [\#1495](https://github.com/JanMarvin/openxlsx2/pull/1495)
- Improve time detection in cases where a time style was mistaken as a
  datetime. This also fixes a case, where a time value exceeds a day. In
  this case, spreadsheet software will handle it as a datetime starting
  in 1900-01-01. With format `"[h]:mm:ss"` the value `42.5` now becomes
  `1900-02-11 12:00:00`.
- Avoid very narrow column widths with
  `wb_set_col_widths(..., widths = "auto")`.

### Internal Changes

- C++ functions used in loading and writing files have seen another
  round of cleanups.
- Cleanups in
  [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  to increase coverage and to be more precise in error messages.
- Internal border logic was cleaned up.
- Cleanups for
  [`dims_to_dataframe()`](https://janmarvin.github.io/openxlsx2/dev/reference/dims_to_dataframe.md)
  and `do_cell_init()`. Both are used extensively in the package.
  [\#1515](https://github.com/JanMarvin/openxlsx2/pull/1515)

### Breaking changes

- The `wbWorkbook` class now provides a `finalizer` that will clean up
  temporary objects that belong to an input file and were extracted
  during
  [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md).
  Note: these objects are not tracked across clones of a workbook.
- Style manager helpers that return style ids, check now if a selected
  style is available.

------------------------------------------------------------------------

## openxlsx2 1.22

CRAN release: 2025-12-07

### New features

- Added a `hide_blanks` argument to
  [`wb_set_row_heights()`](https://janmarvin.github.io/openxlsx2/dev/reference/row_heights-wb.md),
  allowing all blank rows in a worksheet to be hidden.
  [\#1464](https://github.com/JanMarvin/openxlsx2/pull/1464)
- Extended `"-"` and `"+"` to represent minimum and maximum columns or
  rows when reading with
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  using `dims` such as `"A1:++"`.
  [\#1466](https://github.com/JanMarvin/openxlsx2/pull/1466)

### Fixes

- Newly created workbooks can now be saved as `.xlsm` files that open
  correctly in spreadsheet software.
  [\#1453](https://github.com/JanMarvin/openxlsx2/pull/1453)
- Added the missing `interactive` argument to
  [`wb_open()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_open.md).
- Fixed an issue where
  [`wb_remove_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_comment.md)
  failed if not every sheet had comments and the comments matched the
  sheet ordering.
  [\#1468](https://github.com/JanMarvin/openxlsx2/pull/1468)

### Internal Changes

- [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  now uses integer columns in the `tt` data frame (used for type
  guessing), reducing memory usage.
  [\#1459](https://github.com/JanMarvin/openxlsx2/pull/1459)
- General C++ cleanups (no user-facing impact).
- Fixed test issues with
  [`as.POSIXct()`](https://rdrr.io/r/base/as.POSIXlt.html) on R \<
  4.3.0, where time zones were dropped. Additional
  `stringsAsFactors = FALSE` updates ensure tests run on R 3.6.0 (when
  using `CXX_STD=CXX11` in `src/Makevars`).
- The `zip` package is now only used as a fallback when no system zip
  tool is available. By default,
  [`utils::zip()`](https://rdrr.io/r/utils/zip.html) is used, enabling
  use of optimized system-level zip tools.
  [\#1475](https://github.com/JanMarvin/openxlsx2/pull/1475)

### Breaking changes

- Wrapper functions were never intended to mutate workbook objects.
  Tests now enforce this, and functions that previously modified
  workbooks implicitly have been corrected. Users must explicitly assign
  wrapper results to apply modifications.
  [\#1454](https://github.com/JanMarvin/openxlsx2/pull/1454)

``` r

wb <- wb_workbook()
wb <- wb_add_worksheet(wb)

# Previously mutated wb implicitly
wb_add_fill(wb, dims = wb_dims(x = mtcars))

# Going forward, explicit assignment is required
wb <- wb_add_fill(wb, dims = wb_dims(x = mtcars))
```

- Deprecated functions
  [`write_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_data.md),
  [`write_datatable()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_datatable.md),
  and
  [`write_formula()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_formula.md)
  are now defunct.
- Passing a row vector to
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  now determines output order, matching the behavior of the cols
  argument. [1460](https://github.com/JanMarvin/openxlsx2/pull/1460)

------------------------------------------------------------------------

## openxlsx2 1.21

CRAN release: 2025-10-31

### Fixes

- Improve date detection to ignore numfmt ‘GENERAL’
- Fix handling of three and four digit hex colors
  ([1445](https://github.com/JanMarvin/openxlsx2/pull/1445),
  [@rogerssam](https://github.com/rogerssam))

------------------------------------------------------------------------

## openxlsx2 1.20

CRAN release: 2025-09-29

### New features

- If a sheet name is a factor, it will be treated as character.
  [1436](https://github.com/JanMarvin/openxlsx2/pull/1436)
- Export
  [`wb_set_page_setup()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_page_setup.md)
  and include a few more print options.

### Fixes

- The speedup of the style functions caused a bug, where adding borders
  on a cell range with different cell styles, assigned the inner cell
  styles in an arbitrary order.
  [1431](https://github.com/JanMarvin/openxlsx2/pull/1431)
- The `...` argument of
  [`convert_date()`](https://janmarvin.github.io/openxlsx2/dev/reference/convert_date.md)/[`convert_datetime()`](https://janmarvin.github.io/openxlsx2/dev/reference/convert_date.md)
  has been removed. The description was updated to reflect this change.

------------------------------------------------------------------------

## openxlsx2 1.19

CRAN release: 2025-08-25

### New features

- Add `fix` argument to
  [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md).
  This allows setting the type of the dimension. The default is a
  relative reference, but it can be fully fixed `"all"`, rows fixed
  `"row"`, or columns fixed `"col"`.
  [1417](https://github.com/JanMarvin/openxlsx2/pull/1417)
- Initial support for files with webextensions.
  [1422](https://github.com/JanMarvin/openxlsx2/pull/1423)

### Fixes

- Fixed a regression where changes to the internal structure of
  conditional formatting prevented files from loading. Unfortunately,
  the issue turned out to be more severe. When a worksheet cell contains
  multiple conditional formatting rules with expressions, the cell
  references may get shuffled. In cases where a single cell is linked to
  multiple conditional formatting rules with expressions, the system
  attempts to dynamically extend the references. If this process fails,
  it’s because the cell ranges cannot be extended to the same size. If
  it succeeds, the references are still likely to be shuffled.
  [1420](https://github.com/JanMarvin/openxlsx2/pull/1420)
- Optimize certain style functions by preventing duplicate creation of
  the
  [`dims_to_dataframe()`](https://janmarvin.github.io/openxlsx2/dev/reference/dims_to_dataframe.md)
  object. Previously, it was being generated twice; running it only once
  improves performance specifically when applied to large cell ranges.
  [1425](https://github.com/JanMarvin/openxlsx2/pull/1425)

### Breaking changes

- The `magrittr` package is no longer imported by `openxlsx2`. Users
  that rely on the `magrittr` pipe operator `%>%` should load the
  package manually.
  [1409](https://github.com/JanMarvin/openxlsx2/pull/1409)

------------------------------------------------------------------------

## openxlsx2 1.18

CRAN release: 2025-07-29

### New features

- Add `bg_color` argument to
  [`wb_add_fill()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_fill.md)
  to actually make use of various `pattern` types.
- Add arguments to create diagonal borders in
  [`wb_add_border()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_border.md).

### Fixes

- Support loading and saving workbooks with conditional formatting in
  pivot tables. [1397](https://github.com/JanMarvin/openxlsx2/pull/1397)
- Fix a missing `id` attribute in drawings XML code. Older files can
  fixed with loading and saving again.
  [1402](https://github.com/JanMarvin/openxlsx2/pull/1402)

### Internal Changes

- The conditional formatting structure was changed to a data frame. This
  allows handling pivot attributes.
  [1397](https://github.com/JanMarvin/openxlsx2/pull/1397)

### Breaking changes

- The default value of `start_row` in
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md),
  [`read_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md),
  and
  [`wb_read()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  has been changed from `1` to `NULL`. Reading with
  `start_row`/`start_col` will now fill the data frame, even if the
  actual data starts later.

``` r

wb <- wb_workbook()$add_worksheet()$add_data(x = head(cars), dims = "D4")
# previously this would return a data frame of 6 x 2 and now it returns 10 x 5
wb$to_df(start_col = 1, start_row = 1, col_names = FALSE)
```

------------------------------------------------------------------------

## openxlsx2 1.17

CRAN release: 2025-07-04

### Fixes

- [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  no longer converts column names to scientific notation. This fixes a
  regression (from the UTC change). The conversion occurred, if the cell
  that is used as column name, is of type numeric. Similar to the
  default in R `10000` would convert to `1e+05`. While such conversions
  might still happen in numeric values, they should not occur in the
  column names.

### Internal changes

- The provided pugixml functions allow now for a deeper nesting of nodes
  including wildcards. Previously the nesting was restricted to three
  levels. This limit has been lifted.
  [1356](https://github.com/JanMarvin/openxlsx2/pull/1356)
- Cleanups to `xlsb` and other c++ parts of the code. Avoid a few
  `to_string()` and `std::string()` casts.

------------------------------------------------------------------------

## openxlsx2 1.16

CRAN release: 2025-06-05

### New features

- Reading dims with dollar signs is now possible
  `wb$to_df(dims = "A$1:A$5")` and incorrectly selected sheets now throw
  a warning instead of an incorrect “sheet found, but contains no data”
  message.
- Slightly adjusted
  [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  to create regions from decreasing consecutive columns and rows.
  [1353](https://github.com/JanMarvin/openxlsx2/pull/1353)
- Reading dims with dollar signs is now possible
  `wb$to_df(dims = "A$1:A$5")` and incorrectly selected sheets now throw
  a warning instead of an incorrect “sheet found, but contains no data”
  message. [1338](https://github.com/JanMarvin/openxlsx2/pull/1338)
- Add `format` argument to
  [`wb_color()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_color.md)/[`wb_colour()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_color.md).
  This allows setting the input format to `RGBA`.
  ([1341](https://github.com/JanMarvin/openxlsx2/pull/1341),
  [@J-Moravec](https://github.com/J-Moravec))
- Add `update` argument to
  [`wb_add_border()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_border.md).
  This way it is possible to preserve intersecting borders.
  [1343](https://github.com/JanMarvin/openxlsx2/pull/1343)
- Add `update` argument to
  [`wb_add_font()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_font.md).
  This way it is possible to update font elements.
  [1153](https://github.com/JanMarvin/openxlsx2/pull/1153)

### Fixes

- [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md)
  now uses
  [`wb_add_named_region()`](https://janmarvin.github.io/openxlsx2/dev/reference/named_region-wb.md)
  internally. This prevents non fixed named regions.
- Fixed a bug in
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  where `show_formula` in combination with shared formulas and specified
  `dims`, would result in incorrect returns or errors.
  [1366](https://github.com/JanMarvin/openxlsx2/pull/1366)

### Breaking changes

- `dims` will now respect the order in which they are sorted. So
  `"B2:A1"` will no longer equal `"A1:B2"`.
  [1353](https://github.com/JanMarvin/openxlsx2/pull/1353)
- Conditional formatting allows now for non consecutive dims such as
  `"A1:B2,C2:D3"`. This causes a change in previous behavior, where the
  outer cells of a dimension were used to construct the range to which
  the conditional formatting was applied.
  [1347](https://github.com/JanMarvin/openxlsx2/pull/1347)
- Nulling a color or border style in
  [`wb_add_border()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_border.md)
  now automatically nulls the corresponding color/border style.
  [1343](https://github.com/JanMarvin/openxlsx2/pull/1343)

------------------------------------------------------------------------

## openxlsx2 1.15

CRAN release: 2025-04-25

### Maintenance

- Legacy
  [`create_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_comment.md)
  is now deprecated in favor of
  [`wb_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_comment.md).
- Usage of `rows` and `cols` is now deprecated in favor of
  `wb_dims(rows = ..., cols = ...)`.

### New features

- A normalization function was added for separators in formulas. In
  English locales, formulas require a comma as argument separator,
  locales that use the comma a decimal separator, a semicolon is used as
  argument separator. We added a check to replace semicolons added in
  formulas, because these were hard to spot and if overlooked could
  brick the XML worksheet.

### Fixes

- Grouping of rows does no longer require the rows to be initialized in
  the worksheet.
  [1303](https://github.com/JanMarvin/openxlsx2/pull/1303)
- Fix another case where `cc` was unintentionally shorten when applying
  a `cm` formula. Not sure if the cause for this is in the `cm` formula
  or in some other place.
- [`write_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_xlsx.md)
  now handles `table_name` as documented.
  [1314](https://github.com/JanMarvin/openxlsx2/pull/1314)
- Writing the character strings `"Inf"`, `"-Inf"`, and `"NaN"` is now
  possible. [1317](https://github.com/JanMarvin/openxlsx2/pull/1317)

### Internal changes

- Previously, when loading a workbook, the included styles were broken
  down, with XML styles converted into data frame objects. However,
  these results were only used to generate a sequence.
- Similarly, if available, the entire shared strings table was converted
  to text upon loading. Now, this conversion is postponed until
  explicitly requested. Both approaches have their advantages: reading
  shared strings on load is useful when they are extensively shared
  across worksheets and multiple worksheets are retrieved via
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md),
  while delaying conversion saves memory and computation time when not
  required. However, in the latter case, shared strings across multiple
  worksheets will need to be converted each time they are accessed. The
  impact of this change should be monitored.
- [`dims_to_dataframe()`](https://janmarvin.github.io/openxlsx2/dev/reference/dims_to_dataframe.md)
  was improved to better handle many combined dims like “A1:B1,A3:D4”

### Breaking changes

- Improved performance when reading .xlsx files containing a large
  number of datetime variables. Datetime columns are now consistently
  returned as `POSIXct` objects in the UTC timezone.
  [1331](https://github.com/JanMarvin/openxlsx2/pull/1331)
  - **Reason:** Standardizing datetime representation to UTC simplifies
    internal handling and eliminates complexities related to local
    timezones and Daylight Saving Time during data import, leading to
    performance benefits.
  - **Impact:** Previously, datetimes were returned in the system’s
    local timezone
    ([`Sys.timezone()`](https://rdrr.io/r/base/timezones.html)). Users
    will now receive datetimes in UTC (same date and time, but different
    timezone). If local time representation is needed, explicit
    conversion using functions like `lubridate::force_tz()` is required
    after reading the data.

------------------------------------------------------------------------

## openxlsx2 1.14

CRAN release: 2025-03-20

### New features

- A new experimental `flush` argument has been introduced to
  [`wb_save()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_save.md),
  allowing a custom XML streaming function for worksheets to help
  prevent memory spikes. This feature has only been tested within
  `openxlsx2` and not extensively with spreadsheet software. Since it
  bypasses certain fail-safe mechanisms, including XML validity checks,
  it should only be used as a last-resort solution.
  [1255](https://github.com/JanMarvin/openxlsx2/pull/1255) This expects
  all inputs to be UTF-8, therefore it might not work with R running in
  different locale sessions, if non ASCII characters are used.

### Fixes

- Input validation has been added to
  [`fmt_txt()`](https://janmarvin.github.io/openxlsx2/dev/reference/fmt_txt.md),
  similar to how it has been added to the `create_*()` family a while
  ago. [1280](https://github.com/JanMarvin/openxlsx2/pull/1280)
- Aligned with the standard, `openxlsx2` now uses a `baseColWith` of `8`
  (previously `8.43`). The standard requires an integer and we provided
  a float. This fixes an issue with third party software.
  [1284](https://github.com/JanMarvin/openxlsx2/pull/1284) Files with
  the previously incorrect `baseColWidth` can be loaded and saved and
  the fix will be applied.
- Fixed a bug, where it was impossible to add data to a worksheet with a
  `cm` formula. This is a regression that was introduced with the
  internal changes in the previous release. The fix also restores
  writing `cm` formulas.
  [1287](https://github.com/JanMarvin/openxlsx2/pull/1287)
- Some changes were implemented to ease interaction with the python
  library `openpyxl` used by `pandas`.
  [1289](https://github.com/JanMarvin/openxlsx2/pull/1289),
  [1291](https://github.com/JanMarvin/openxlsx2/pull/1291)
- Corrected the documentation for
  [`wb_add_font()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_font.md).
  [1293](https://github.com/JanMarvin/openxlsx2/pull/1293)

### Breaking changes

- Single vector character classes will be treated as vector input. This
  extends the handling of `glue`, added in the previous release, and
  covers now all `character` classes, including
  [`fmt_txt()`](https://janmarvin.github.io/openxlsx2/dev/reference/fmt_txt.md).

------------------------------------------------------------------------

## openxlsx2 1.13

CRAN release: 2025-02-15

### New features

- It is now possible to create shapes using
  [`create_shape()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_shape.md).
  [1231](https://github.com/JanMarvin/openxlsx2/pull/1231)
- Various input checks were added to the style helpers
- [`write_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_xlsx.md)
  now accepts
  [`wb_set_base_font()`](https://janmarvin.github.io/openxlsx2/dev/reference/base_font-wb.md)
  arguments to set the base font (size, color, name) for the entire
  workbook. ([1262](https://github.com/JanMarvin/openxlsx2/pull/1262),
  [@uhkeller](https://github.com/uhkeller))

### Fixes

- The first formula in a workbook can now be a shared formula.
  [1223](https://github.com/JanMarvin/openxlsx2/pull/1223)
- Avoid passing ASCII strings through `Rcpp::String()`. Previously all
  `cc` columns were passed through `Rcpp::String()` to avoid encoding
  issues on non unicode systems.
  [1224](https://github.com/JanMarvin/openxlsx2/pull/1224)
- [`fmt_txt()`](https://janmarvin.github.io/openxlsx2/dev/reference/fmt_txt.md)
  is now indifferent about `color` and `colour`.
  [1229](https://github.com/JanMarvin/openxlsx2/pull/1229)
- Improve `set_col_widths(widths = "auto")`. This should avoid very wide
  columns for numeric columns.
  [1239](https://github.com/JanMarvin/openxlsx2/pull/1239)

### Internal changes

- Update of internal pugixml library
- Switch to `f_attr` to handle more formula attributes
- Remove the use of `cc_out` when writing output files
- Refactoring of
  [`wb_add_border()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_border.md)
  ([@pteridin](https://github.com/pteridin))
- Trim internal `cc` data frame to only a selected set of columns

### Breaking changes

- Style helpers will accept colors only if provided via
  [`wb_color()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_color.md).
  This broke a single example case that was still using
  `c(rgb = "FF808080")` this can be converted to
  `wb_color(hex = "FF808080")`.

------------------------------------------------------------------------

## openxlsx2 1.12

CRAN release: 2024-12-19

### New features

- [`wb_set_properties()`](https://janmarvin.github.io/openxlsx2/dev/reference/properties-wb.md)
  now has a `datetime_modify` option.
  [1176](https://github.com/JanMarvin/openxlsx2/pull/1176)
- Make non consecutive equal sized dims behave similar to non equal
  sized non consecutive dims. This makes `dims = "A1:A5,C1:D5"` behave
  similar to `dims = "A1,C1:D1,A2:A5,C2:D5"`.
  [1183](https://github.com/JanMarvin/openxlsx2/pull/1183)
- Improvements to the internal C++ code in
  [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md)
  to avoid string copies.
  [1184](https://github.com/JanMarvin/openxlsx2/pull/1184) This is a
  continuation of work started in
  [1177](https://github.com/JanMarvin/openxlsx2/pull/1177) to speedup
  [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md)/[`wb_add_data_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data_table.md).
- Extend the `bookview` handling. It is now possible to add more than
  one `bookview` using `wb_set_bookview(view = 2L)` and to remove
  additional `bookview`s with
  [`wb_remove_bookview()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_set_bookview.md).
  Available `bookview`s can be inspected with
  [`wb_get_bookview()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_set_bookview.md).
  [1193](https://github.com/JanMarvin/openxlsx2/pull/1193)
- Actually implement `sep` functionality in
  [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md)
  and
  [`wb_add_data_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data_table.md)
  for list columns in `x`.
  [1200](https://github.com/JanMarvin/openxlsx2/pull/1200)
- `create_sparklines` now allows to add multiple sparklines as a group.
  ([1205](https://github.com/JanMarvin/openxlsx2/pull/1205),
  [@trekonom](https://github.com/trekonom))

### Fixes

- Create date is not reset to the present time in each call to
  [`wb_set_properties()`](https://janmarvin.github.io/openxlsx2/dev/reference/properties-wb.md).
  [1176](https://github.com/JanMarvin/openxlsx2/pull/1176)
- Improve handling of file headers and footers for a case where
  [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md)
  would previously fail.
  [1186](https://github.com/JanMarvin/openxlsx2/pull/1186)
- Partial labels were written only over the first element and only if
  assigned in an ordered fashion.
  [1189](https://github.com/JanMarvin/openxlsx2/pull/1189)
- Enable use of
  [`current_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/waivers.md)
  in
  [`create_sparklines()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_sparklines.md).
  This is the default for the function, but was not supported.
- When setting headers and footers, elements can now be skipped with
  `NA` as documented.
  [1211](https://github.com/JanMarvin/openxlsx2/pull/1211)

### Breaking changes

- [`wb_workbook()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_workbook.md)
  and the underlying `wbWorkbook` object gained a new argument
  `datetime_modified`. This argument was added after `datetime_created`
  and changes the number and ordering of arguments.
  [1176](https://github.com/JanMarvin/openxlsx2/pull/1176)

------------------------------------------------------------------------

## openxlsx2 1.11

CRAN release: 2024-11-14

### New features

- Add `hide_no_data_items` option in
  [`wb_add_slicer()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_slicer.md).
  [1169](https://github.com/JanMarvin/openxlsx2/pull/1169)

### Fixes

- Previously rows that trigger scientific notation (e.g. `1e+05`) would
  cause issues, when matched against a non scientific version.
  [1170](https://github.com/JanMarvin/openxlsx2/pull/1170)
- When using `wb_add_data_table(..., total_row = TRUE)` the last row of
  the data table in the workbook was mistakenly overwritten with the
  total row formula, which should have been placed below the last row of
  the table. This caused loss of data.
  [1179](https://github.com/JanMarvin/openxlsx2/issues/1179)

------------------------------------------------------------------------

## openxlsx2 1.10

CRAN release: 2024-10-17

### New features

- When writing a file with `na.strings = NULL`, the file will not
  contain any reference to the blank cell. Depending on the number of
  missings in a data set, this can reduce the file size significantly.
  [1111](https://github.com/JanMarvin/openxlsx2/pull/1111)

- [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  gained a new argument `show_hyperlinks` which returns the target or
  location of a hyperlink, instead of the links description.
  [1136](https://github.com/JanMarvin/openxlsx2/pull/1136)

- A new wrapper function
  [`wb_add_hyperlink()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_hyperlink.md)
  extends the capabilities of writing hyperlinks to shared hyperlinks.
  Shared hyperlinks bring along internal changes that are noted below.
  [1137](https://github.com/JanMarvin/openxlsx2/pull/1137)

- Add `address` field to
  [`wb_add_image()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_image.md).
  This can be used to add a url or mailto address to an image
  ([1138](https://github.com/JanMarvin/openxlsx2/pull/1138), conversion
  from a PR by [@jistria](https://github.com/jistria) for `openxlsx`)

- It is now possible to remove hyperlinks with either
  `wb_remove_hyperlinks()` or
  [`wb_clean_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clean_sheet.md).
  [1139](https://github.com/JanMarvin/openxlsx2/pull/1139)

- [`wb_add_data_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data_table.md)
  will throw a warning if non distinct column names are found and will
  fix this for the user. Non distinct can be duplicated or even upper
  and lower case `x` and `X`.
  [1150](https://github.com/JanMarvin/openxlsx2/pull/1150)

### Fixes

- The integration of the shared formula feature in the previous release
  broke the silent extension of dims, if a single cell `dims` was
  provided for an `x` that was larger than a single cell in
  [`wb_add_formula()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_formula.md).
  [1131](https://github.com/JanMarvin/openxlsx2/pull/1131)

- Fixed a regression in the previous release, where
  [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  would pass column names passed via `cols` to
  [`col2int()`](https://janmarvin.github.io/openxlsx2/dev/reference/col2int.md)
  which could cause overflow errors resulting in a failing check.
  [1133](https://github.com/JanMarvin/openxlsx2/pull/1133)

- Fix cloning from worksheets with multiple images.

- Improved `wb_to_df(types = ...)`. Previously if used on unordered data
  this could cause unintended class order. `types` no longer requires
  knowledge of the order of the variables. Not all variables must be
  specified and it accepts character classes as well.
  [1147](https://github.com/JanMarvin/openxlsx2/pull/1147)

- Improve creation of table ids. Previously, on a dirty workbook, unique
  table ids were not enforced. This caused duplicated table ids, which
  lead to errors in spreadsheet software.
  [1152](https://github.com/JanMarvin/openxlsx2/pull/1152)

### Internal changes

- The handling of shared hyperlinks has been updated. Previously, when
  loading a file with shared hyperlinks, they were converted into
  `wbHyperlink` objects (a legacy from `openxlsx`). With recent internal
  changes, hyperlinks are no longer automatically transformed into
  `wbHyperlink` objects. If you still require these objects, you can use
  the internal function `wb_to_hyperlink(wb, sheet = 1)`. However,
  please note that this class is not essential for `openxlsx2` and may
  be further simplified or removed in the future without notice.
  [1137](https://github.com/JanMarvin/openxlsx2/pull/1137)

------------------------------------------------------------------------

## openxlsx2 1.9

CRAN release: 2024-09-08

### New features

- Experimental support for shared formulas. Similar to spreadsheet
  software, when a cell is dragged to horizontally or vertically. This
  requires the formula to be written only for a single cell and it is
  filled by spreadsheet software for the remaining dimensions.
  [`wb_add_formula()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_formula.md)
  gained a new argument `shared`.
  [1074](https://github.com/JanMarvin/openxlsx2/pull/1074)

- Experimental support for reading shared formulas. If `show_formula` is
  used with
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md),
  we try to show the value that is shown in spreadsheet software.
  [1091](https://github.com/JanMarvin/openxlsx2/pull/1091)

- It is possible to read cells containing formulas as formula.
  [1103](https://github.com/JanMarvin/openxlsx2/pull/1103)

### Fixes

- If a font unknown to `openxlsx2` is used
  [`wb_set_col_widths()`](https://janmarvin.github.io/openxlsx2/dev/reference/col_widths-wb.md)
  defaults to using the workbooks default font.
  [1080](https://github.com/JanMarvin/openxlsx2/pull/1080)

- Previously, if only `cols` and `rows` were passed to
  [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  and row `1` was selected, incorrect results were returned. This has
  been fixed. [1094](https://github.com/JanMarvin/openxlsx2/pull/1094)

- [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  no longer ignores `above`, `below`, `left`, `right` if `from_dims` is
  not supplied. [1104](https://github.com/JanMarvin/openxlsx2/pull/1104)

- [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  with `skip_hidden_rows = TRUE` works now if a file path is passed.
  [1122](https://github.com/JanMarvin/openxlsx2/pull/1122)

------------------------------------------------------------------------

## openxlsx2 1.8

CRAN release: 2024-07-07

### Maintenance

- Legacy
  [`write_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_data.md),
  [`write_datatable()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_datatable.md),
  [`write_formula()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_formula.md),
  [`write_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/comment_internal.md)
  are now deprecated in favor of
  [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md),
  [`wb_add_data_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data_table.md),
  [`wb_add_formula()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_formula.md),
  and
  [`wb_add_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_comment.md).
  ([1064](https://github.com/JanMarvin/openxlsx2/pull/1064),
  [@olivroy](https://github.com/olivroy)).

- [`convertToExcelDate()`](https://janmarvin.github.io/openxlsx2/dev/reference/convertToExcelDate.md)
  is defunct and will be removed in a future version of the package. Use
  [`convert_to_excel_date()`](https://janmarvin.github.io/openxlsx2/dev/reference/convert_to_excel_date.md).
  ([1064](https://github.com/JanMarvin/openxlsx2/pull/1064),
  [@olivroy](https://github.com/olivroy)).

### New features

- [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  is now able to handle various columns.
  [1019](https://github.com/JanMarvin/openxlsx2/pull/1019)

- [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  now has a `check_names` argument.
  [1050](https://github.com/JanMarvin/openxlsx2/pull/1050)

- The set of conditional formatting icon sets now includes x14 icons.
  This commit also fixed adding conditional formatting to worksheets
  with pivot tables.
  [1053](https://github.com/JanMarvin/openxlsx2/pull/1053)

### Fixes

- Many improvements in the `xlsb` parser. This includes changes to the
  logic of the formula parser, rich text strings are now handled, data
  validation, table formulas and various corrections all over the place.
  It is still lacking various features and this wont change in the
  foreseeable future, but the parser is now in better shape than ever.
  [1037](https://github.com/JanMarvin/openxlsx2/pull/1037),
  [1040](https://github.com/JanMarvin/openxlsx2/pull/1040),
  [1042](https://github.com/JanMarvin/openxlsx2/pull/1042),
  [1044](https://github.com/JanMarvin/openxlsx2/pull/1044),
  [1049](https://github.com/JanMarvin/openxlsx2/pull/1049),
  [1054](https://github.com/JanMarvin/openxlsx2/pull/1054)

- [`write_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_xlsx.md)
  now uses `sheet`. Previously it required the undocumented
  `sheet_name`. [1057](https://github.com/JanMarvin/openxlsx2/pull/1057)

- Fixed a bug were we obfuscated valid html in worksheets with vml
  buttons. These files previously did not load.
  [1062](https://github.com/JanMarvin/openxlsx2/pull/1062)

- Fixed slow writing of non consecutive number formats introduced in the
  previous release.
  [1067](https://github.com/JanMarvin/openxlsx2/pull/1067),
  [1068](https://github.com/JanMarvin/openxlsx2/pull/1068)

------------------------------------------------------------------------

## openxlsx2 1.7

CRAN release: 2024-06-02

### New features

- Add function to remove conditional formatting from worksheet
  [`wb_remove_conditional_formatting()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_conditional_formatting.md)
  [1011](https://github.com/JanMarvin/openxlsx2/pull/1011)

- Silence a warning triggered by a folder called `"[trash]"`.
  [1012](https://github.com/JanMarvin/openxlsx2/pull/1012)

- Initial support for pivot table timelines.
  [1016](https://github.com/JanMarvin/openxlsx2/pull/1016)

- Add
  [`wb_add_timeline()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_slicer.md)
  and extend
  [`wb_add_slicer()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_slicer.md).
  [1017](https://github.com/JanMarvin/openxlsx2/pull/1017)

### Fixes

- Fixed an issue with non consecutive dims, where columns or rows were
  silently dropped.
  [1015](https://github.com/JanMarvin/openxlsx2/pull/1015)

- Fixes to
  [`wb_clone_worksheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clone_worksheet.md)
  cloning drawings and images should be restored.
  [1016](https://github.com/JanMarvin/openxlsx2/pull/1016)

- Fixed an issue where non consecutive columns with special types would
  overlap. If columns A and C were dates, column B would be formatted as
  date too. [1026](https://github.com/JanMarvin/openxlsx2/pull/1026)

------------------------------------------------------------------------

## openxlsx2 1.6

CRAN release: 2024-05-01

### New features

- Helper to read sensitivity labels from files and apply them to
  workbooks. [983](https://github.com/JanMarvin/openxlsx2/pull/983)

- It is now possible to pass non consecutive dims like `"A1:B1,C2:D2"`
  to various style helpers like
  [`wb_add_fill()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_fill.md).
  In addition it is now possible to write a data set into a predefined
  dims region using `enforce = TRUE`. This handles either `","` or `";"`
  as cell separator.
  [993](https://github.com/JanMarvin/openxlsx2/pull/993)

``` r

# force a dataset into a specific cell dimension
wb <- wb_workbook()$add_worksheet()
wb$add_data(dims = "I2:J2;A1:B2;G5:H6", x = matrix(1:8, 4, 2), enforce = TRUE)
```

### Fixes

- Allow writing data frames with zero rows.
  [987](https://github.com/JanMarvin/openxlsx2/pull/987)

- [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  has been improved and is safer on 0-length inputs. In particular, it
  will error for a case where a `cols` doesn’t exist in `x`
  ([990](https://github.com/JanMarvin/openxlsx2/pull/990),
  [@olivroy](https://github.com/olivroy)).

``` r

# Previously created a wrong dims
wb_dims(x = mtcars, cols = "non-existent-col")
# Now errors
```

- [`wb_set_col_widths()`](https://janmarvin.github.io/openxlsx2/dev/reference/col_widths-wb.md)
  is more strict about its arguments. If you provide `cols`, `widths`,
  or `hidden` don’t have appropriate length, it will throw a warning.
  This may change to an error in the future, so it is recommended to use
  appropriate values.
  ([991](https://github.com/JanMarvin/openxlsx2/pull/991),
  [@olivroy](https://github.com/olivroy)).

------------------------------------------------------------------------

## openxlsx2 1.5

CRAN release: 2024-03-26

(This was updated post release.)

### New features

- It’s now possible to pass array formula vectors to
  [`wb_add_formula()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_formula.md).
  [958](https://github.com/JanMarvin/openxlsx2/pull/958)

- [`wb_add_data_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data_table.md)
  gained a new `total_row` argument. This allows to add a total row to
  spreadsheets including text and spreadsheet formulas.
  [959](https://github.com/JanMarvin/openxlsx2/pull/959)

- [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  now accepts `from_dims` to specify a starting cell
  [960](https://github.com/JanMarvin/openxlsx2/pull/960).

- You can now set `options(openxlsx2.na.strings)` to a value to have a
  default value for `na.strings` in
  [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md),
  [`wb_add_data_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data_table.md),
  and
  [`write_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_xlsx.md)
  [968](https://github.com/JanMarvin/openxlsx2/pull/968).

- The direction vectors are written is now controlled via `dims`.
  Previously it was required to transpose a vector to write it
  horizontally: `wb_add_data(x = t(letters), col_names = FALSE)`. Now
  the direction is defined by `dims`. The default is still to write
  vectors vertically, but for a horizontal vector it is possible to
  write `wb_add_data(x = letters, dims = "A1:Z1")`. This change impacts
  vectors, hyperlinks and formulas and basically everything that is not
  a two dimensional `x` object.

``` r

# before (workaround needed)
wb$add_data(dims = wb_dims(rows = 1, cols = 1:3), x = t(c(4, 5, 8)), col_names = FALSE)
# now (listens to dims)
wb$add_data(dims = wb_dims(rows = 1, cols = 1:3), x = c(4, 5, 8))
```

### Fixes

- Export
  [`wb_add_ignore_error()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_ignore_error.md).
  [955](https://github.com/JanMarvin/openxlsx2/pull/955)

------------------------------------------------------------------------

## openxlsx2 1.4

CRAN release: 2024-02-15

### New features

- Experimental support for calculation of pivot table fields.
  [892](https://github.com/JanMarvin/openxlsx2/pull/892)

- Improve sparkline creation with new options and support snake case
  arguments. [920](https://github.com/JanMarvin/openxlsx2/pull/920)

- Experimental support to get and set base colors.
  [938](https://github.com/JanMarvin/openxlsx2/pull/938)

### Fixes

- Character strings with XML content were not written correctly:
  `a <br/> b` was converted to something neither we nor spreadsheet
  software was able to decipher.
  [895](https://github.com/JanMarvin/openxlsx2/pull/895)

- Restore `first_active_row`/`first_active_col` and
  `first_col`/`first_row` functionality in
  [`write_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_xlsx.md).
  [903](https://github.com/JanMarvin/openxlsx2/pull/903)

- Further attempts to fix pivot table sorting.
  [912](https://github.com/JanMarvin/openxlsx2/pull/912) In addition
  improve handling of non distinct names in
  [`wb_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_data.md)
  and add
  [`create_pivottablestyle()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_tablestyle.md).
  [914](https://github.com/JanMarvin/openxlsx2/pull/914)

- Document adding background color and images to comments and fix adding
  more than two images as background.
  [919](https://github.com/JanMarvin/openxlsx2/pull/919)

- Improvements to
  [`wb_set_base_font()`](https://janmarvin.github.io/openxlsx2/dev/reference/base_font-wb.md).
  This modifies the workbook theme now, including panose values.
  [935](https://github.com/JanMarvin/openxlsx2/pull/935)

- Hyperlinks now use the color of the theme and the base size.
  [937](https://github.com/JanMarvin/openxlsx2/pull/937)

- [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md)
  and
  [`wb_add_data_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data_table.md)
  yield better error messages if attempting to add data to an empty
  workbook ([942](https://github.com/JanMarvin/openxlsx2/pull/942),
  [@olivroy](https://github.com/olivroy)).

### Breaking changes

- Updating to themes. This includes updates to the default style
  `'Office Theme'`
  [899](https://github.com/JanMarvin/openxlsx2/pull/899)
  - This includes switching to the new default font `'Aptos Narrow'`
  - A new style `'Office 2013 - 2022 Theme'` was added

  Users that want to remain on the old style should use
  `wb_workbook(theme = 'Office 2013 - 2022 Theme')` or
  `wb_set_base_font(font_name = "Calibri")`.

### Maintenance

- Code simplifications
  ([924](https://github.com/JanMarvin/openxlsx2/pull/924),
  [@olivroy](https://github.com/olivroy)), partial matching
  ([923](https://github.com/JanMarvin/openxlsx2/pull/923),
  [@olivroy](https://github.com/olivroy))

- Updates to test files and findings by various linters
  ([922](https://github.com/JanMarvin/openxlsx2/pull/922),
  [@olivroy](https://github.com/olivroy))

- Improve [wbWorkbook
  documentation](https://janmarvin.github.io/openxlsx2/reference/wbWorkbook.html)
  to help disambiguate the chaining and piping methods
  ([936](https://github.com/JanMarvin/openxlsx2/pull/936),
  [@olivroy](https://github.com/olivroy) and
  [928](https://github.com/JanMarvin/openxlsx2/pull/928)).

------------------------------------------------------------------------

## openxlsx2 1.3

CRAN release: 2024-01-12

### Documentation improvement

- Further tweaks to documentation and vignettes to make them more
  consistent.
  - [`wb_add_pivot_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_pivot_table.md)
    /
    [`wb_add_slicer()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_slicer.md)
  - [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md):
    `calc_chain` is no longer visible and the previous text that might
    have been misleading in regards of its use, has been replaced by a
    more detailed description of what are the consequences of keeping
    the calculation chain

### New features

- Allow further modifications of comments. The background can now be
  filled with a color or an image.
  [870](https://github.com/JanMarvin/openxlsx2/pull/870)

- Added
  [`wb_set_cell_style_across()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_cell_style.md)
  to apply a cell style to selected columns and rows. This allows
  unlocking cells to make use column and row properties of
  [`wb_protect_worksheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_protect_worksheet.md)
  which require additional cell styles (see issue 871 for a more
  detailed explanation).
  [`wb_set_cell_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_cell_style.md)
  now accepts a cell dimension in the `style` argument.
  [873](https://github.com/JanMarvin/openxlsx2/pull/873)

### Fixes

- [`wb_add_ignore_error()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_ignore_error.md)
  now returns a `wbWorkbook`.
  [865](https://github.com/JanMarvin/openxlsx2/pull/865)

- Deactivate the `is_hyperlink` check for non-dataframe objects in
  [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md).
  Internally, [`vapply()`](https://rdrr.io/r/base/lapply.html) is
  applied to the input object, which is applied column-wise for a data
  frame and cell-wise for a matrix. This speeds up the writing of larger
  matrices considerably.
  [876](https://github.com/JanMarvin/openxlsx2/pull/876)

- Column style `currency` is now correctly applied to numeric vectors.
  Previously it was not handled. This applies the built in spreadsheet
  style for currency presumably linked to the spreadsheet software
  locale. [879](https://github.com/JanMarvin/openxlsx2/pull/879)

- `wb_to_df(col_names = FALSE)` no longer drops column names from
  logical vectors. Previously, column names were replaced by `NA`. Now
  the column name is returned as a cell value in a character column.
  [884](https://github.com/JanMarvin/openxlsx2/pull/884)

------------------------------------------------------------------------

## openxlsx2 1.2

CRAN release: 2023-11-29

### New features

- Add new params to
  [`wb_add_pivot_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_pivot_table.md).
  It is now possible to set the `show_data_as` value and set a tabular
  table design. [833](https://github.com/JanMarvin/openxlsx2/pull/833)

### Fixes

- Previously formulas written as data frames were not xml escaped.
  [834](https://github.com/JanMarvin/openxlsx2/pull/834)

- Improve drawing relationship id selection that could cause issues with
  unordered relationship ids in loaded workbooks.
  [838](https://github.com/JanMarvin/openxlsx2/pull/838)

- Improve copying cells in transpose mode and with hyperlinks.
  [850](https://github.com/JanMarvin/openxlsx2/pull/850)

- Options `openxlsx2.maxWidth` and `openxlsx2.minWidth` are now
  respected as documented when setting column widths with
  [`wb_set_col_widths()`](https://janmarvin.github.io/openxlsx2/dev/reference/col_widths-wb.md).
  [847](https://github.com/JanMarvin/openxlsx2/issues/847)

------------------------------------------------------------------------

## openxlsx2 1.1

CRAN release: 2023-10-23

### New features

- Basic support for cloning worksheets across workbooks was added in
  [`wb_clone_worksheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clone_worksheet.md).
  This should work with tabular and formula data, images and charts.
  Support for more complex worksheets is known pending.
  [622](https://github.com/JanMarvin/openxlsx2/pull/622)

- Enable loading workbooks without sheets with `wb_load(sheet = NULL)`.
  This is helpful if the sheets contain a lot of data and only some
  general workbook data is of interest.
  [810](https://github.com/JanMarvin/openxlsx2/pull/810)

- It is no longer needed to manually create columns for
  [`wb_group_cols()`](https://janmarvin.github.io/openxlsx2/dev/reference/grouping-wb.md).
  [781](https://github.com/JanMarvin/openxlsx2/pull/781)

- It is now possible to sort pivot tables created by
  [`wb_add_pivot_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_pivot_table.md).
  [795](https://github.com/JanMarvin/openxlsx2/pull/795)

- Basic support for the `xlsb` file format. We parse the binary file
  format into pseudo-openxml files that we can import. Therefore, after
  importing, it is possible to interact with the file as if it had been
  provided as `xlsx` in the first place. This is of course slower than
  reading directly from the binary file. Our implementation is also
  still missing some features: some array formulas are still broken,
  conditional formatting and data validation are not implemented, nor
  are pivot tables and slicers.
  [688](https://github.com/JanMarvin/openxlsx2/pull/688)

  - Please note that `openxlsx2` is not a security tool and the `xlsb`
    parser was written with the intention of reading valid `xlsb` files
    on little endian systems.
  - Please do not raise issues about `xlsb` in terms of speed or
    completeness of features of the openxml standard. If you have access
    to other file conversion tools, such as spreadsheet software, they
    may provide a better solution for your needs.
  - Writing `xlsb` files is outside the scope of this project.

- New set of function
  [`wb_get_properties()`](https://janmarvin.github.io/openxlsx2/dev/reference/properties-wb.md)/[`wb_set_properties()`](https://janmarvin.github.io/openxlsx2/dev/reference/properties-wb.md)
  to view and modify workbook properties.
  [782](https://github.com/JanMarvin/openxlsx2/pull/782) This was
  subsequently improved to handle more workbook properties like
  `company` and `manager`.
  ([799](https://github.com/JanMarvin/openxlsx2/pull/799),
  [@olivroy](https://github.com/olivroy))

- Basic (experimental) support to add slicers to pivot tables created by
  `openxlsx2`. [822](https://github.com/JanMarvin/openxlsx2/pull/822)

### Fixes

- Removing the worksheet that is the active tab does no longer result in
  warnings in spreadsheet software.
  [792](https://github.com/JanMarvin/openxlsx2/pull/792)

- `update_table()` works now without if the table has no `autofilter`.
  [802](https://github.com/JanMarvin/openxlsx2/pull/802)

------------------------------------------------------------------------

## openxlsx2 1.0

CRAN release: 2023-08-25

### Breaking changes

- `wb_get_worksheet()`, `wb_ws()`, `wb_get_sheet_name()` are no longer
  exported. [735](https://github.com/JanMarvin/openxlsx2/pull/735) They
  never worked as expected.
  - Use
    [`wb_get_sheet_names()`](https://janmarvin.github.io/openxlsx2/dev/reference/sheet_names-wb.md),
    [`wb_get_active_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/active_sheet-wb.md),
    [`wb_get_selected()`](https://janmarvin.github.io/openxlsx2/dev/reference/active_sheet-wb.md)
    instead.
- `wbChartSheet` is now internal
  ([760](https://github.com/JanMarvin/openxlsx2/pull/760),
  [@olivroy](https://github.com/olivroy))

### Deprecated functions

These functions are no longer recommended. A
[guide](https://janmarvin.github.io/openxlsx2/dev/reference/openxlsx2-deprecated.html)
was created to help users They will continue to work for some time, but
changing to newer functions is recommended.

- [`delete_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/delete_data.md)
  is deprecated in favor of
  [`wb_remove_tables()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_remove_tables.md)
  or
  [`wb_clean_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clean_sheet.md)
- [`create_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_comment.md)
  is deprecated in favor of
  [`wb_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_comment.md).
  Note that while
  [`wb_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_comment.md)
  has some new defaults, the behavior of
  [`create_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_comment.md)
  has not changed.
  ([758](https://github.com/JanMarvin/openxlsx2/pull/758),
  [@olivroy](https://github.com/olivroy))

### New features

- [`wb_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_comment.md)
  is a new helper function to help create `wbComment` objects It is very
  similar to
  [`create_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_comment.md),
  with the following differences:

  - `author` looks at `options("openxlsx2.creator")`;
    ([`create_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_comment.md)
    only used `sys.getenv("USERNAME")` / `Sys.getenv("USER")`)
  - `visible` defaults to `FALSE` to account for modern spreadsheet
    software behavior.
    ([`create_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_comment.md),
    it is `TRUE`).
  - `width` and `height` must now be of length 1. (In
    [`create_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_comment.md),
    the first element is taken, other are ignored.)

- [`wb_get_sheet_names()`](https://janmarvin.github.io/openxlsx2/dev/reference/sheet_names-wb.md)
  gains a `escape` argument to allow special XML characters to be
  escaped. [252](https://github.com/JanMarvin/openxlsx2/issues/252)

- [`wb_color()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_color.md)
  now accepts hex colors with leading sharp (e.g. “#FFFFFF”)
  [728](https://github.com/JanMarvin/openxlsx2/pull/728).

- [`wb_merge_cells()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_merge_cells.md)
  gains a `solve` argument. This allows to solve cell intersecting
  regions. [733](https://github.com/JanMarvin/openxlsx2/pull/733)

- `wb_add_comment(comment = "x")` no longer errors when a comment as a
  character vector no longer fails
  ([758](https://github.com/JanMarvin/openxlsx2/pull/758),
  [@olivroy](https://github.com/olivroy))

### Documentation improvement

- Tweaks to documentation and vignettes to make them more consistent.

### Fixes

- [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  now handles `date1904` detection. Previous results from this somewhat
  rare file type were using the default timezone origin of 1900-01-01.
  [737](https://github.com/JanMarvin/openxlsx2/pull/737)
- [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md)
  handles more cases.
  - With workbooks with threaded comments
    [731](https://github.com/JanMarvin/openxlsx2/issues/731)
  - With workbooks with embeddings other than docx
    [732](https://github.com/JanMarvin/openxlsx2/pulls/732)
  - with workbooks with long hyperlinks
    [753](https://github.com/JanMarvin/openxlsx2/issues/753)
- [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md)
  adds the `path` to the `wbWorkbook` object.
  [741](https://github.com/JanMarvin/openxlsx2/issues/741)
- [`wb_set_header_footer()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_set_header_footer.md)
  now works with special characters
  [747](https://github.com/JanMarvin/openxlsx2/issues/747)

### Internal changes

- [`wb_get_active_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/active_sheet-wb.md),
  [`wb_set_active_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/active_sheet-wb.md),
  [`wb_get_selected()`](https://janmarvin.github.io/openxlsx2/dev/reference/active_sheet-wb.md)
  and
  [`wb_set_selected()`](https://janmarvin.github.io/openxlsx2/dev/reference/active_sheet-wb.md),
  [`wb_get_named_regions()`](https://janmarvin.github.io/openxlsx2/dev/reference/named_region-wb.md)
  are now wrapper functions.
  [735](https://github.com/JanMarvin/openxlsx2/pull/735)

------------------------------------------------------------------------

## openxlsx2 0.8

CRAN release: 2023-08-07

### API Change

- Function arguments are now defaulting to `snake_case`. For the time
  being, both arguments are accepted and `camelCase` will be switched to
  `snake_case` under the hood. Some examples are currently still
  displaying `camelCase` and maybe some `camelCase` function slipped
  through. [678](https://github.com/JanMarvin/openxlsx2/pull/678)

- [`write_formula()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_formula.md),
  [`write_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_data.md),
  [`write_datatable()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_datatable.md),
  [`write_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/comment_internal.md)
  are no longer recommended,

  - Use
    [`wb_add_formula()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_formula.md),
    [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md),
    [`wb_add_data_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data_table.md),
    [`wb_add_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_comment.md)
    instead.

### Breaking changes

- Order of arguments in
  [`wb_add_named_region()`](https://janmarvin.github.io/openxlsx2/dev/reference/named_region-wb.md)
  changed, because previously overlooked `dims` argument was added.

- In various functions the order of `dims` was changed, to highlight
  it’s importance

- Cleanups

  - remove deprecated functions

  - remove deprecated arguments

    - `xy` argument
    - arguments `col`, `row`, `cols`, `rows`. `start_col`, `start_row`
      and `gridExpand` were deprecated in favor of `dims`. Row and
      column vectors can be converted to `dims` using
      [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md).
    - `xlsx_file` in favor of `file` in
      [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)

  - deprecating function

    - [`convertToExcelDate()`](https://janmarvin.github.io/openxlsx2/dev/reference/convertToExcelDate.md)
      for
      [`convert_to_excel_date()`](https://janmarvin.github.io/openxlsx2/dev/reference/convert_to_excel_date.md)
    - [`wb_grid_lines()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_set_grid_lines.md)
      for
      [`wb_set_grid_lines()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_set_grid_lines.md)

  - make `get_cell_refs()`, `get_date_origin()`, `guess_col_type()`, and
    `write_file()`,
    [`dataframe_to_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/dataframe_to_dims.md),
    [`dims_to_dataframe()`](https://janmarvin.github.io/openxlsx2/dev/reference/dims_to_dataframe.md),
    `wb_get_sheet_name()` internal functions

  - make classes `styles_mgr()`, `wbSheetData`, `wbWorksheet`,
    `wbComment`, `wbHyperlink` internal

### New features

- [`wb_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_dims.md)
  was added as a more convenient replacement for
  [`rowcol_to_dims()`](https://janmarvin.github.io/openxlsx2/dev/reference/dims_helper.md).([691](https://github.com/JanMarvin/openxlsx2/pull/691)
  and [702](https://github.com/JanMarvin/openxlsx2/pull/702),
  [@olivroy](https://github.com/olivroy)) The new function can take
  either numeric (for rows or columns) or character (column) vectors, in
  addition it is able to create dimensions for R objects that are
  coercible to data frame. This allows the following variants:
  - `wb_dims(1:5, letters)`
  - `wb_dims(1:5, 1:26)`
  - `wb_dims(x = matrix(1, 5, 26))`
  - `wb_dims(x = mtcars, from_col = "C", from_row = 2, row_names = TRUE)`
- Handling of thread comments is now possible via
  [`wb_add_thread()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_thread.md).
  This includes options to reply and resolve comments.

### Fixes

- Improve `show_formula`. Previously it was called to early in the
  function and skipped a few cases.
  [715](https://github.com/JanMarvin/openxlsx2/pull/715)

### Refactoring

- Cleanup / revisit documentation and vignettes
  ([682](https://github.com/JanMarvin/openxlsx2/pull/682),
  [@olivroy](https://github.com/olivroy))

- The [function index](https://janmarvin.github.io/openxlsx2/reference/)
  has been improved.
  ([717](https://github.com/JanMarvin/openxlsx2/pull/717),
  [@olivroy](https://github.com/olivroy))

------------------------------------------------------------------------

## openxlsx2 0.7.1

CRAN release: 2023-06-30

### New features

- It is now possible to apply a specific theme to a workbook.
  [630](https://github.com/JanMarvin/openxlsx2/pull/630)

- Removed a few of the former example files and updated the code to use
  a new default example. This changes internal testing to only run
  locally if online and external files are required. This reduces the
  package footprint a little, because 1MB of xlsx files are now
  excluded. [632](https://github.com/JanMarvin/openxlsx2/pull/632)

- The handling of
  [`fmt_txt()`](https://janmarvin.github.io/openxlsx2/dev/reference/fmt_txt.md)
  objects has been improved. It now creates objects of class `fmt_txt`
  with their own [`print()`](https://rdrr.io/r/base/print.html), `+`,
  and [`as.character()`](https://rdrr.io/r/base/character.html) methods.
  Such objects can now also be used as `text` in
  [`create_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_comment.md).
  [636](https://github.com/JanMarvin/openxlsx2/pull/636)

- Improve support for inputs with `labels` attribute. If e.g. a `factor`
  label is numeric, we now try to write the label as number. This should
  impact the way other partially labeled variables are written.
  [639](https://github.com/JanMarvin/openxlsx2/pull/639)

- Added new wrapper function
  [`wb_add_named_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_named_style.md)
  this supports pre-defined theme aware cell styles like `Title` or
  `Note`. In addition loading of cell styles was improved and additional
  custom cell styles should be available as well.
  [628](https://github.com/JanMarvin/openxlsx2/pull/628)

- Provide additional options to write special characters in non-unicode
  environments. [641](https://github.com/JanMarvin/openxlsx2/pull/641)

- Add
  [`wb_add_dxfs_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_dxfs_style.md)
  as single line wrapper to create dxf styles used in conditional
  formatting and custom table styles.
  [665](https://github.com/JanMarvin/openxlsx2/pull/665)

### Fixes

- On load `app.xml` is now assigned to `wb$app`. Previously it was
  loaded but not assigned.
  [629](https://github.com/JanMarvin/openxlsx2/pull/629)

- Previously if
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  was used with argument `cols`, columns that were missing were created
  at the end of the output frame. Now columns are returned ordered.
  [631](https://github.com/JanMarvin/openxlsx2/pull/631)

- Fix a bug in
  [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md)
  that was modifying the cell range of conditional formatting.
  [647](https://github.com/JanMarvin/openxlsx2/pull/647)

### Breaking changes

- Order of arguments in
  [`wb_add_conditional_formatting()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_conditional_formatting.md)
  changed, because previously overlooked `dims` argument was added.
  [642](https://github.com/JanMarvin/openxlsx2/pull/642)

- New argument `gradientFill` was added to
  [`create_dxfs_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_dxfs_style.md).
  [651](https://github.com/JanMarvin/openxlsx2/pull/651)

- Special characters are now escaped in conditional formatting. Hence,
  previously manually escaped conditional formatting needs updates.
  [666](https://github.com/JanMarvin/openxlsx2/pull/666)

------------------------------------------------------------------------

## openxlsx2 0.7

CRAN release: 2023-05-26

### New features

- The `dims` argument of
  [`wb_add_formula()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_formula.md)
  can be used to create a array references. A new `cm` argument was
  added which might be useful, if formulas previously created addition
  `@` in spreadsheet software. Examples how to use formulas were added
  to a new vignette.
  [593](https://github.com/JanMarvin/openxlsx2/pull/593)

- Allow using custom data table styles. This fixes a few minor style
  inconsistencies.
  [594](https://github.com/JanMarvin/openxlsx2/pull/594)

- Allow reading and writing `hms` columns.
  [601](https://github.com/JanMarvin/openxlsx2/pull/601)

- Import `tableStyles` with
  [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md)
  and improve `dxf` style creation.
  [603](https://github.com/JanMarvin/openxlsx2/pull/603)

- Add
  [`fmt_txt()`](https://janmarvin.github.io/openxlsx2/dev/reference/fmt_txt.md)
  to style character strings.
  [607](https://github.com/JanMarvin/openxlsx2/pull/607)

- Add new wrapper to ignore worksheet errors
  [`wb_add_ignore_error()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_ignore_error.md).
  [617](https://github.com/JanMarvin/openxlsx2/pull/617)

- Add new wrapper to update table references
  [`wb_update_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_update_table.md).
  [606](https://github.com/JanMarvin/openxlsx2/pull/606)

### Fixes

- Improve handling of non standard `OutDec` options.
  [611](https://github.com/JanMarvin/openxlsx2/pull/611)

- `openxlsx2` now does a better job of trying to return `character`
  values from classes that are foreign to it. This has been going on for
  quite some time, although previously we had a bug that treated such
  classes as `numeric`, resulting in corrupted xlsx files.
  [615](https://github.com/JanMarvin/openxlsx2/pull/615)

- We now return a few additional xml arguments from worksheets.
  [617](https://github.com/JanMarvin/openxlsx2/pull/617)

------------------------------------------------------------------------

## openxlsx2 0.6.1

CRAN release: 2023-04-21

### New features

- Improve
  [`col2int()`](https://janmarvin.github.io/openxlsx2/dev/reference/col2int.md)
  to accept column ranges like `col2int("A:Z")`. This should allow using
  column ranges in various places like
  `wb_merge_cells(cols = "B:D", ...)` or `wb_read(cols = c("A","C:D"))`.
  [575](https://github.com/JanMarvin/openxlsx2/pull/575)

- Add `dims` argument to
  [`wb_add_image()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_image.md)
  and
  [`wb_add_plot()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_plot.md).
  This can be used to place images starting at a cell or span a cell
  range. This deprecates `xy` in
  [`wb_add_plot()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_plot.md).
  This adds colOffset and rowOffset to
  [`wb_add_drawing()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_drawing.md)
  and
  [`wb_add_mschart()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_mschart.md)
  and
  [`wb_add_chart_xml()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_chart_xml.md).
  [578](https://github.com/JanMarvin/openxlsx2/pull/578)

- Add `skipHiddenCols` and `skipHiddenRows` to
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md).
  In this way, hidden columns and rows are ignored, assuming that the
  person who has hidden them assumes that they are not important.
  [579](https://github.com/JanMarvin/openxlsx2/pull/579)

- When writing `tibble` use `to.data.frame()` just like in the
  `data.table` case.
  [582](https://github.com/JanMarvin/openxlsx2/pull/582)

- Add cleanup internal comment code in
  [`write_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/comment_internal.md).
  This should not impact the workbook wrapper code in
  [`wb_add_comment()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_comment.md).
  [586](https://github.com/JanMarvin/openxlsx2/pull/586)

- Added chain functions for
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  and
  [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md).
  [587](https://github.com/JanMarvin/openxlsx2/pull/587)

------------------------------------------------------------------------

## openxlsx2 0.6

CRAN release: 2023-04-02

### New features

- Styles arguments now accept logical and numeric arguments where
  applicable. [558](https://github.com/JanMarvin/openxlsx2/pull/558)

- Adding `dims` argument to
  [`wb_clean_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clean_sheet.md).
  This allows to clean only a selected range.
  [563](https://github.com/JanMarvin/openxlsx2/pull/563)

### Fixes

- `na.strings = NULL` is no longer ignored in
  [`write_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_xlsx.md)
  [552](https://github.com/JanMarvin/openxlsx2/issues/552)

- Explicit type conversion to date and datetime is finally available.
  [551](https://github.com/JanMarvin/openxlsx2/pull/551)

### Breaking changes

- `skipEmptyCols` and `skipEmptyRows` behavior in
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  related functions was switched to include empty columns that have a
  name. Previously we would exclude columns if they were empty, even if
  they had a name.
  [555](https://github.com/JanMarvin/openxlsx2/pull/555)

- Cleanups in [548](https://github.com/JanMarvin/openxlsx2/pull/548)

  - remove deprecated functions
    - `cloneSheetStyle()`
    - `get_cell_style()`
    - `set_cell_style()`
    - `wb_conditional_formatting()`
  - remove deprecated arguments
    - `xy` argument for `write_data_table()` interacting functions
    - `file` from
      [`xl_open()`](https://janmarvin.github.io/openxlsx2/dev/reference/xl_open.md)
    - `definedName` from
      [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
      interacting functions
  - deprecating function
    - `get_named_regions()` for
      [`wb_get_named_regions()`](https://janmarvin.github.io/openxlsx2/dev/reference/named_region-wb.md)

------------------------------------------------------------------------

## openxlsx2 0.5.1

CRAN release: 2023-02-26

### New features

- Allow hierarchical grouping. `wb_group_cols`/`wb_group_rows` now
  accept nested lists as grouping variable.
  [537](https://github.com/JanMarvin/openxlsx2/pull/537)

- It is now possible to add form control types `Checkbox`, `Radio` and
  `Drop` to a workbook using
  [`wb_add_form_control()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_form_control.md).
  [533](https://github.com/JanMarvin/openxlsx2/pull/533)

- Improve `wb_to_df(fillMergedCells = TRUE)` to work better with
  dimensions. It is now possible to fill cells where the merged cells
  intersect with the selected dimensions.
  [541](https://github.com/JanMarvin/openxlsx2/pull/541)

- Speedup cell initialization. This is used in wb_style functions like
  [`wb_add_numfmt()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_numfmt.md).
  The previous loop was replaced with a faster implementation.
  [545](https://github.com/JanMarvin/openxlsx2/pull/545)

- Improve date detection in
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md).
  This improves date and posix detection with custom date formats.
  [547](https://github.com/JanMarvin/openxlsx2/pull/547)

- [`na_strings()`](https://janmarvin.github.io/openxlsx2/dev/reference/waivers.md)
  is now used as the explicit default value for `na.strings` parameters
  in exported workbook functions.
  [473](https://github.com/JanMarvin/openxlsx2/issues/473)

- waiver functions (i.e., `next_worksheet()`, `current_worksheet()`, and
  [`na_strings()`](https://janmarvin.github.io/openxlsx2/dev/reference/waivers.md))
  are now exports
  [474](https://github.com/JanMarvin/openxlsx2/issues/474)

### Fixes

- Fixed a bug when loading input with multiple sheets where not every
  sheet contains a drawing/comment. Previously we assumed that every
  sheet had a comment and ordered them incorrectly. This caused
  confusion in spreadsheet software.
  [536](https://github.com/JanMarvin/openxlsx2/pull/536)

- Fixed a bug with files containing 10 or more external references. In
  this case we did not load the references in numeric order and instead
  as “1.xml”, “10.xml”, …, “2.xml”, … This jumbled up the external
  references. [538](https://github.com/JanMarvin/openxlsx2/pull/538)

------------------------------------------------------------------------

## openxlsx2 0.5

CRAN release: 2023-01-29

### New features

- Improve column and row grouping. It is now possible to group by list,
  so that you can create various levels of groupings.
  [486](https://github.com/JanMarvin/openxlsx2/pull/486)

- `writeData()` calls `force(x)` to evaluate the object before options
  are set ([\#264](https://github.com/ycphs/openxlsx/issues/264))

- `tabColor` in
  [`wb_add_worksheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_worksheet.md)
  now allows passing
  [`wb_color()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_color.md).
  [500](https://github.com/JanMarvin/openxlsx2/pull/500)

- Add
  [`wb_copy_cells()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_copy_cells.md)
  a wrapper that allows copying cell ranges in a workbook as direct
  copy, as reference or as value.
  [515](https://github.com/JanMarvin/openxlsx2/pull/515)

- Experimental option: `openxlsx2.string_nums` to write string numerics
  differently. A string numeric is a numeric in a string like:
  `as.character(1.5)`. The option can be

  - 0 = the current default. Writes string numeric as string (the
    incorrect way according to spreadsheet software)
  - 1 = writes string numeric as numeric with a character flag (the
    correct way according to spreadsheet software)
  - 2 = convert all string numeric to numeric when writing

  This is experimental, because the impact is somewhat unknown. It might
  trigger unintended side effects. Feedback is requested.

- Enable writing strings as `sharedStrings` with argument
  `inline_strings = FALSE`. This creates a `sharedStrings` table in
  openxml that allows to reuse strings in the workbook efficiently and
  can reduce the file size if a workbook has many cells that are
  duplicates. [499](https://github.com/JanMarvin/openxlsx2/pull/499)

- Initial implementation of
  [`wb_add_pivot_table()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_pivot_table.md).
  This allows adding native pivot tables to `openxlsx2` workbooks. The
  pivot table area will remain empty until the sheet is opened in
  spreadsheet software and evaluated successfully. This feature is newly
  developed and can cause unexpected side effects. Be aware that using
  it might currently break workbooks.

### Fixes

- Reading of files with frozen panes and more than one section node was
  restored. [495](https://github.com/JanMarvin/openxlsx2/pull/495)

- Fixed a copy and paste mistake in `add_border()` which used left
  borders for right borders.
  [496](https://github.com/JanMarvin/openxlsx2/pull/496)

- Improve XML unescaping.
  [497](https://github.com/JanMarvin/openxlsx2/pull/497)

- Fix reading and saving workbooks with multiple slicers per sheet.
  [505](https://github.com/JanMarvin/openxlsx2/pull/505)

- Fix tab selection always selecting the first sheet since
  [\#303](https://github.com/JanMarvin/openxlsx2/issues/303).
  [506](https://github.com/JanMarvin/openxlsx2/pull/506)

### Breaking changes

- Do not export `write_data2()` anymore. This was used in development in
  the early stages of the package and should not be used directly
  anymore.

- Only documentation: `openxlsx2` defaults to American English ‘color’
  from now on. Though, we fully support the previous ‘colour’. Users
  will not have to adjust their code. Our documentation only lists
  `color`, but you can pass `colour` just the same way you used to.
  [501](https://github.com/JanMarvin/openxlsx2/pull/501)
  [502](https://github.com/JanMarvin/openxlsx2/pull/502)

------------------------------------------------------------------------

## openxlsx2 0.4.1

CRAN release: 2022-12-18

### New features

- Provide new argument `calc_chain` to
  [`wb_load()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_load.md).
  This is set to `FALSE` per default, to ignore the calculation chain if
  it is found. This change only reflects files imported from third party
  spreadsheet software and should not be visible to the user.
  [461](https://github.com/JanMarvin/openxlsx2/pull/461)

- Tweaks to
  [`wb_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_data.md).
  Dims is now optional and will select data similar to
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md),
  similar it allows passing down other
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  arguments. Though, it probably is a good idea not be to creative
  passing down arguments, not all will result in a usable `wb_data`
  object. [462](https://github.com/JanMarvin/openxlsx2/pull/462)

- Add `hidden` argument and change the default for `heights` to `NULL`
  in `set_row_heights()`. This allows changing the row height and/or
  hiding selected rows. This does not yet provide a way to hide rows per
  default. [475](https://github.com/JanMarvin/openxlsx2/pull/475)

- Add
  [`wb_add_chartsheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_chartsheet.md)
  for chart sheet support. Along with internal cleanup around chart
  sheet code. [466](https://github.com/JanMarvin/openxlsx2/pull/466)

### Fixes

- Fix
  [`wb_freeze_pane()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_freeze_pane.md).
  This changes the load logic a bit. Previously we put everything into
  `sheetViews` (the frozen pane is part of this). Though
  [`wb_freeze_pane()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_freeze_pane.md)
  assumes that `freezePane` is used. We now try to be smart and split
  sheetViews upon loading.
  [465](https://github.com/JanMarvin/openxlsx2/pull/465)

- Previously, adding mschart objects to sheets was only possible if (1)
  the worksheet already contained a drawing (if the workbook was loaded)
  or (2) to the last sheet of the workbook. This has now been fixed.
  Adding mschart objects to any worksheet in the workbook is now
  possible as intended.
  [458](https://github.com/JanMarvin/openxlsx2/pull/458)

- Really fix double xml escaping when saving.
  [467](https://github.com/JanMarvin/openxlsx2/pull/467)

- Improving the drawing logic. There are some workbooks with various
  drawings per sheet and previously there were combinations possible
  that were not reflecting this.
  [478](https://github.com/JanMarvin/openxlsx2/pull/478)

------------------------------------------------------------------------

## openxlsx2 0.4

CRAN release: 2022-12-05

### New features

- Provide `rvg` support via
  [`wb_add_drawing()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_drawing.md).
  This allows integrating `rvg` plots into xlsx files.
  [449](https://github.com/JanMarvin/openxlsx2/pull/449)

- Improve print options. Defaults to printing grid lines, if the
  worksheet contains grid lines.
  [440](https://github.com/JanMarvin/openxlsx2/pull/440)

- Support reading files with form control.
  [426](https://github.com/JanMarvin/openxlsx2/pull/426)

- Handle input files with chart extensions.
  [443](https://github.com/JanMarvin/openxlsx2/pull/443)

- Improve writing styles to workbook. Previously every cell was checked,
  this has been changed to check unique styles.
  [423](https://github.com/JanMarvin/openxlsx2/pull/423)

- Implement reading custom file properties.
  [418](https://github.com/JanMarvin/openxlsx2/pull/418)

- Improved `add_named_region()`. This function includes now various xml
  options. [386](https://github.com/JanMarvin/openxlsx2/pull/386)

- Add … as argument to
  [`read_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  and
  [`wb_read()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md).
  [381](https://github.com/JanMarvin/openxlsx2/pull/381)

- Allow reading files with xml namespace created by third party
  software. [405](https://github.com/JanMarvin/openxlsx2/pull/405)

### Fixes

- Update or remove calculation chain when overwriting formulas in a
  workbook. [438](https://github.com/JanMarvin/openxlsx2/pull/438)

- Fix double xml escaping when saving.
  [435](https://github.com/JanMarvin/openxlsx2/pull/435)

- Minor tweak for POSIXct dates and try to avoid the notorious
  29Feb1900. [424](https://github.com/JanMarvin/openxlsx2/pull/424)

- Implement reading `customXml` folder for input files with connection.
  [419](https://github.com/JanMarvin/openxlsx2/pull/419)

- Fixed saving files with `<sheetPr/>` tag. Previously this was wrapped
  in a second `sheetPr` node. This issue occurs with xlsm files only.
  [417](https://github.com/JanMarvin/openxlsx2/pull/417)

- Fixed a case where embedded files were assigned incorrectly in
  worksheet relationships. This caused corrupted output.
  [403](https://github.com/JanMarvin/openxlsx2/pull/403)

### Breaking changes

- Remove `merge_` functions for styles.
  [450](https://github.com/JanMarvin/openxlsx2/issues/450)

- Previously if a loaded workbook contained formulas pointing to cells
  modified by `openxlsx2`, these formulas were not updated, once the
  workbook was opened in spreadsheet software. This is now enforced,
  unless the option `openxlsx2.disableFullCalcOnLoad` is set. In this
  case we would respect the original calculation properties of the
  workbook.

- [`wb_save()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_save.md)
  no longer returns the `path` that the object was saved to, but instead
  the `wbWorkbook` object, invisibly. This is consistent with the
  behavior of others wrappers.
  [378](https://github.com/JanMarvin/openxlsx2/issues/378)

- Remove never used `all.equal.wbWorkbook()`. The idea was nice, but it
  never developed into something useful.

- Remove never used `wb_chart_sheet()` function.
  [399](https://github.com/JanMarvin/openxlsx2/pull/399)

### Internal changes

- Provide `set_sheetview()` in sheets. Can be used to provide a
  `wbWorkbook` function and wrapper in the future.
  [399](https://github.com/JanMarvin/openxlsx2/pull/399)

------------------------------------------------------------------------

## openxlsx2 0.3.1

CRAN release: 2022-10-31

### New features

- Functions adding data to a workbook now bring an `applyCellStyle`
  argument. If this is `TRUE` `openxlsx2` will apply a numeric style, if
  `FALSE` we will simply add the numeric value without additional
  styling and use the previous cell style.
  [365](https://github.com/JanMarvin/openxlsx2/pull/365)

- Reading from file or workbook with `showFormula` now returns all
  formulas found in the workbook. Previously only those with type `e` or
  `str` were returned. Now we will be able to see formulas like
  hyperlinks too.
  [352](https://github.com/JanMarvin/openxlsx2/issues/352)

### Internal changes

- Moved data validation list from x14 to data validation. This enables
  data validation lists without x14 extension [openxlsx
  386](https://github.com/ycphs/openxlsx/issues/386).
  [347](https://github.com/JanMarvin/openxlsx2/pull/347)

- Removed `build_cell_merges()` and replaced it with a plain R solution.
  [390](https://github.com/JanMarvin/openxlsx2/pull/390)

### Fixes

- Improvements to setting column widths. Previously values set by
  `set_col_widths()` were a little off. This has now been improved.
  There are still corner cases where the column width set with
  `openxlsx2` does not match those shown in spreadsheet software.
  Notable differences can be seen with floating point values (e.g.,
  `10L` works while `10.1` is slightly off) and with column width on
  Mac. [350](https://github.com/JanMarvin/openxlsx2/pull/350)

- Improve `rowNames` when writing data to worksheet. Previously the name
  for the rownames column defaulted to `1`. This has been changed. Now
  with data it defaults to an empty cell and with a data table it
  defaults to `_rowNames_`.
  [375](https://github.com/JanMarvin/openxlsx2/pull/375)

- Fix the workbook xml relationship file to not include a reference to
  shared strings per default. This solves
  [360](https://github.com/JanMarvin/openxlsx2/issues/360) for plain
  data files written from `openxlsx2`.
  [363](https://github.com/JanMarvin/openxlsx2/pull/363)

- Adding cell styles has been streamlined to increase consistency. This
  includes all style functions like
  [`wb_add_font()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_font.md)
  and covers all cases of hyperlinks.
  [365](https://github.com/JanMarvin/openxlsx2/pull/365)

- Fix cloning pivot charts.
  [361](https://github.com/JanMarvin/openxlsx2/issues/361)

- Fix loading and writing files with slicers. Loading would add a few
  empty slicer xml files to `Content_Types` and `workbook.xml.rels`.
  [361](https://github.com/JanMarvin/openxlsx2/issues/361)

- Align the logic for writing data to empty worksheets and
  updating/writing to worksheets with data. This removes
  `update_cell_loop()` and changes how `update_cell()` behaves. Not only
  does this remove duplicated code, it also brings great speed
  improvements (issue
  [356](https://github.com/JanMarvin/openxlsx2/issues/356)).
  [356](https://github.com/JanMarvin/openxlsx2/issues/356)

- It is now possible to use special characters in formulas without
  coding. Previously `&` had to be encoded like `&amp;`
  [251](https://github.com/JanMarvin/openxlsx2/issues/251)

### Breaking changes

- Previously deprecated `names.wbWorkbook()` and `names<-.wbWorkbook()`
  have been removed.
  [367](https://github.com/JanMarvin/openxlsx2/pull/367)

- Conditional style defaults for
  [`create_dxfs_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_dxfs_style.md)
  have changed to be more permissive. Previously we shipped a default
  font, default font size and font color. This has been changed to
  better reflect a behavior the user expects.
  [343](https://github.com/JanMarvin/openxlsx2/issues/343)

------------------------------------------------------------------------

## openxlsx2 0.3

CRAN release: 2022-09-30

### New features

- New argument `startCol` in read to data frame functions
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md),
  [`wb_read()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  and
  [`read_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md).
  [330](https://github.com/JanMarvin/openxlsx2/issues/330)

- New function
  [`wb_colour()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_color.md)
  to ease working with color vectors used in `openxlsx2` styles.
  [292](https://github.com/JanMarvin/openxlsx2/issues/292)

- Deprecated `get_cell_style()` and `set_cell_style()` in favor of newly
  introduced wrapper functions
  [`wb_get_cell_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_cell_style.md)
  and
  [`wb_set_cell_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_cell_style.md).
  [306](https://github.com/JanMarvin/openxlsx2/issues/306)

- Improvements to
  [`wb_clone_worksheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clone_worksheet.md).
  Cloning of chartsheets as well as worksheets containing charts, pivot
  tables, drawings and tables is now possible or tweaked. Slicers are
  removed from the cloned worksheet.
  [305](https://github.com/JanMarvin/openxlsx2/issues/305)

- Allow writing class `data.table`.
  [313](https://github.com/JanMarvin/openxlsx2/issues/313)

- Provide `na.numbers` for reading functions, that convert numbers to
  `NA` in R output. Handle `na.strings` in
  [`write_xlsx()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_xlsx.md).
  [301](https://github.com/JanMarvin/openxlsx2/issues/301)

- Add new option to add sparklines with various style options to
  worksheets:
  [`wb_add_sparklines()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_sparklines.md).
  Sparklines can be created with
  [`create_sparklines()`](https://janmarvin.github.io/openxlsx2/dev/reference/create_sparklines.md).
  The manual page contains an example.
  [280](https://github.com/JanMarvin/openxlsx2/issues/280)

- Add new options to data validation. allow type custom, add arguments
  `errorStyle`, `errorTitle`, `error`, `promptTitle`, `prompt`.
  [271](https://github.com/JanMarvin/openxlsx2/issues/271)

- Provide
  [`wb_clone_sheet_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clone_sheet_style.md).
  This improves upon the now deprecated`cloneSheetStyle()` that existed
  as an early draft.
  [233](https://github.com/JanMarvin/openxlsx2/issues/233)

- `wb$add_data()` now checks earlier for missing `x` argument.
  [246](https://github.com/JanMarvin/openxlsx2/issues/165)

### Internal changes

- Worksheets added to a `wbWorkbook` no longer contain default
  references to the `drawings` and `vmlDrawings` directories.
  Previously, these references were added as `rId1` and `rId2` even if
  the worksheet did not contain any drawing (e.g., an image or a chart)
  or vml drawing (e.g., a comment or a button). In such cases certain
  third party software, strictly following the references in worksheet
  or `Content_Types` complained about missing files and the import of
  such files failed completely.
  [311](https://github.com/JanMarvin/openxlsx2/pull/311)

- Implement loading of user defined chartShapes. Previously this was not
  implemented instead the previous logic assumed that every sheet has a
  matching drawing. With chartShapes this no longer is true. The number
  of drawings and the number of worksheets/chartsheets must not match.
  [323](https://github.com/JanMarvin/openxlsx2/pull/323)

- When loading files with charts, they are now imported into the
  `wbWorkbook` object. Previously they were simply copied. This will
  allow easier interaction with charts in the future.
  [304](https://github.com/JanMarvin/openxlsx2/pull/304)

- Moving the data validation code from the workbook to the worksheet.
  Also, `data_validation_list()` is no longer stored in
  `dataValidationLst`. It has been moved to `extLst`, fixing a bug when
  saving and adding another data validation list. The code for
  retrieving the date origin from a workbook has been improved and
  `get_date_origin(wb, origin = TRUE)` now returns the origin as an
  integer from a `wbWorkbook`.
  [299](https://github.com/JanMarvin/openxlsx2/pull/299)

- Removed level4 from XML functions. There was only a single use case
  for a level4 function that has been solved differently. If level4 is
  needed, this can be solved using a level3 and additional level2
  functions. In addition xml_nodes now return nodes for all reachable
  nestings, therefore `xml_node("<a/><a/>", "a")` will now return a
  character vector of length two. For `xml_node("<a/><b/>", "a")` only a
  single character vector is returned.
  [280](https://github.com/JanMarvin/openxlsx2/issues/280)

- Changes to various internal pugixml functions, to improve handling of
  XML strings. [279](https://github.com/JanMarvin/openxlsx2/issues/279)

- Provide internal helper
  [`xml_rm_child()`](https://janmarvin.github.io/openxlsx2/dev/reference/xml_rm_child.md)
  to remove children of XML strings.
  [273](https://github.com/JanMarvin/openxlsx2/issues/273)

- Fixes a bug in `update_cell()` that slowed down writing on worksheets
  with data. In addition, this function has been cleaned up and further
  improved. It is no longer exported, as users only need to use
  [`wb_add_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_data.md)
  or
  [`write_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_data.md),
  each of which calls `update_cell()` under the hood.
  [275](https://github.com/JanMarvin/openxlsx2/pull/275)
  [276](https://github.com/JanMarvin/openxlsx2/pull/276)

- Various (mostly internal) changes to `conditional_formatting`. Created
  `style_mgr` integration for `dxf` (cf-styles) and cleaned up internal
  code. The syntax has changed slightly, see [conditional formatting
  vignette](https://janmarvin.github.io/openxlsx2/articles/conditional-formatting.html)
  for reference. Add `whitespace` argument to
  [`read_xml()`](https://janmarvin.github.io/openxlsx2/dev/reference/read_xml.md).
  [268](https://github.com/JanMarvin/openxlsx2/issues/268)

### Breaking changes

- Order of arguments in reading functions
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md),
  [`wb_read()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
  and `read_xls()` has changed.

------------------------------------------------------------------------

## openxlsx2 0.2.1

### New features

- Data adding functions now ship a `dims` argument that can be used to
  determine the `startCol` and `startRow` for any `x` object that is
  added to the worksheet. Works with `add_data()`, `add_data_table()`,
  `add_formula()` and their underlying `write_` functions as well as
  with the wrappers.

- Provide optional `na.strings` argument when writing data to sheets. It
  can be used to add a custom character string when writing numeric
  data.

- Improve writing `NA`, `NaN`, and `-Inf`/`Inf`. `NA` will be converted
  to `#N/A`; `NaN` will be converted to `#VALUE!`; `Inf` will be
  converted to `#NUM!`. The same conversion is not applied when reading
  from a workbook.
  [256](https://github.com/JanMarvin/openxlsx2/pull/256)

- Many `wbWorkbook` methods now contain default sheet values of
  [`current_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/waivers.md)
  or
  [`next_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/waivers.md)
  (e.g., `$add_worksheet(sheet = next_sheet())`,
  `$write_data(sheet = curret_sheet()`). These internal waiver functions
  allow the `wbWorkbook` object to use default expectations for what
  sheet to interact with. This allows the easier workflow of
  `wb$add_worksheet()$add_data(x = data.frame())` where
  `$add_worksheet()` knows to add a new worksheet (with a default name),
  sets that new worksheet to the current worksheet, and then
  `$add_data()` picks up the new sheet and places the data there.
  [165](https://github.com/JanMarvin/openxlsx2/issues/165),
  [179](https://github.com/JanMarvin/openxlsx2/pull/179)

- New functions
  [`wb_add_cell_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_cell_style.md)
  and `wb$add_cell_style()` to simplify the creation of cell styles for
  cells on the sheet. This provides a fast way to create cell styles for
  regions on the worksheet. The cells for which the cell format is to be
  created must already exist on the worksheet. If the cells already
  contain a cell format, it will be preserved, except for the updated
  cell format entries, which will always be created. The function is
  applied to a continuous cell of the worksheet.
  [230](https://github.com/JanMarvin/openxlsx2/pull/230)

- New functions
  [`wb_add_numfmt()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_numfmt.md)
  and `wb$add_numfmt()` to simplify the creation of number formats for
  cells on the sheet. This provides a fast way to create number formats
  for regions on the worksheet. The cells for which the number format is
  to be created must already exist on the worksheet. If the cells
  already contain a cell style, it will be preserved, except for the
  number format, which will always be created. The function is applied
  to a continuous cell of the worksheet.
  [229](https://github.com/JanMarvin/openxlsx2/pull/229)

- New functions
  [`wb_add_font()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_font.md)
  and `wb$add_font()` to simplify the creation of fonts for cells on the
  sheet. This provides a fast way to create fonts for regions on the
  worksheet. The cells for which the font is to be created must already
  exist on the worksheet. If the cells already contain a cell style, it
  will be preserved, except for the font, which will always be created.
  The function is applied to a continuous cell of the worksheet.
  [228](https://github.com/JanMarvin/openxlsx2/pull/228)

- New functions
  [`wb_add_fill()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_fill.md)
  and `wb$add_fill()` to simplify the creation of fills for cells on the
  sheet. This provides a fast way to create color filled regions on the
  worksheet. The cells for which the fill is to be created must already
  exist on the worksheet. If the cells already contain a cell style, it
  will be preserved, except for the filled color, which will always be
  created. The function is applied to a continuous cell of the worksheet
  and allows to change the color of every n-th column or row.
  [222](https://github.com/JanMarvin/openxlsx2/pull/222)

- New functions
  [`wb_add_border()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_border.md)
  and `wb$add_border()` to simplify the creation of borders for cells on
  the sheet. This is especially useful when creating surrounding borders
  with different border styles for various cells. The cells for which
  the border is to be created must already exist on the worksheet. If
  the cells already contain a cell style, it will be preserved, except
  for the border, which will always be created. The function is applied
  to a continuous cell of the worksheet and allows to change the
  horizontal and vertical internal border grid independently.
  [220](https://github.com/JanMarvin/openxlsx2/pull/220)

- Enable reading tables with
  [`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md).
  Tables are handled similar to defined names.
  [193](https://github.com/JanMarvin/openxlsx2/pull/193)

- Several enhancements have been added for checking and validation
  worksheet names
  [165](https://github.com/JanMarvin/openxlsx2/issues/165)

  - When adding a new worksheet via `wbWorkbook$add_worksheet()` the
    provided name is checked for illegal characters (see note in
    **Breaking changes**)
  - `wbWorkbook$get_sheet_names()`
    ([`wb_get_sheet_names()`](https://janmarvin.github.io/openxlsx2/dev/reference/sheet_names-wb.md)
    wrapper) added. These return both the *formatted* and original sheet
    names
  - `wbWorkbook$set_sheet_names()`
    ([`wb_set_sheet_names()`](https://janmarvin.github.io/openxlsx2/dev/reference/sheet_names-wb.md))
    added
    - these make `names.wbWorkbook()` and `names<-.wbWorkbook()`
      deprecated
    - `wbWorkbook$setSheetName()` deprecated
  - `clean_worksheet_names()` added to support removing characters that
    are not allowed in worksheet names

### Fixes

- Various fixes to enable handling of non unicode R environments
  [243](https://github.com/JanMarvin/openxlsx2/issues/243)

- Fix an issue with broken pageSetup reference causing corrupt excel
  files [216](https://github.com/JanMarvin/openxlsx2/issues/216)

- Fix reading and writing comments from workbooks that already provide
  comments [209](https://github.com/JanMarvin/openxlsx2/pull/209)

- Fix an issue with broken xml in Excels vml files and enable opening
  xlsm files with `wb$open()`
  [202](https://github.com/JanMarvin/openxlsx2/pull/202)

- Fix reading and writing on non UTF-8 systems
  [198](https://github.com/JanMarvin/openxlsx2/pull/198)
  [199](https://github.com/JanMarvin/openxlsx2/pull/199)
  [207](https://github.com/JanMarvin/openxlsx2/pull/207)

- Instruct parser to import nodes with whitespaces. This fixes a
  complaint in spreadsheet software.
  [189](https://github.com/JanMarvin/openxlsx2/pull/189)

- Fix reading file without row attribute.
  [187](https://github.com/JanMarvin/openxlsx2/pull/187)
  [190](https://github.com/JanMarvin/openxlsx2/pull/190)

- Remove reference to `printerSettings.bin` when loading. This binary
  blob is not included and the reference caused file corruption
  warnings. [185](https://github.com/JanMarvin/openxlsx2/pull/185)

- Fix loading and writing xlsx files with with `workbook$extLst`.
  Previously if the loaded sheet contains a slicer, a second `extLst`
  was added which confused spreadsheet software. Now both are combined
  into a single node.

- Fix writing xlsx file with multiple entries of conditional formatting
  type databar on any sheet.
  [174](https://github.com/JanMarvin/openxlsx2/pull/174)

- Cell fields cm, ph and vm are now implemented for reading and writing.
  This is the first step to handle functions that use metadata.
  [173](https://github.com/JanMarvin/openxlsx2/pull/173)

- `wbWorkbook`: `$open()` no longer overwrites the `$path` field to the
  temporary file [171](https://github.com/JanMarvin/openxlsx2/pull/171)

- [`xl_open()`](https://janmarvin.github.io/openxlsx2/dev/reference/xl_open.md)
  works (better) on Windows
  [170](https://github.com/JanMarvin/openxlsx2/issues/170)

### Breaking changes

- When writing to existing workbooks, the default value for
  `removeCellStyle` is now `FALSE`. Therefore if a cell contains a
  style, it is attempted to replace the value, but not the style of the
  cell itself.

- `wb_conditional_formatting()` is deprecated in favor of
  [`wb_add_conditional_formatting()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_conditional_formatting.md)
  and `wbWorkbook$add_conditional_formatting()`.

  - `type` must now match exactly one of: `"expression"`,
    `"colorScale"`, `"dataBar"`, `"duplicatedValues"`, `"containsText"`,
    `"notContainsText"`, `"beginsWith"`, `"endsWith"`, `"between"`,
    `"topN"`, `"bottomN"`

- Assigning a new worksheet with an illegal character now prompts an
  error [165](https://github.com/JanMarvin/openxlsx2/issues/165). See
  [`?clean_worksheet_name`](https://janmarvin.github.io/openxlsx2/dev/reference/clean_worksheet_name.md)
  for an easy method of replacing bad characters.

- `openxlsx2Coerce()` (which was called on `x` objects when adding data
  to a workbook) has been removed. Users can no longer pass some
  arbitrary objects and will need to format these objects appropriately
  or rely on `as.data.frame` methods
  [167](https://github.com/JanMarvin/openxlsx2/issues/167)

- `xl_open(file = )` is no longer valid and will throw a warning; first
  argument has been changes to `x` to highlight that
  [`xl_open()`](https://janmarvin.github.io/openxlsx2/dev/reference/xl_open.md)
  can be called on a file path or a `wbWorkbook` object
  [171](https://github.com/JanMarvin/openxlsx2/pull/171)

### Internal changes

- Remove `wb$createFontNode()` which was never used.

- Switch to modern xlsx template, when creating workbooks. Imported
  workbooks will use the imported template

- Rewrite `wb$tables` to use a data frame approach. This simplifies the
  code a bit and makes it easier to implement more upcoming changes
  [191](https://github.com/JanMarvin/openxlsx2/pull/191)

- Update of internal pugixml library

- The two functions
  [`write_data()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_data.md)
  and
  [`write_datatable()`](https://janmarvin.github.io/openxlsx2/dev/reference/write_datatable.md)
  now use the same internal function `write_data_table()` to add data to
  the sheet. This simplifies the code and ensures that both functions
  are tested. In the same pull request, the documentation has been
  updated and the `stack=` option, which was not present before, has
  been removed [175](https://github.com/JanMarvin/openxlsx2/pull/175)

- `wbWorkbook$validate_sheet()` added as an object methods

- private `wbWorkbook` field `original_sheet_names` added to track the
  original names passed to sheets

- private `$get_sheet()` removed in favor of more explicit

- private `wbWorkbook` methods additions:

  - `$get_sheet_id_max()`, `$get_sheet_index()` for getting ids
  - `$get_sheet_name()` for getting a sheet name
  - `$set_single_sheet_name()` for setting sheet names
  - `$pappend()` general private appending
  - `$validate_new_sheet()` for checking new sheet names
  - `$append_workbook_field()` for `self$workbook[[field]]`
  - `$append_sheet_rels()` for `self$worksheet_rels[[sheet]]`
  - `$get_worksheet()` to replace `$ws()`

------------------------------------------------------------------------

## openxlsx2 0.2.0

- Added a `NEWS.md` file to track changes to the package.
- First public release
