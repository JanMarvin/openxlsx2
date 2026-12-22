# Insert images into cells

`wb_add_cell_image()` places images into cells. In contrast to
[`wb_add_image()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_image.md),
where the image floats above the worksheet, the image is the value of
the cell. It is scaled to fit the cell, and is moved, sorted and
filtered with it. The style of the cell is kept.

## Usage

``` r
wb_add_cell_image(
  wb,
  sheet = current_sheet(),
  dims = "A1",
  file,
  alt_text = NULL
)
```

## Arguments

- wb:

  A
  [wbWorkbook](https://janmarvin.github.io/openxlsx2/dev/reference/wbWorkbook.md)
  object.

- sheet:

  The name or index of the worksheet to receive the images. Defaults to
  the current sheet.

- dims:

  Cell range, e.g. `"A1:A10"`.

- file:

  Paths to the image files. Either a single file or one for each cell in
  `dims`.

- alt_text:

  `NULL` or a character vector with the alternative text of the images.
  Either a single text or one for each cell in `dims`.

## Value

The
[wbWorkbook](https://janmarvin.github.io/openxlsx2/dev/reference/wbWorkbook.md)
object, invisibly.

## Details

If `dims` has more than one cell, it is filled column by column. A
single `file` is used for all cells and is stored only once. Cells where
`file` is `NA` are not modified.

The size of the image is that of the cell. Use
[`wb_set_row_heights()`](https://janmarvin.github.io/openxlsx2/dev/reference/row_heights-wb.md)
and
[`wb_set_col_widths()`](https://janmarvin.github.io/openxlsx2/dev/reference/col_widths-wb.md)
to change it.

Images in cells are rich values, not part of the original file format.
Spreadsheet software without support for them shows the error `#VALUE!`.
This is also what
[`wb_to_df()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_to_df.md)
returns for these cells.

To remove an image, write something else to the cell or use
[`wb_clean_sheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_clean_sheet.md).

## See also

[`wb_add_image()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_image.md)

## Examples

``` r
img <- system.file("extdata", "einstein.jpg", package = "openxlsx2")

wb <- wb_workbook()
wb <- wb_add_worksheet(wb)
wb <- wb_add_cell_image(wb, dims = "B2", file = img, alt_text = "Albert Einstein")
wb <- wb_set_row_heights(wb, rows = 2, heights = 120)
wb <- wb_set_col_widths(wb, cols = 2, widths = 20)
```
