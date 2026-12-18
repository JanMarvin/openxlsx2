# Add or remove checkboxes in worksheet cells

`wb_add_checkbox()` turns cells into checkboxes. Checkboxes are a
Microsoft 365 feature. Other spreadsheet software may not support them.
A checkbox is a logical cell with an additional cell style extension
that refers to a feature property bag in the workbook. The style of the
cell (number format, font, fill, border, alignment) is kept.

`wb_remove_checkbox()` removes the checkbox from the cells. The values
and the remaining style of the cells are kept. The checkbox definition
in the workbook and the styles that referred to it are not removed.

## Usage

``` r
wb_add_checkbox(wb, sheet = current_sheet(), dims = "A1", value = NULL)

wb_remove_checkbox(wb, sheet = current_sheet(), dims = "A1")
```

## Arguments

- wb:

  A
  [wbWorkbook](https://janmarvin.github.io/openxlsx2/dev/reference/wbWorkbook.md)
  object.

- sheet:

  A worksheet of the workbook.

- dims:

  Cell range, e.g. `"A1:A10"`.

- value:

  `NULL` or a logical vector with the values of the checkboxes.

## Value

The
[wbWorkbook](https://janmarvin.github.io/openxlsx2/dev/reference/wbWorkbook.md)
object, invisibly.

## Details

If `value` is `NULL`, empty cells become `FALSE` and cells that already
hold a value keep it, like Excel's "Insert \> Checkbox" does. Otherwise
`value` is written to the cells and recycled across `dims`. `NA` leaves
an empty cell.

Workbooks with existing checkboxes, for example loaded from a file saved
by Excel, reuse the existing checkbox definition.

## See also

Other styles:
[`wb_add_border()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_border.md),
[`wb_add_cell_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_cell_style.md),
[`wb_add_fill()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_fill.md),
[`wb_add_font()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_font.md),
[`wb_add_named_style()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_named_style.md),
[`wb_add_numfmt()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_numfmt.md),
[`wb_cell_style`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_cell_style.md)

## Examples

``` r
wb <- wb_workbook()
wb <- wb_add_worksheet(wb, "S1")
wb <- wb_add_data(wb, "S1", x = c("done", "todo"), dims = "B1")
wb <- wb_add_checkbox(wb, "S1", dims = "A1:A2", value = c(TRUE, FALSE))
wb <- wb_remove_checkbox(wb, "S1", dims = "A2")
# Chaining
wb <- wb_workbook()$add_worksheet("S1")$add_checkbox(dims = "A1:A3")
```
