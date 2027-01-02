# Remove a chartsheet from a workbook

Removes a chartsheet added with
[`wb_add_chartsheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_chartsheet.md)
or loaded from a file. Selecting a worksheet is an error, use
[`wb_remove_worksheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_remove_worksheet.md)
for these.

## Usage

``` r
wb_remove_chartsheet(wb, sheet = current_sheet())
```

## Arguments

- wb:

  A wbWorkbook object

- sheet:

  The name or index of the chartsheet to remove

## Value

The `wbWorkbook` object, invisibly.

## See also

[`wb_add_chartsheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_add_chartsheet.md),
[`wb_remove_worksheet()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_remove_worksheet.md)

## Examples

``` r
wb <- wb_workbook()
wb <- wb_add_worksheet(wb, "Data")
wb <- wb_add_chartsheet(wb, "Chart")

wb <- wb_remove_chartsheet(wb, "Chart")
wb_get_sheet_names(wb)
#>   Data 
#> "Data" 
```
