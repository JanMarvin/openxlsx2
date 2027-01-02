# Remove a worksheet from a workbook

Removes a worksheet and everything that is only used by it, such as
images, charts, comments, tables, pivot tables and shared strings.
Slicers and timelines on other sheets are removed too, if they are
connected only to pivot tables or tables on the removed sheet. Formulas,
charts and pivot tables on other sheets that refer to the removed sheet
are not modified and might keep cached values.

## Usage

``` r
wb_remove_worksheet(wb, sheet = current_sheet())
```

## Arguments

- wb:

  A wbWorkbook object

- sheet:

  The sheet name or index to remove

## Value

The `wbWorkbook` object, invisibly.

## Examples

``` r
## load a workbook
wb <- wb_load(file = system.file("extdata", "openxlsx2_example.xlsx", package = "openxlsx2"))

## Remove sheet 2
wb <- wb_remove_worksheet(wb, 2)
```
