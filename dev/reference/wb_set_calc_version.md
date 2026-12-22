# Set the calculation version of a workbook

The calculation version, or compatibility version, selects how
spreadsheet software calculates some functions.

## Usage

``` r
wb_set_calc_version(wb, calc_version)
```

## Arguments

- wb:

  A
  [wbWorkbook](https://janmarvin.github.io/openxlsx2/dev/reference/wbWorkbook.md)
  object.

- calc_version:

  A positive whole number, or `NULL` to remove the calculation version
  from the workbook.

## Value

The
[wbWorkbook](https://janmarvin.github.io/openxlsx2/dev/reference/wbWorkbook.md)
object, invisibly.

## Details

Workbooks without a calculation version are treated as version 1. With
version 2, the functions `LEN()`, `MID()`, `SEARCH()`, `FIND()` and
`REPLACE()` count characters outside of the basic multilingual plane,
such as many emojis, as one character and not as two. Each version
includes the changes of the previous versions.

Not all spreadsheet software supports this. The workbook is marked to
warn, if it is opened with a version below `calc_version`.

## See also

[`wb_workbook()`](https://janmarvin.github.io/openxlsx2/dev/reference/wb_workbook.md)

## Examples

``` r
wb <- wb_workbook()
wb <- wb_add_worksheet(wb)
wb <- wb_add_data(wb, dims = "A1", x = intToUtf8(129300))
wb <- wb_add_formula(wb, dims = "B1", x = "LEN(A1)")

# the length in B1 is 1 and not 2
wb <- wb_set_calc_version(wb, calc_version = 2)
```
