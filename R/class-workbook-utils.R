#' Validate sheet
#'
#' @param wb A workbook
#' @param sheet The sheet name to validate
#' @return The sheet name -- or the position?  This should be consistent
#' @noRd
wb_validate_sheet <- function(wb, sheet) {
  assert_workbook(wb)
  wb$validate_sheet(sheet)
}


#' Validate table name for a workbook
#'
#' @param wb a workbook
#' @param tableName Table name
#' @return A valid table name as a `character`
#' @noRd
wb_validate_table_name <- function(wb, tableName) {
  assert_workbook(wb)

  if (!is.character(tableName) || length(tableName) != 1L || is.na(tableName) || !nzchar(tableName)) {
    stop("`table_name` must be a single non-empty string.", call. = FALSE)
  }

  # returns the new tableName -- basically just lowercase
  ## spreadsheet software forces named regions to lowercase
  tableName <- tolower(tableName)

  # TODO set these to warnings? trim and peplace bad characters with

  # TODO add a strict = getOption("openxlsx2.tableName.strict", FALSE)
  # param to force these to allow to stopping
  if (nchar(tableName) > 255) {
    stop("`table_name` must be less than 255 characters.", call. = FALSE)
  }

  if (grepl("\\$|\\s", tableName)) {
    stop("`table_name` cannot contain spaces or the '$' character.", call. = FALSE)
  }

  # if (!grepl("^[A-Za-z_]", tableName, perl = TRUE))
  #   stop("`table_name` must begin with a letter or an underscore", call. = FALSE)

  if (grepl("R[0-9]+C[0-9]+", tableName, perl = TRUE, ignore.case = TRUE)) {
    stop("`table_name` cannot be the same as a cell reference, such as R1C1.", call. = FALSE)
  }

  if (grepl("^[A-Z]{1,3}[0-9]+$", tableName, ignore.case = TRUE)) {
    stop("`table_name` cannot be the same as a cell reference.", call. = FALSE)
  }

  # only place where self is needed
  if (tableName %in% wb$tables$tab_name) {
    stop(sprintf("`table_name = '%s'` already exists.", tableName), call. = FALSE)
  }

  tableName
}

#' Checks for overwrite columns
#'
#' @param wb workbook
#' @param sheet sheet
#' @param new_rows new_rows
#' @param new_cols new_cols
#' @param error_msg error_msg
#' @param check_table_header_only check_table_header_only
#' @noRd
wb_check_overwrite_tables <- function(
  wb,
  sheet,
  new_rows,
  new_cols,
  # why does error_msg need to be a param?
  error_msg = "Cannot overwrite existing table with another table.",
  check_table_header_only = FALSE
) {
  # TODO pull out -- no assignemnts made
  ## check not overwriting another table
  if (!is.null(wb$tables)) {
    tableSheets <- wb$tables$tab_sheet
    sheetNo <- wb$clone()$.__enclos_env__$private$get_sheet_index(sheet)

    to_check <- tableSheets %in% sheetNo & wb$tables$tab_act == 1

    if (length(to_check)) {
      ## only look at tables on this sheet

      exTable <- wb$tables[to_check, ]

      exTable$rows <- lapply(
        exTable$tab_ref,
        function(rectCoords) {
          as.numeric(unlist(regmatches(rectCoords, gregexpr("[0-9]+", rectCoords))))
        }
      )
      exTable$cols <- lapply(
        exTable$tab_ref,
        function(rectCoords) {
          col2int(unlist(regmatches(rectCoords, gregexpr("[A-Z]+", rectCoords))))
        }
      )

      if (check_table_header_only) {
        exTable$rows <- lapply(exTable$rows, function(x) c(x[1], x[1]))
      }


      ## loop through existing tables checking if any over lap with new table
      for (i in seq_len(NROW(exTable))) {
        existing_cols <- exTable$cols[[i]]
        existing_rows <- exTable$rows[[i]]

        if ((min(new_cols) <= max(existing_cols)) &&
            (max(new_cols) >= min(existing_cols)) &&
            (min(new_rows) <= max(existing_rows)) &&
            (max(new_rows) >= min(existing_rows))) {
          stop(error_msg)
        }
      }
    } ## end if (sheet %in% tableSheets)
  } ## end (length(tables))

  invisible(wb)
}

validate_cf_params <- function(params) {
  allowed <- c(
    "border", "gradient", "iconSet", "percent", "rank", "reverse", "showValue",
    "axisPosition", "axisColor", "direction", "minLength", "maxLength",
    "negativeBarColorSameAsPositive", "negativeBarBorderColorSameAsPositive",
    "borderColor", "negFillColor", "negBorderColor"
  ) # "fillColor" is currently not supported

  bad <- !names(params) %in% allowed
  if (any(bad)) {
    stop("Invalid parameters: ", toString(names(params)[bad]), call. = FALSE)
  }

  # assign default values
  params$showValue    <- if (is.null(params$showValue)) 1L else as_binary(params$showValue)
  params$gradient     <- if (is.null(params$gradient))  1L else as_binary(params$gradient)
  params$border       <- if (is.null(params$border))    1L else as_binary(params$border)
  params$percent      <- if (is.null(params$percent))   0L else as_binary(params$percent)
  params$reverse      <- if (is.null(params$reverse))   0L else as_binary(params$reverse)

  params$rank      <- as.integer(params$rank      %||% 5L)
  params$minLength <- as.integer(params$minLength %||% 0L)   # Could not make this work
  params$maxLength <- as.integer(params$maxLength %||% 100L) # Could not make this work

  params$axisPosition <- params$axisPosition %||% "automatic"
  params$direction    <- params$direction    %||% "context"

  params
}

#' create required columns
#' @param wb a workbook object
#' @param sheet a worksheet
#' @param cols the required columns
#' @noRd
wb_create_columns <- function(wb, sheet, cols) {

  col_df <- wb$worksheets[[sheet]]$unfold_cols()

  needed_cols <- setdiff(cols, as.numeric(col_df$min))

  # found a few cols, but not all required cols. create the missing columns
  if (length(needed_cols)) {

    if (NROW(col_df) == 0) {
      new_cols <- col_to_df(read_xml(wb$createCols(sheet, n = max(cols))))
    } else {
      rr <- range(union(cols, as.numeric(col_df$min)))
      beg <- rr[1]
      end <- rr[2]

      # new columns
      new_cols <- col_to_df(read_xml(wb$createCols(sheet, beg = beg, end = end)))
    }
    new_cols <- new_cols[as.numeric(new_cols$min) %in% needed_cols, ]

    # rbind only the missing columns. avoiding dups
    sel <- !new_cols$min %in% col_df$min
    col_df <- rbind(col_df, new_cols[sel, ])
    col_df <- col_df[order(as.numeric(col_df[, "min"])), ]
  }

  col_df
}

# waivers -----------------------------------------------------------------

#' `openxlsx2` waivers
#'
#' Waiver functions for `openxlsx2` functions.
#' * `current_sheet()` uses [wb_get_active_sheet()] by default if performing
#'   actions on a worksheet, for example when you add data.
#' * `next_sheet()` is used when you add a new worksheet, a new chartsheet or
#'   when you add a pivot table. It is defined as available sheets + 1L.
#'
#' @name waivers
#' @returns An object of class `openxlsx2_waiver`
NULL

#' @rdname waivers
#' @export
current_sheet <- function() {
  structure("current_sheet", class = "openxlsx2_waiver")
}

#' @rdname waivers
#' @export
next_sheet <- function() {
  structure("next_sheet", class = "openxlsx2_waiver")
}

#' @rdname waivers
#' @export
na_strings <- function() {
  structure("na_strings", class = "openxlsx2_waiver")
}

# helpers -----------------------------------------------------------------

is_waiver <- function(x) {
  inherits(x, "openxlsx2_waiver")
}

is_na_strings <- function(x) {
  is_waiver(x) && isTRUE(x == "na_strings")
}

# replaces current_sheet() in `create_sparklines()`
replace_waiver <- function(x, wb) {
  assert_class(x, "character")
  assert_workbook(wb)

  crn <- '<<CURRENT_SHEET>>'
  # nxt <- '<<NEXT_SHEET>>' # not helpful

  # assuming that we cannot have both
  if (any(grepl(crn, x))) {
    sheet <- current_sheet()
    rpl <- crn
  # } else if (any(grepl(nxt, x))) {
  #   sheet <- next_sheet()
  #   rpl <- nxt
  } else {
    return(x)
  }

  sheetno <- wb$clone()$.__enclos_env__$private$get_sheet_index(sheet)
  sheet_name <- wb$sheet_names[[sheetno]]
  stri_replace_all_fixed(x, rpl, sheet_name)
}

# create parts of app.xml
wb_create_app_xml <- function(wb) {
  all_sheet_names  <- wb$get_sheet_names(escape = TRUE)
  sel <- wb$is_chartsheet[wb$sheetOrder]

  # split
  work_sheets <- all_sheet_names[!sel]
  chart_sheets <- all_sheet_names[sel]

  # only named ranges, no builtins (_xl...) nor tables
  named_ranges <- wb$get_named_regions(tables = FALSE, builtins = FALSE)$name

  cats <- list(
    Worksheets     = work_sheets,
    Charts         = chart_sheets,
    `Named Ranges` = named_ranges
  )
  cats <- cats[lengths(cats) > 0]

  # HeadingPairs (Vector size = 2 * number of active categories)
  heading_variants <- unlist(lapply(names(cats), function(nm) {
    v1 <- xml_node_create("vt:lpstr", xml_children = nm)
    v2 <- xml_node_create("vt:i4", xml_children = as.character(length(cats[[nm]])))

    c(
      xml_node_create("vt:variant", xml_children = v1),
      xml_node_create("vt:variant", xml_children = v2)
    )
  }), use.names = FALSE)

  heading_pairs <- xml_node_create(
    "HeadingPairs",
    xml_children = xml_node_create(
      "vt:vector",
      xml_attributes = c(size = as.character(length(heading_variants)), baseType = "variant"),
      xml_children = heading_variants
    )
  )

  # TitlesOfParts (Vector size = total sum of all assets)
  title_strings <- unlist(cats, use.names = FALSE)
  vtlpstr <- vapply(title_strings, function(x) {
    xml_node_create("vt:lpstr", xml_children = x)
  }, character(1))

  titles_of_parts <- xml_node_create(
    "TitlesOfParts",
    xml_children = xml_node_create(
      "vt:vector",
      xml_attributes = c(size = as.character(length(vtlpstr)), baseType = "lpstr"),
      xml_children = vtlpstr
    )
  )

  list(
    HeadingPairs = heading_pairs,
    TitlesOfParts = titles_of_parts
  )
}

#' Remove frozen pane XML nodes from a single `<sheetView>` node
#' @param sv XML string for one `<sheetView>` element
#' @return Updated `<sheetView>` XML string
#' @noRd
unfreeze_sheet_view_xml <- function(sv) {
  panes <- xml_node(sv, "sheetView", "pane")
  if (!length(panes)) return(sv)

  pane_attrs <- xml_attr(panes, "pane")
  is_frozen <- vapply(
    pane_attrs,
    function(a) "state" %in% names(a) && a[["state"]] %in% c("frozen", "frozenSplit"),
    logical(1)
  )
  if (!any(is_frozen)) return(sv)

  for (idx in rev(which(is_frozen))) {
    sv <- xml_rm_child(sv, xml_child = "pane", which = idx)
  }

  if (!length(xml_node(sv, "sheetView", "pane"))) {
    active <- pane_attrs[[1L]]["activePane"]
    for (tag in c("selection", "pivotSelection")) {
      nodes <- xml_node(sv, "sheetView", tag)
      if (length(nodes)) {
        attrs <- xml_attr(nodes, tag)
        drop_node <- vapply(attrs, function(a) "pane" %in% names(a), logical(1))
        if (tag == "selection" && !is.na(active)) {
          # Keep the active pane's selection in place, ahead of any extensions.
          selected <- vapply(attrs, function(a) {
            isTRUE(a["pane"] == active) && all(c("activeCell", "sqref") %in% names(a))
          }, logical(1))
          if (any(selected)) {
            drop_node <- !selected
            sv <- xml_attr_mod(sv, c(pane = ""), path = c("sheetView", "selection"))
          }
        }
        for (idx in rev(which(drop_node))) {
          sv <- xml_rm_child(sv, xml_child = tag, which = idx)
        }
      }
    }
  }

  child_nams <- xml_node_name(sv, "sheetView")
  if (length(child_nams) > 1L && "pane" %in% child_nams) {
    uniq <- unique(child_nams)
    ordered <- c(
      intersect(c("pane", "selection", "pivotSelection"), uniq),
      setdiff(uniq, c("pane", "selection", "pivotSelection"))
    )
    if (!identical(uniq, ordered) || which(child_nams == "pane")[1] > 1L) {
      ordered_children <- paste0(
        unlist(lapply(ordered, function(nm) xml_node(sv, "sheetView", nm)), use.names = FALSE),
        collapse = ""
      )
      for (nm in uniq) {
        sv <- xml_rm_child(sv, xml_child = nm)
      }
      sv <- xml_add_child(sv, xml_child = ordered_children)
    }
  }

  sv
}

#' Merge a new frozen pane into a worksheet's freezePane vector
#'
#' Replaces any existing `<pane>` and pane-scoped selections. The active
#' selection is kept and moved to the new active pane. Unscoped
#' `<pivotSelection>` and `<extLst>` are kept.
#' @param fp Character vector stored in `wbWorksheet$freezePane`
#' @param pane_node The new `<pane>` node, optionally followed by a `<selection>`
#' @return Updated character vector
#' @noRd
freeze_pane_xml <- function(fp, pane_node) {
  if (!length(fp) || all(!nzchar(fp))) return(pane_node)

  new <- xml_node_create("sheetView", xml_children = pane_node)
  pane <- xml_node(new, "sheetView", "pane")
  selection <- xml_node(new, "sheetView", "selection")
  new_attr <- xml_attr(pane, "pane")[[1]]

  sv <- xml_node_create("sheetView", xml_children = fp)
  old_pane <- xml_node(sv, "sheetView", "pane")
  old_active <- if (length(old_pane)) xml_attr(old_pane, "pane")[[1]]["activePane"] else NA
  if (is.na(old_active)) old_active <- "topLeft"

  sels <- xml_attr(xml_node(sv, "sheetView", "selection"), "selection")
  sel_panes <- vapply(sels, function(a) if (is.na(a["pane"])) "topLeft" else a[["pane"]], "")
  a <- sels[sel_panes == old_active]
  if (length(a) && !is.na(a[[1]]["activeCell"])) {
    a <- a[[1]]
    a <- c(pane = new_attr[["activePane"]], a[names(a) != "pane"])
    selection <- xml_node_create("selection", xml_attributes = a)
  }

  keep <- character()
  for (nm in setdiff(unique(xml_node_name(sv, "sheetView")), c("pane", "selection"))) {
    nodes <- xml_node(sv, "sheetView", nm)
    if (nm == "pivotSelection")
      nodes <- nodes[vapply(xml_attr(nodes, nm), function(a) is.na(a["pane"]), NA)]
    keep <- c(keep, nodes)
  }

  paste0(c(pane, selection, keep), collapse = "")
}

#' Remove frozen pane XML nodes from a worksheet's freezePane vector
#' @param fp Character vector stored in `wbWorksheet$freezePane`
#' @return Updated character vector
#' @noRd
unfreeze_pane_xml <- function(fp) {
  if (!length(fp) || all(!nzchar(fp))) return(fp)

  sv <- xml_node_create("sheetView", xml_children = fp)
  sv2 <- unfreeze_sheet_view_xml(sv)
  if (identical(sv2, sv)) return(fp)

  xml_nams <- unique(xml_node_name(sv2, "sheetView"))
  if (!length(xml_nams)) {
    character()
  } else {
    ordered <- c(intersect(c("pane", "selection", "pivotSelection"), xml_nams), setdiff(xml_nams, c("pane", "selection", "pivotSelection")))
    paste0(
      vapply(
        ordered,
        function(x) paste(xml_node(sv2, "sheetView", x), collapse = ""),
        NA_character_
      ),
      collapse = ""
    )
  }
}

#' Remove frozen pane XML nodes from a worksheet's sheetViews XML
#' @param sheet_views Character vector stored in `wbWorksheet$sheetViews`
#' @return Updated character vector
#' @noRd
unfreeze_sheet_views_xml <- function(sheet_views) {
  if (!length(sheet_views) || all(!nzchar(sheet_views))) return(sheet_views)

  views <- xml_node(sheet_views, "sheetViews", "sheetView")
  if (!length(views)) return(sheet_views)

  updated <- vapply(views, unfreeze_sheet_view_xml, character(1), USE.NAMES = FALSE)
  if (identical(updated, views)) return(sheet_views)

  all_nams <- unique(xml_node_name(sheet_views, "sheetViews"))
  other_nams <- setdiff(all_nams, "sheetView")
  other_children <- unlist(
    lapply(other_nams, function(nm) xml_node(sheet_views, "sheetViews", nm)),
    use.names = FALSE
  )

  out <- sheet_views
  for (nm in all_nams) {
    out <- xml_rm_child(out, xml_child = nm)
  }
  xml_add_child(out, xml_child = paste0(c(updated, other_children), collapse = ""))
}

#' Remove frozen panes from both freezePane and sheetViews on a worksheet
#' @param ws A `wbWorksheet` R6 object
#' @return NULL cleanly via reference mutation
#' @noRd
wb_unfreeze_worksheet_pane <- function(ws) {
  ws$freezePane <- unfreeze_pane_xml(ws$freezePane)
  ws$sheetViews <- unfreeze_sheet_views_xml(ws$sheetViews)
  invisible(NULL)
}

#' Add the checkbox extension to a cell xf
#' @param xf An `xf` node
#' @param i Index into the `MappedFeaturePropertyBags` of the feature property bag
#' @return The `xf` node with the `xfComplement` extension
#' @noRd
xf_set_checkbox <- function(xf, i) {
  z <- read_xf(read_xml(xf))
  exts <- xf_ext_nodes(z$extLst)
  exts <- c(
    exts[!grepl(checkbox_ext_uri, exts, fixed = TRUE)],
    sprintf(
      '<ext uri="%s" xmlns:xfpb="%s"><xfpb:xfComplement i="%s"/></ext>',
      checkbox_ext_uri, feature_property_bag_ns, i
    )
  )
  z$extLst <- xml_node_create("extLst", xml_children = exts)
  write_xf(z)
}

#' Remove the checkbox extension from a cell xf
#' @param xf An `xf` node
#' @return The `xf` node without the `xfComplement` extension
#' @noRd
xf_remove_checkbox <- function(xf) {
  z <- read_xf(read_xml(xf))
  exts <- xf_ext_nodes(z$extLst)
  exts <- exts[!grepl(checkbox_ext_uri, exts, fixed = TRUE)]
  z$extLst <- if (length(exts)) xml_node_create("extLst", xml_children = exts) else ""
  write_xf(z)
}

#' Find an existing xf that only differs in the order of its attributes
#'
#' Excel and openxlsx2 write the attributes of an `xf` in a different order, so
#' an xf from a loaded file is not found by comparing strings.
#' @param cell_xfs The `cellXfs` of the styles manager
#' @param xf An `xf` node
#' @return The matching xf of `cell_xfs`, or `xf` if there is none
#' @noRd
xf_match_existing <- function(cell_xfs, xf) {
  canonical <- vapply(cell_xfs, function(x) write_xf(read_xf(read_xml(x))), "", USE.NAMES = FALSE)
  found <- match(xf, canonical)
  if (is.na(found)) xf else cell_xfs[[found]]
}

xf_ext_nodes <- function(ext_lst) {
  if (length(ext_lst) && nzchar(ext_lst)) xml_node(ext_lst, "extLst", "ext") else character()
}

checkbox_ext_uri <- "{C7286773-470A-42A8-94C5-96B5CB345126}"
feature_property_bag_ns <- "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"

#' Find or create the checkbox chain in a feature property bag
#'
#' Bags refer to each other by their position in the part. An `xfComplement`
#' index points into the list of mapped bags of the `XFComplements` bag, from
#' there to an `XFComplement`, an `XFControls` and finally a `Checkbox` bag.
#' An existing chain is reused. Otherwise the missing bags are appended, so
#' that all bags already in the part keep their position.
#' @param x The feature property bag xml, or `NULL`
#' @return A list with the (possibly extended) xml `x` and the index `i`
#' @noRd
feature_property_bag_checkbox <- function(x) {
  if (!length(x) || !nzchar(x)) {
    x <- sprintf('<FeaturePropertyBags xmlns="%s"/>', feature_property_bag_ns)
  }

  bags  <- xml_node(x, "FeaturePropertyBags", "bag")
  types <- vapply(bags, bag_attr, "", "type", USE.NAMES = FALSE)

  # bag id for a key, NA if there is none
  bag_id <- function(bag, k) {
    ids <- xml_value(bag, "bag", "bagId")
    ks  <- vapply(xml_attr(bag, "bag", "bagId"), function(a) if ("k" %in% names(a)) a[["k"]] else "", "")
    ids <- as.integer(ids[ks == k])
    if (length(ids)) ids[[1]] else NA_integer_
  }
  has_type <- function(id, type) !is.na(id) && id < length(bags) && identical(types[id + 1L], type)

  is_checkbox <- function(id) {
    if (!has_type(id, "XFComplement")) return(FALSE)
    controls <- bag_id(bags[id + 1L], "XFControls")
    if (!has_type(controls, "XFControls")) return(FALSE)
    has_type(bag_id(bags[controls + 1L], "CellControl"), "Checkbox")
  }

  mapper <- which(types == "XFComplements")[1]
  mapped <- if (is.na(mapper)) integer() else as.integer(xml_value(bags[mapper], "bag", "a", "bagId"))

  found <- which(vapply(mapped, is_checkbox, NA))
  if (length(found)) return(list(xml = x, i = found[[1]] - 1L))

  n <- length(bags)
  new_bags <- c(
    '<bag type="Checkbox"/>',
    sprintf('<bag type="XFControls"><bagId k="CellControl">%s</bagId></bag>', n),
    sprintf('<bag type="XFComplement"><bagId k="XFControls">%s</bagId></bag>', n + 1L)
  )
  complement <- n + 2L

  if (is.na(mapper)) {
    new_bags <- c(new_bags, sprintf(
      '<bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>%s</bagId></a></bag>',
      complement
    ))
  } else {
    bags[mapper] <- xml_add_child(
      bags[mapper], sprintf("<bagId>%s</bagId>", complement), level = "a"
    )
  }

  x <- xml_node_create(
    "FeaturePropertyBags",
    xml_children   = c(bags, new_bags),
    xml_attributes = xml_attr(x, "FeaturePropertyBags")[[1]]
  )

  list(xml = x, i = length(mapped))
}

bag_attr <- function(bag, name) {
  a <- xml_attr(bag, "bag")[[1]]
  if (name %in% names(a)) a[[name]] else NA_character_
}

#' Add cell or value metadata to the metadata part
#'
#' Cells refer with `cm` or `vm` to the one-based position of a `bk` in
#' `cellMetadata` or `valueMetadata`. The `rc` in there holds the one-based
#' position `t` of the metadata type and the zero-based position `v` in the
#' `futureMetadata` of this type. Nodes already in the part keep their position.
#' @param metadata The metadata xml, or `NULL`
#' @param type `"XLDAPR"` (dynamic arrays, cell metadata) or `"XLRICHVALUE"`
#'   (rich values, value metadata)
#' @param ext A character vector of `ext` nodes, each gets its own metadata record
#' @return A list with the metadata `xml` and the `id` for `cm` or `vm`
#' @noRd
metadata_add <- function(metadata, type, ext) {

  is_cell <- type == "XLDAPR"

  if (length(metadata) == 0) {
    metadata <- '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>'
  }

  root_attr <- xml_attr(metadata, "metadata")[[1]]
  if (is_cell) {
    root_attr[["xmlns:xda"]] <- "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"
  } else {
    root_attr[["xmlns:xlrd"]] <- "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"
  }

  # the order is fixed by the schema
  children <- c(
    "metadataTypes", "metadataStrings", "mdxMetadata", "futureMetadata",
    "cellMetadata", "valueMetadata", "extLst"
  )
  nodes <- lapply(children, function(x) xml_node(metadata, "metadata", x))
  names(nodes) <- children

  types <- xml_node(nodes$metadataTypes, "metadataTypes", "metadataType")
  t <- match(type, rbindlist(xml_attr(types, "metadataType"))$name)
  if (is.na(t)) {
    type_attr <- c(
      name = type, minSupportedVersion = "120000", copy = "1", pasteAll = "1",
      pasteValues = "1", merge = "1", splitFirst = "1", rowColShift = "1",
      clearFormats = "1", clearComments = "1", assign = "1", coerce = "1"
    )
    if (is_cell) type_attr[["cellMeta"]] <- "1"
    types <- c(types, xml_node_create("metadataType", xml_attributes = type_attr))
    t <- length(types)
    nodes$metadataTypes <- xml_node_create(
      "metadataTypes",
      xml_children   = types,
      xml_attributes = c(count = as_xml_attr(length(types)))
    )
  }

  future <- match(type, rbindlist(xml_attr(nodes$futureMetadata, "futureMetadata"))$name)
  if (is.na(future)) {
    future <- length(nodes$futureMetadata) + 1L
    nodes$futureMetadata[future] <- "<futureMetadata/>"
  }
  new_bks <- sprintf("<bk><extLst>%s</extLst></bk>", ext)
  bks     <- xml_node(nodes$futureMetadata[future], "futureMetadata", "bk")
  bks     <- c(bks, setdiff(new_bks, bks))
  nodes$futureMetadata[future] <- xml_node_create(
    "futureMetadata",
    xml_children   = c(bks, xml_node(nodes$futureMetadata[future], "futureMetadata", "extLst")),
    xml_attributes = c(name = type, count = as_xml_attr(length(bks)))
  )

  slot    <- if (is_cell) "cellMetadata" else "valueMetadata"
  records <- xml_node(nodes[[slot]], slot, "bk")
  id      <- length(records) + seq_along(ext)
  records <- c(records, sprintf('<bk><rc t="%s" v="%s"/></bk>', t, match(new_bks, bks) - 1L))
  nodes[[slot]] <- xml_node_create(
    slot,
    xml_children   = records,
    xml_attributes = c(count = as_xml_attr(length(records)))
  )

  list(
    xml = xml_node_create(
      "metadata",
      xml_children   = unlist(nodes, use.names = FALSE),
      xml_attributes = root_attr
    ),
    id = as_xml_attr(id)
  )
}

#' Add images to the rich data parts
#'
#' A rich value `rv` refers with `s` to its structure and has a `v` for each key
#' of this structure. For a local image the first is the zero-based position of
#' a `rel` in the rich value relationships, which has the relationship id of the
#' image. Nodes already in the parts keep their position.
#' @param rich_data The `richData` data frame of the workbook, or `NULL`
#' @param targets Names of the media files
#' @param image Index into `targets`, for each rich value
#' @param alt_text Alternative text or `""`, for each rich value
#' @return A list with the `rich_data` and the zero-based `id` of the rich values
#' @noRd
rich_data_add_images <- function(rich_data, targets, image, alt_text) {

  ns <- "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"

  if (is.null(rich_data)) {
    rich_data <- data.frame(
      rdarray          = "",
      richValueRel     = "",
      richValueRelrels = "",
      rdrichvalue      = "",
      rdrichvaluestr   = "",
      rdRichValueTypes = "",
      rdValWebImg      = "",
      rdValWebImgrels  = "",
      rdpropertybag    = "",
      rdpropertybagStr = "",
      richStyles       = "",
      stringsAsFactors = FALSE
    )
  }
  if (rich_data$richValueRel == "") {
    rich_data$richValueRel <- paste0(
      '<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" ',
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
    )
  }
  if (rich_data$richValueRelrels == "") {
    rich_data$richValueRelrels <- '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
  }
  if (rich_data$rdrichvalue == "") {
    rich_data$rdrichvalue <- sprintf('<rvData xmlns="%s"/>', ns)
  }
  if (rich_data$rdrichvaluestr == "") {
    rich_data$rdrichvaluestr <- sprintf('<rvStructures xmlns="%s"/>', ns)
  }
  if (rich_data$rdRichValueTypes == "") {
    keys <- c(
      "_Self", "_DisplayString", "_Flags", "_Format", "_SubLabel", "_Attribution",
      "_Icon", "_Display", "_CanonicalPropertyNames", "_ClassificationId"
    )
    flags <- rep('<flag name="ExcludeFromCalcComparison" value="1"/>', length(keys))
    flags[1] <- paste0('<flag name="ExcludeFromFile" value="1"/>', flags[1])
    rich_data$rdRichValueTypes <- sprintf(
      '<rvTypesInfo xmlns="%s2"><global><keyFlags>%s</keyFlags></global></rvTypesInfo>',
      ns, paste0(sprintf('<key name="%s">%s</key>', keys, flags), collapse = "")
    )
  }

  # relationships
  rels   <- xml_node(rich_data$richValueRelrels, "Relationships", "Relationship")
  n_rel  <- length(xml_node(rich_data$richValueRel, "richValueRels", "rel"))
  first  <- cdigit(get_next_id(rels), as_integer = TRUE)
  rel_id <- first + seq_along(targets) - 1L
  rich_data$richValueRelrels <- xml_add_child(
    rich_data$richValueRelrels,
    sprintf(
      '<Relationship Id="rId%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/%s"/>',
      rel_id, targets
    )
  )
  rel_nodes <- c(
    xml_node(rich_data$richValueRel, "richValueRels", "rel"),
    sprintf('<rel r:id="rId%s"/>', rel_id),
    xml_node(rich_data$richValueRel, "richValueRels", "extLst")
  )
  rich_data$richValueRel <- xml_node_create(
    "richValueRels",
    xml_children   = rel_nodes,
    xml_attributes = xml_attr(rich_data$richValueRel, "richValueRels")[[1]]
  )

  # structures
  structures <- c(
    '<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s>',
    '<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/><k n="Text" t="s"/></s>'
  )
  needed   <- structures[ifelse(alt_text == "", 1L, 2L)]
  str_node <- xml_node(rich_data$rdrichvaluestr, "rvStructures", "s")
  str_node <- c(str_node, setdiff(needed, str_node))
  str_attr <- xml_attr(rich_data$rdrichvaluestr, "rvStructures")[[1]]
  str_attr[["count"]] <- as_xml_attr(length(str_node))
  rich_data$rdrichvaluestr <- xml_node_create(
    "rvStructures",
    xml_children   = c(str_node, xml_node(rich_data$rdrichvaluestr, "rvStructures", "extLst")),
    xml_attributes = str_attr
  )

  # values, a CalcOrigin of 5 is an image stored in a cell without formula
  text <- ifelse(alt_text == "", "", sprintf("<v>%s</v>", replace_legal_chars(alt_text)))
  rv   <- xml_node(rich_data$rdrichvalue, "rvData", "rv")
  id   <- length(rv) + seq_along(image) - 1L
  rv   <- c(
    rv,
    sprintf(
      '<rv s="%s"><v>%s</v><v>5</v>%s</rv>',
      match(needed, str_node) - 1L, n_rel + image - 1L, text
    )
  )
  rv_attr <- xml_attr(rich_data$rdrichvalue, "rvData")[[1]]
  rv_attr[["count"]] <- as_xml_attr(length(rv))
  rich_data$rdrichvalue <- xml_node_create(
    "rvData",
    xml_children   = c(rv, xml_node(rich_data$rdrichvalue, "rvData", "extLst")),
    xml_attributes = rv_attr
  )

  list(rich_data = rich_data, id = id)
}
