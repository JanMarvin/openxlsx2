#' R6 class for a Workbook Comments
#'
#' A comment
#'
#' @noRd
wbComment <- R6::R6Class(
  "wbComment",

  public = list(
    #' @field text Comment text
    text = character(),

    #' @field author The comment author
    author = character(),

    #' @field style A style for the comment
    style = character(),

    #' @field visible `logical`, if `FALSE` is not visible
    visible = TRUE,

    # TODO what unit is width/height?
    #' @field width Width of the comment in ... units
    width = 2,

    #' @field height Height of comment in ... units
    height = 4,

    #' @description
    #' Creates a new `wbComment` object
    #' @param text Comment text
    #' @param author The comment author
    #' @param style A style for the comment
    #' @param visible `logical`, if `FALSE` is not visible
    #' @param width Width of the comment in ... units
    #' @param height Height of comment in ... units
    #' @return a `wbComment` object
    initialize = function(text, author, style, visible, width, height) {
      self$text    <- text
      self$author  <- author
      self$style   <- style
      self$visible <- visible
      self$width   <- width
      self$height  <- height
      invisible(self)
    },

    #' @description
    #' Prints the object
    #' @returns The `wbComment` object, invisibly; called for its side effects
    print = function() {
      showText <- c(
        sprintf("Author: %s\n", self$author),
        sprintf("Text:\n %s\n\n", paste(as.character(self$text), collapse = ""))
      )

      s <- self$style

      if (!inherits(self$style, "character"))
        stop("style must be a character string: something like <font>...</font>")

      styleShow <- "Style:\n"
      for (i in seq_along(s)) {
        styleShow <- c(
          styleShow,
          sprintf("Font name: %s\n", unlist(xml_attr(s[[i]], "font", "rFont"), use.names = FALSE)), ## Font name
          sprintf("Font size: %s\n", unlist(xml_attr(s[[i]], "font", "sz"), use.names = FALSE)), ## Font size
          sprintf("Font color: %s\n", gsub("^FF", "#", unlist(xml_attr(s[[i]], "font", "color"), use.names = FALSE))) ## Font color
        )
      }

      cat(showText, styleShow, sep = "")
      invisible(self)
    }
  )
)
# Comment creation wrappers ----------------------------------------------------------------

# TODO wb_comment() should leverage wbComment$new() more

#' Helper to create a comment object
#'
#' Creates a `wbComment` object. Use with [wb_add_comment()] to add to a worksheet location.
#'
#' @param text Comment text. Character vector or a [fmt_txt()] string.
#' @param author Author of comment. A string. By default, will look at `options("openxlsx2.creator")`.
#'   Otherwise, will check the system username.
#' @param style A Style object or list of style objects the same length as comment vector.
#' @param visible Is comment visible? Default: `FALSE`.
#' @param width Textbox integer width in number of cells
#' @param height Textbox integer height in number of cells
#'
#' @return A `wbComment` object
#' @export
#' @examples
#' wb <- wb_workbook()
#' wb$add_worksheet("Sheet 1")
#'
#' # write comment without author
#' c1 <- wb_comment(text = "this is a comment", author = "", visible = TRUE)
#' wb$add_comment(dims = "B10", comment = c1)
#'
#' # Write another comment with author information
#' c2 <- wb_comment(text = "this is another comment", author = "Marco Polo")
#' wb$add_comment(sheet = 1, dims = "C10", comment = c2)
#'
#' # write a styled comment with system author
#' s1 <- create_font(b = "true", color = wb_color(hex = "FFFF0000"), sz = "12")
#' s2 <- create_font(color = wb_color(hex = "FF000000"), sz = "9")
#' c3 <- wb_comment(text = c("This Part Bold red\n\n", "This part black"), style = c(s1, s2))
#'
#' wb$add_comment(sheet = 1, dims = wb_dims(3, 6), comment = c3)
wb_comment <- function(
    text    = NULL,
    style   = NULL,
    visible = FALSE,
    author  = getOption("openxlsx2.creator"),
    width   = 2,
    height  = 4
) {
  # Code copied from the wbWorkbook
  author <- author %||% Sys.getenv("USERNAME", unset = Sys.getenv("USER"))
  text <- text %||% ""
  assert_class(author, "character")
  assert_class(text, "character")
  assert_class(width, c("numeric", "integer"))
  assert_class(height, c("numeric", "integer"))
  assert_class(visible, "logical")

  if (length(visible) > 1) stop("visible must be a single logical")
  if (length(author) > 1)  stop("author) must be a single character")
  if (length(width) > 1)   stop("width must be a single integer")
  if (length(height) > 1)  stop("height must be a single integer")

  width  <- round(width)
  height <- round(height)

  if (is.null(style)) {
    style <- create_font()
  }

  # one style per text element, a single style is used for all elements
  if (!inherits(text, "fmt_txt") && length(style) != length(text)) {
    if (length(style) != 1L) {
      stop("`style` must be of length one or of the same length as `text`.", call. = FALSE)
    }
    style <- rep(style, length(text))
  }

  # if text was created using fmt_txt()
  if (inherits(text, "fmt_txt")) {
    text  <- text
    style <- ""
  } else {
    text <- replace_legal_chars(text)
  }

  author <- replace_legal_chars(author)
  if (author != "") {
    # if author is provided, we write additional lines with the author name as well as an empty line
    text <- c(paste0(author, ":"), "\n", text)
    style <- c(
      # default node consist of these two styles for the author name and the empty line.
      # values are default in MS365
      '<rPr><b/><sz val=\"10\"/><color rgb=\"FF000000\"/><rFont val=\"Tahoma\"/><family val=\"2\"/></rPr>',
      '<rPr><sz val=\"10\"/><color rgb=\"FF000000\"/><rFont val=\"Tahoma\"/><family val=\"2\"/></rPr>',
      style
    )
  }

  # rPr font attributes are slightly different compared to the default
  df_font <- read_font(read_xml(style))
  df_font$name <- gsub("^<name", "^<rFont", df_font$name)
  # the child order spreadsheet software expects (MS-OI29500, Part 1 18.4.7)
  sel <- c(
    "b", "i", "strike", "condense", "extend", "outline", "shadow", "u",
    "vertAlign", "sz", "color", "name", "family", "charset", "scheme"
  )
  style <- write_font(df_font[sel])

  invisible(wbComment$new(text = text, author = author, style = style, width = width, height = height, visible = visible))
}

do_write_comment <- function(
    wb,
    sheet,
    col     = NULL,
    row     = NULL,
    comment,
    dims    = rowcol_to_dim(row, col),
    color   = NULL,
    file    = NULL
  ) {

  # TODO add as method: wbWorkbook$addComment(); add param for replace?
  assert_workbook(wb)
  assert_comment(comment)

  # FIXME this should be replaced with fmt_txt()
  if (is.null(comment$style)) {
    rPr <- create_font()
  } else {
    rPr <- comment$style
  }

  rPr <- gsub("font>", "rPr>", rPr)
  rPr <- gsub("font/>", "rPr/>", rPr)
  sheet <- wb$.__enclos_env__$private$get_sheet_index(sheet)

  if (!is.null(dims)) {
    ref <- dims
    rc  <- lapply(ref, dims_to_rowcol)
    col <- col2int(unlist(lapply(rc, "[[", "col")))
    row <- as.integer(unlist(lapply(rc, "[[", "row")))
    if (length(col) != length(ref) || length(row) != length(ref)) {
      stop("each element of `dims` must be a single cell like \"A1\".", call. = FALSE)
    }
  } else {
    if (!is.numeric(col)) {
      col <- col2int(col)
    }
    ref <- paste0(int2col(col), row)
  }

  # an image fill needs its own relationship per shape
  if (!is.null(file) && length(ref) > 1L) {
    for (cell in ref) {
      do_write_comment(wb, sheet, comment = comment, dims = cell, color = color, file = file)
    }
    return(invisible(wb))
  }

  cd <- genClientData(col, row, visible = comment$visible, height = comment$height, width = comment$width)
  comment_list <- lapply(seq_along(ref), function(i) {
    list(
      "ref" = ref[i],
      "author" = comment$author,
      "comment" = comment$text,
      "style" = rPr,
      "clientData" = cd[i]
    )
  })

  # guard against integer(0) which is returned if no comment is found
  iterator <- function(x) {
    assert_class(x, "integer")
    if (length(x) == 0) x <- 0
    max(x) + 1
  }

  # check if relationships for this sheet already has comment entry and get next free rId
  if (length(wb$worksheets_rels[[sheet]]) == 0) wb$worksheets_rels[[sheet]] <- genBaseSheetRels(sheet)

  next_rid <- 1
  next_id  <- wb$worksheets[[sheet]]$relships$comments

  if (!all(identical(wb$worksheets_rels[[sheet]], character()))) {
    rels     <- rbindlist(xml_attr(wb$worksheets_rels[[sheet]], "Relationship"))
    rels$typ <- basename(rels$Type)
    rels$id  <- cdigit(rels$Id, as_integer = TRUE)
    next_rid <- iterator(rels$id)
  }

  id <- 1025L + sum(lengths(wb$comments)) + seq_along(ref) - 1L

  fillcolor <- color %||% "#ffffe1"
  # looks like vml accepts only "#RGB" and not "ARGB"
  if (is_wbColour(fillcolor)) {
    if (names(fillcolor) != "rgb") {
      # actually there are more colors like: "lime [11]" and
      # "infoBackground [80]" (the default). But no clue how
      # these are created.
      stop("fillcolor needs to be an RGB color")
    }

    fillcolor <- paste0("#", substr(fillcolor, 3, 8))
  }

  rID <- NULL
  if (!is.null(file)) {
    vml_id <- wb$worksheets[[sheet]]$relships$vmlDrawing
    wb$.__enclos_env__$private$add_media(file = file)
    file <- names(wb$media)[length(wb$media)]
    rID <- "rId1"
    if (length(vml_id)) { # continue rId indexing
      # not every vml drawing has relationships
      wb$vml_rels <- c(wb$vml_rels, rep_len(list(NULL), max(0L, vml_id - length(wb$vml_rels))))
      vml_rels <- wb$vml_rels[[vml_id]]
      vml_rels <- vml_rels[nzchar(vml_rels)]
      wb$vml_rels[[vml_id]] <- as.character(vml_rels)
      rID <- get_next_id(vml_rels)
    }

    vml_relship <- sprintf(
      '<Relationship Id="%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/%s"/>',
      rID,
      file
    )
  }


  # create new commment vml
  vml_shape  <- vapply(seq_along(ref), function(i) genBaseShapeVML(cd[i], id[i], fillcolor, rID), NA_character_)
  vml_shape  <- read_xml(vml_shape, pointer = FALSE)
  vml_layout <- '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>'
  vml_type   <- '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>'
  vml_xml    <- paste0(vml_shape, vml_layout, vml_type)

  # if this sheet has no comment entry in relationships, add a new relationship
  # 1) to Content_Types
  # 2) to worksheets_rels
  if (length(wb$worksheets[[sheet]]$relships$comments) == 0) {
    # comments and vml drawing share the number, it must be unused in both
    next_id <- max(length(wb$comments), length(wb$vml)) + 1L

    wb$Content_Types <- c(
      wb$Content_Types,
      sprintf(
        '<Override PartName="/xl/comments%s.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>',
        next_id
      )
    )

    wb$worksheets[[sheet]]$relships$comments <- next_id

    # check if we have a vmlDrawing attached to the worksheet
    # if no) create one
    # if yes) update it
    if (length(wb$worksheets[[sheet]]$relships$vmlDrawing) == 0) {

      wb$worksheets_rels[[sheet]] <- c(
        wb$worksheets_rels[[sheet]],
        sprintf(
          '<Relationship Id="rId%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing%s.vml"/>',
          next_rid,
          next_id
        )
      )

      ## create vml for output
      vml_xml <-  xml_node_create(
        xml_name = "xml",
        xml_attributes = c(
          `xmlns:v` = "urn:schemas-microsoft-com:vml",
          `xmlns:o` = "urn:schemas-microsoft-com:office:office",
          `xmlns:x` = "urn:schemas-microsoft-com:office:excel"
        ),
        xml_children = vml_xml
      )
      wb$vml <- c(wb$vml, rep_len(list(""), next_id - length(wb$vml)))
      wb$vml[[next_id]] <- vml_xml

      wb$worksheets[[sheet]]$relships$vmlDrawing <- next_id
      if (!is.null(rID)) {
        wb$vml_rels <- c(wb$vml_rels, rep_len(list(NULL), max(0L, next_id - length(wb$vml_rels))))
        wb$vml_rels[[next_id]] <- vml_relship
      }
      # TODO hardcoded 2. Marvin fears that this is not good enough
      wb$worksheets[[sheet]]$legacyDrawing <- sprintf('<legacyDrawing r:id="rId%s"/>', next_rid)

      next_rid <- next_rid + 1
    } else {
      vml_id  <- wb$worksheets[[sheet]]$relships$vmlDrawing
      vml_old <- wb$vml[[vml_id]]
      vml_add <- vml_shape
      if (!grepl('<o:idmap v:ext="edit" data="1"/>', vml_old, fixed = TRUE)) vml_add <- paste0(vml_add, vml_layout)
      if (!grepl('id="_x0000_t202"', vml_old, fixed = TRUE)) vml_add <- paste0(vml_add, vml_type)
      vml_end <- stri_locate_last_fixed(vml_old, "</xml>")[1, "start"]
      if (is.na(vml_end)) {
        wb$vml[[vml_id]] <- xml_add_child(vml_old, vml_add)
      } else {
        wb$vml[[vml_id]] <- stri_sub_replace(vml_old, vml_end, vml_end - 1L, value = vml_add)
      }
      if (!is.null(rID)) {
        wb$vml_rels[[vml_id]] <- append(
          wb$vml_rels[[vml_id]],
          vml_relship
        )
      }
    }

    wb$worksheets_rels[[sheet]] <- c(
      wb$worksheets_rels[[sheet]],
      sprintf(
        '<Relationship Id="rId%s" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments%s.xml"/>',
        next_rid,
        next_id
      )
    )
  } else {
    vml_id  <- wb$worksheets[[sheet]]$relships$vmlDrawing
    vml_old <- wb$vml[[vml_id]]
    vml_add <- vml_shape
    if (!grepl('<o:idmap v:ext="edit" data="1"/>', vml_old, fixed = TRUE)) vml_add <- paste0(vml_add, vml_layout)
    if (!grepl('id="_x0000_t202"', vml_old, fixed = TRUE)) vml_add <- paste0(vml_add, vml_type)
    vml_end <- stri_locate_last_fixed(vml_old, "</xml>")[1, "start"]
    if (is.na(vml_end)) {
      wb$vml[[vml_id]] <- xml_add_child(vml_old, vml_add)
    } else {
      wb$vml[[vml_id]] <- stri_sub_replace(vml_old, vml_end, vml_end - 1L, value = vml_add)
    }
      if (!is.null(rID)) {
        wb$vml_rels[[vml_id]] <- append(
          wb$vml_rels[[vml_id]],
          vml_relship
        )
      }
  }

  cmmnt_id <- wb$worksheets[[sheet]]$relships$comments

  if (length(wb$comments) < cmmnt_id) {
    wb$comments <- c(wb$comments, rep_len(list(""), cmmnt_id - length(wb$comments)))
    wb$comments[[cmmnt_id]] <- NA
  }

  if (all(is.na(wb$comments[[cmmnt_id]]))) {
    previous_comment <- NULL
  } else {
    previous_comment <- wb$comments[[cmmnt_id]]
  }

  wb$comments[[cmmnt_id]] <- c(previous_comment, comment_list)

  invisible(wb)
}

# Comments are embedded in vml code. Unfortunately not only comments, but
# other shapes as well. Therefore we have to identify comments in vml and
# cannot remove the vml file entirely.
# Comments are assumed to be type t202. They can share a o:shapelayout and
# a v.shapetype. We have to remove these only if no comment is left. Next
# we can remove the shape that matches the dims. If nothing remains in vml
# return an empty list.
vml_rm_note <- function(x, dims) {

  xnms <- xml_node_name(x, "xml")
  stopifnot(xnms %in% c("v:shape", "o:shapelayout", "v:shapetype"))

  # FIXME openxlsx2 blows up shapetype and shapelayout, this should be avoided
  dedup <- function(x, xml_nam) {
    dups <- which(duplicated(xml_node(x, "xml", xml_nam)))
    if (length(dups)) {
      for (i in rev(dups)) {
        x <- xml_rm_child(
          x, xml_child = xml_nam, which = i
        )
      }
    }
    x
  }

  x <- dedup(x, "v:shapetype")
  x <- dedup(x, "o:shapelayout")

  shapetype <- rbindlist(xml_attr(x, "xml", "v:shapetype"))

  shps <- xml_node(x, c("xml", "v:shape"))

  shapes <- rbindlist(xml_attr(shps, "v:shape"))
  # only comments have a cell, other shapes such as form controls have none
  is_note <- which(shapes$type == "#_x0000_t202")
  rows <- xml_value(shps[is_note], c("v:shape", "x:ClientData", "x:Row"))
  cols <- xml_value(shps[is_note], c("v:shape", "x:ClientData", "x:Column"))
  shapes$dims <- rep_len(NA_character_, nrow(shapes))
  shapes$dims[is_note] <- paste0(
    int2col(as.numeric(cols) + 1),
    as.numeric(rows) + 1
  )

  sel <- which(shapes$dims %in% dims)
  if (length(sel) == 0) {
    warning("no comment to remove in cell ", paste(dims, collapse = ", "), call. = FALSE)
    return(x)
  }

  for (cell in unique(dims[!dims %in% shapes$dims[sel]])) {
    warning("no comment to remove in cell ", cell, call. = FALSE)
  }

  # parse once and remove from the last to the first shape, so the remaining
  # indices stay valid. only the final removal serializes the vml again
  sel <- rev(sel)
  x <- read_xml(x)
  for (i in sel[-length(sel)]) {
    x <- xml_rm_child(x, xml_child = "v:shape", which = i, pointer = TRUE)
  }
  x <- xml_rm_child(x, xml_child = "v:shape", which = sel[length(sel)])

  # if no comment is left, remove the comment shapetype
  if (nrow(shapes[-sel, ]) == 0) {
    sel <- which(shapetype$id == "_x0000_t202")

    x <- xml_rm_child(
      x, xml_child = "v:shapetype", which = sel
    )
  }

  # if only the shapelayout is left, vml is empty
  xnam <- xml_node_name(x, "xml")
  if (length(xnam) == 0 || (length(xnam) == 1L &&  xnam == "o:shapelayout")) {
    x <- list()
  }

  x
}

do_remove_comment <- function(
    wb,
    sheet,
    col        = NULL,
    row        = NULL,
    gridExpand = TRUE,
    dims       = NULL
) {
  # TODO add as method; wbWorkbook$remove_comment()
  assert_workbook(wb)

  sheet <- wb$.__enclos_env__$private$get_sheet_index(sheet)
  comment_id <- wb$worksheets[[sheet]]$relships$comments

  if (!is.null(col) && !is.null(row)) {
    # col2int checks for numeric
    col <- col2int(col)
    row <- as.integer(row)

    ## rows and cols need to be the same length
    if (gridExpand) {
      combs <- expand.grid(row, col)
      row <- combs[, 1]
      col <- combs[, 2]
    }

    if (length(row) != length(col)) {
      stop("Length of rows and cols must be equal.")
    }

    comb <- paste0(int2col(col), row)
  }

  if (!is.null(dims)) {
    comb <- unlist(dims_to_dataframe(dims, fill = TRUE))
  }

  if (length(comment_id) == 0) {
    warning("no comment to remove on sheet", call. = FALSE)
    return(invisible(wb))
  }

  refs <- sapply(wb$comments[[comment_id]], "[[", "ref")
  toKeep <- !refs %in% comb

  wb$comments[[comment_id]] <- wb$comments[[comment_id]][toKeep]

  # remove vml, a note per removed comment, dims can be a range
  vml_id <- wb$worksheets[[sheet]]$relships$vmlDrawing
  removed <- unlist(refs[!toKeep])
  if (length(removed)) {
    wb$vml[[vml_id]] <- vml_rm_note(wb$vml[[vml_id]], dims = unique(removed))
  } else {
    wb$vml[[vml_id]] <- vml_rm_note(wb$vml[[vml_id]], dims = dims)
  }

  # remove the images of the removed notes
  if (length(wb$vml_rels) >= vml_id && any(nzchar(wb$vml_rels[[vml_id]]))) {
    vml_rels <- rbindlist(xml_attr(wb$vml_rels[[vml_id]], "Relationship"))
    used     <- vapply(vml_rels$Id, function(x) any(grepl(paste0("\"", x, "\""), unlist(wb$vml[[vml_id]]), fixed = TRUE)), NA)
    wb$vml_rels[[vml_id]] <- if (any(used)) wb$vml_rels[[vml_id]][used] else ""

    others <- c(unlist(wb$worksheets_rels), unlist(wb$drawings_rels), unlist(wb$vml_rels), wb$charts$rels, wb$charts$relsEx, wb$richData$richValueRelrels)
    for (image in basename(vml_rels$Target[!used])) {
      if (!any(grepl(paste0("/", image, "\""), others, fixed = TRUE)))
        wb$media <- wb$media[names(wb$media) != image]
    }
  }

  # check if there are comments left on sheet
  if (length(wb$comments[[comment_id]]) == 0) {
    # blank parts are not written
    wb$comments[[comment_id]] <- ""
    wb$worksheets[[sheet]]$relships$comments <- integer()

    # remove it from wb$worksheets_rels[[sheet]]
    wb$worksheets_rels[[sheet]] <- wb$worksheets_rels[[sheet]][!grepl(sprintf("comments%s.xml\"", comment_id), wb$worksheets_rels[[sheet]], fixed = TRUE)]

    # remove it from wb$Content_Types
    wb$Content_Types <- wb$Content_Types[!grepl(sprintf("/xl/comments%s.xml\"", comment_id), wb$Content_Types, fixed = TRUE)]

    # remove vml if no longer needed
    if (identical(wb$vml[[vml_id]], list())) {
      wb$vml[[vml_id]] <- ""
      wb$worksheets_rels[[sheet]] <- wb$worksheets_rels[[sheet]][!grepl(sprintf("vmlDrawing%s.vml", vml_id), wb$worksheets_rels[[sheet]])]

      wb$worksheets[[sheet]]$relships$vmlDrawing <- integer()
      wb$worksheets[[sheet]]$legacyDrawing <- character() # could get the rel id from worksheets to be 100% sure
    }

    # endif
  }

  if (!any(nzchar(unlist(wb$comments))))
    wb$comments <- list()

  if (!any(nzchar(unlist(wb$vml)))) {
    wb$vml <- list()
    wb$vml_rels <- NULL
  }

} # void

as_fmt_txt <- function(x) {
  vapply(x, function(y) {
    ifelse(is_xml(y), si_to_txt(xml_node_create("si", xml_children = y)), y)
  },
  NA_character_
  )
}
