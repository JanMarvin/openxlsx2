test_that("stri_join handles NA and zero length input", {
  expect_equal(stri_join("a", NA_character_), NA_character_)
  expect_equal(stri_join(c("a", NA), collapse = ""), NA_character_)
  expect_equal(stri_join("a", character()), character())
  expect_equal(stri_join(c("a", "b"), 1:2, sep = "-"), c("a-1", "b-2"))
  expect_equal(stri_join("x", c(0.1, 1e5, NA), TRUE), c("x0.1TRUE", "x1e+05TRUE", NA))
  expect_equal(stri_join("x", NULL), character())
})

test_that("classed objects are converted with as.character()", {
  expect_equal(stri_join(factor(c("b", "a")), 1:2), c("b1", "a2"))
  expect_equal(stri_join("d", as.Date("2026-11-16")), "d2026-11-16")
  expect_equal(stri_detect_fixed(factor(c("ab", "cd")), "b"), c(TRUE, FALSE))
  expect_equal(stri_detect_fixed(c("ab", "cd"), factor("b")), c(TRUE, FALSE))
})

test_that("regex helpers", {
  expect_equal(stri_detect_regex(c("A1", NA, "1A"), "^[A-Z]+[0-9]+$"), c(TRUE, NA, FALSE))

  expect_equal(stri_replace_all_regex("ab", "(a)(b)", "<$2$1>"), "<ba>")
  expect_equal(stri_replace_all_regex("ab", "a", "\\$1"), "$1b")
  expect_error(stri_replace_all_regex("ab", "a", "$0"), "not supported")
  expect_equal(stri_replace_all_regex(character(), "a", "b"), character())
  expect_equal(stri_replace_all_regex(c("a", "b"), c("a", "b"), c("1", "2")), c("1", "2"))
  expect_equal(stri_replace_all_regex(c("ab", "ba"), c("a", "b"), c("1", "2"), vectorize_all = FALSE), c("12", "21"))

  expect_equal(
    stri_locate_all_regex("xyz", "[0-9]")[[1]],
    matrix(NA_integer_, 1L, 2L, dimnames = list(NULL, c("start", "end")))
  )
})

test_that("stri_replace_all_fixed", {
  expect_equal(stri_replace_all_fixed(c("a", "b"), c("a", "b"), c("1", "2")), c("1", "2"))
  expect_equal(stri_replace_all_fixed("ab", c("a", "b"), c("1", "2"), vectorize_all = FALSE), "12")
  expect_equal(stri_replace_all_fixed(character(), "a", "b"), character())

  # native encoded input without a match is returned as UTF-8
  x <- iconv("äx", "UTF-8", "latin1")
  res <- stri_replace_all_fixed(x, "y", "z")
  expect_equal(res, "äx")
  expect_equal(Encoding(res), "UTF-8")
})

test_that("stri_sub and stri_sub_replace", {
  expect_equal(stri_sub("abcdef", -3, -1), "def")
  expect_equal(stri_sub(c("abcdef", "xy"), c(2, -1), c(3, -1)), c("bc", "y"))
  expect_equal(stri_sub("abcdef", NA, 2), NA_character_)

  expect_equal(stri_sub_replace("abcdef", -2, -1, value = "X"), "abcdX")
  expect_equal(stri_sub_replace(c("abc", "xyz"), c(1, -1), c(1, -1), value = c("1", "2")), c("1bc", "xy2"))
  expect_equal(stri_sub_replace("abc", 10, 12, value = "X"), "abcX")
  expect_equal(stri_sub_replace(NA_character_, 1, 1, value = "X"), NA_character_)
  expect_equal(stri_sub_replace("abc", NA, 1, value = "X"), NA_character_)

  # all arguments are recycled to the longest, str included
  expect_equal(stri_sub_replace(c("abc", "def"), c(1, 2, 3), c(1, 2, 3), value = "X"), c("Xbc", "dXf", "abX"))
  expect_equal(stri_sub_replace(c("abc", "def"), 1, 1, value = c("X", "Y", "Z")), c("Xbc", "Yef", "Zbc"))
  expect_equal(stri_sub_replace("abc", c(1, 2), c(1, 2), value = "X"), c("Xbc", "aXc"))

  # characters above ASCII are counted as characters
  expect_equal(stri_sub_replace("äbc", 2, 1, value = "X"), "äXbc")
  expect_equal(stri_sub_replace("äbc", 2, 2, value = "X"), "äXc")

  expect_equal(stri_sub_replace_all("abc", integer(), integer(), character()), "abc")
})

test_that("stri_match_first_regex", {
  expect_equal(
    stri_match_first_regex(c("A1:B2", "C3", "x"), "([A-Z]+)([0-9]+)(:([A-Z]+)([0-9]+))?"),
    matrix(c("A1:B2", "C3", NA, "A", "C", NA, "1", "3", NA, ":B2", NA, NA, "B", NA, NA, "2", NA, NA), 3)
  )
  # a pattern without groups gives only the full match
  expect_equal(stri_match_first_regex(c("ab", "x", NA), "b"), matrix(c("b", NA, NA), 3))
})

test_that("stri_locate_last_fixed and stri_detect_fixed", {
  expect_equal(unname(stri_locate_last_fixed("a</x>b</x>c", "</x>")[1, ]), c(7L, 10L))
  expect_true(is.na(stri_locate_last_fixed("ab", "abc")[1, "start"]))
  expect_true(is.na(stri_locate_last_fixed("abc", "x")[1, "start"]))
  expect_true(is.na(stri_locate_last_fixed(NA_character_, "x")[1, "start"]))

  expect_equal(stri_detect_fixed(c("abc", NA, "x"), "b"), c(TRUE, NA, FALSE))
  expect_equal(stri_detect_fixed(character(), "b"), logical())
})

test_that("stri_unique and stri_pad_left", {
  x <- c(iconv("ä", "UTF-8", "latin1"), "ä", "a", NA, "a", NA)
  res <- stri_unique(x)
  expect_equal(res, c("ä", "a", NA))

  expect_equal(stri_pad_left(c("7", NA), 3, "0"), c("007", NA))
  expect_equal(stri_pad_left("7", NA_integer_, "0"), NA_character_)
  expect_equal(stri_pad_left(character(), 3, "0"), character())
})

test_that("stri_order", {
  expect_equal(stri_order(c("b", "a", "C")), c(3L, 2L, 1L))
  opts <- stri_opts_collator(numeric = TRUE)
  x <- c("a10", "a2", "a", "a2", "a02", NA, "a1")
  expect_equal(x[stri_order(x, opts_collator = opts)][1:3], c("a", "a1", "a2"))
  expect_true(is.na(x[stri_order(x, opts_collator = opts)][7]))
  expect_equal(stri_order(c("a", "a1"), opts_collator = opts), 1:2)
  expect_equal(stri_order(c("a1", "a"), opts_collator = opts), 2:1)
  expect_equal(stri_order(c("a1", "a1"), opts_collator = opts), 1:2)
})

test_that("stri_rand_strings", {
  expect_equal(stri_rand_strings(0, 3), character())
  expect_equal(nchar(stri_rand_strings(3, 4)), rep(4L, 3))
})

test_that("stri_read_lines", {
  f <- tempfile()
  on.exit(unlink(f))

  file.create(f)
  expect_equal(stri_read_lines(f), "")

  writeBin(c(as.raw(c(0xEF, 0xBB, 0xBF)), charToRaw("a\nb\n")), f)
  expect_equal(stri_read_lines(f), c("a", "b"))

  # readLines() removes the mark itself in a UTF-8 session. In any other
  # session it is still there and has to be removed here
  writeBin(c(as.raw(c(0xEF, 0xBB, 0xBF, 0xC3, 0xA4)), charToRaw("\nb\n")), f)
  old <- Sys.getlocale("LC_CTYPE")
  skip_if(identical(Sys.setlocale("LC_CTYPE", "C"), ""))
  on.exit(Sys.setlocale("LC_CTYPE", old), add = TRUE)
  res <- stri_read_lines(f)
  expect_equal(res, c("\u00e4", "b"))
  expect_equal(Encoding(res[1]), "UTF-8")
})

test_that("stri_escape_unicode and stri_unescape_unicode", {
  expect_equal(stri_escape_unicode("aä€\n"), "a\\u00e4\\u20ac\\n")
  expect_equal(stri_escape_unicode("\U0001F600"), "\\U0001f600")
  expect_equal(stri_escape_unicode(c("\"", NA)), c("\\\"", NA))

  expect_equal(stri_unescape_unicode("\\u20ac"), "€")
  expect_equal(stri_unescape_unicode("\\U0001F600"), "\U0001F600")
  expect_equal(stri_unescape_unicode("\\ud83d\\ude00"), "\U0001F600")
  expect_equal(stri_unescape_unicode("\\xe4"), "ä")
  expect_equal(stri_unescape_unicode("\\x{20ac}"), "€")
  expect_equal(stri_unescape_unicode("\\101"), "A")
  expect_equal(stri_unescape_unicode("\\cA"), "\001")
  expect_equal(stri_unescape_unicode("a\\tb\\n"), "a\tb\n")
  expect_equal(stri_unescape_unicode("\\q"), "q")
  expect_equal(stri_unescape_unicode(NA_character_), NA_character_)
  expect_equal(stri_unescape_unicode("abc"), "abc")

  expect_equal(stri_unescape_unicode("\\u"), NA_character_)
  expect_equal(stri_unescape_unicode("\\x"), NA_character_)
  expect_equal(stri_unescape_unicode("\\u00e"), NA_character_)
  expect_equal(stri_unescape_unicode("\\U00110000"), NA_character_)
  expect_equal(stri_unescape_unicode("a\\"), NA_character_)
  expect_error(stri_unescape_unicode("\\u0000"))
  expect_error(stri_unescape_unicode("\\ud800"))
})

test_that("matches in long non ASCII strings are found", {
  x <- paste0("\u00e4<b id=\"", 1:50, "\">\u20ac\U1F600</b>", collapse = "\n")
  Encoding(x) <- "UTF-8"

  expect_equal(stri_extract_all_regex(x, "id=\"\\K\\d+")[[1]], as.character(1:50))

  # matches with non ASCII characters, and non ASCII characters in the pattern
  expect_equal(stri_extract_all_regex(x, "[^>]+(?=</b>)")[[1]], rep("\u20ac\U1F600", 50))
  expect_equal(stri_extract_all_regex(x, "\u20ac")[[1]], rep("\u20ac", 50))

  loc <- stri_locate_all_regex(x, "id=\"\\K\\d+")[[1]]
  expect_equal(substring(x, loc[, "start"], loc[, "end"]), as.character(1:50))
  expect_equal(
    stri_sub_replace_all(x, loc[, "start"], loc[, "end"], "\u00fc"),
    gsub("[0-9]+", "\u00fc", x)
  )
})
