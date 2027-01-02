#ifndef XLSB_FUNS_H
#define XLSB_FUNS_H

#include <clocale>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <fstream>
#include <iomanip>
#include <map>
#include <sstream>
#include <vector>
#include <string>
#include <type_traits>
#include "xlsb_flags.h"

// number as text that reads back as the same double. snprintf() and strtod() are
// several times faster than streams, but use the decimal point of the C locale.
// R keeps that locale at "C", if it is not, the streams are used.
inline std::string xls_num(double d) {
  const char* point = std::localeconv()->decimal_point;
  if (point[0] == '.' && point[1] == '\0') {
    char buf[32];
    std::snprintf(buf, sizeof(buf), "%.15g", d);
    if (std::strtod(buf, nullptr) != d) std::snprintf(buf, sizeof(buf), "%.17g", d);
    return std::string(buf);
  }

  std::string s;
  for (int prec = 15; prec <= 17; prec += 2) {
    std::ostringstream os;
    os.imbue(std::locale::classic());
    os << std::setprecision(prec) << d;
    s = os.str();
    std::istringstream is(s);
    is.imbue(std::locale::classic());
    double back = 0;
    is >> back;
    if (back == d) break;
  }
  return s;
}

/* We have no real way to test if the big endian stuff works. Some parts might,
 * others not. */

// #nocov start

// detect if we need to swap. assuming that there is no big endian xlsb format,
// we only need to swap little endian xlsb files on big endian systems
inline bool is_big_endian() {
  uint32_t num = 1;
  uint8_t* bytePtr = reinterpret_cast<uint8_t*>(&num);
  return bytePtr[0] == 0;
}

#define GCC_VERSION (__GNUC__ * 10000 + __GNUC_MINOR__ * 100 + __GNUC_PATCHLEVEL__)

/* Test for GCC < 4.8.0 */
#if GCC_VERSION < 40800 && !__clang__
static inline uint16_t __builtin_bswap16(uint16_t a) {
  return static_cast<uint16_t>((a << 8) | (a >> 8));
}
#endif

// Start swap_endian
template <typename T>
typename std::enable_if<
  std::is_same<T, int16_t>::value || std::is_same<T, uint16_t>::value, T>::type
swap_endian(T t) {
  using UnsignedType = typename std::make_unsigned<T>::type;
  UnsignedType swapped = __builtin_bswap16(static_cast<UnsignedType>(t));
  return static_cast<T>(swapped);
}

template <typename T>
typename std::enable_if<
  std::is_same<T, int32_t>::value || std::is_same<T, uint32_t>::value, T>::type
swap_endian(T t) {
  using UnsignedType = typename std::make_unsigned<T>::type;
  UnsignedType swapped = __builtin_bswap32(static_cast<UnsignedType>(t));
  return static_cast<T>(swapped);
}

template <typename T>
typename std::enable_if<
  std::is_same<T, int64_t>::value || std::is_same<T, uint64_t>::value, T>::type
swap_endian(T t) {
  using UnsignedType = typename std::make_unsigned<T>::type;
  UnsignedType swapped = __builtin_bswap64(static_cast<UnsignedType>(t));
  return static_cast<T>(swapped);
}

template <typename T>
typename std::enable_if<std::is_same<T, float>::value, float>::type
swap_endian(T t) {
  union v {
    float       f;
    uint32_t    i32;
  } val;
  val.f = t;
  val.i32 = __builtin_bswap32(val.i32);
  return val.f;
}

template <typename T>
typename std::enable_if<std::is_same<T, double>::value, double>::type
swap_endian(T t) {
  union v {
    double      d;
    uint64_t    i64;
  } val;
  val.d = t;
  val.i64 = __builtin_bswap64(val.i64);
  return val.d;
}

template <typename T>
typename std::enable_if<
  !std::is_same<T, int16_t>::value &&
  !std::is_same<T, uint16_t>::value &&
  !std::is_same<T, int32_t>::value &&
  !std::is_same<T, uint32_t>::value &&
  !std::is_same<T, int64_t>::value &&
  !std::is_same<T, uint64_t>::value &&
  !std::is_same<T, float>::value &&
  !std::is_same<T, double>::value, T>::type
  swap_endian(T t) {
    return t;
  }
// End swap_endian

// #nocov end

template <typename T>
T readbin(T t, std::istream& sas, bool swapit) {
  if (!sas.read((char*)&t, sizeof(t)))
    Rcpp::stop("readbin: a binary read error occurred");
  if (swapit == 0)
    return (t);
  else
    return (swap_endian(t));
}

template <typename T>
inline std::string readstring(std::string& mystring, T& sas) {
  if (!sas.read(&mystring[0], mystring.size()))
    Rcpp::stop("char: a binary read error occurred");

  return (mystring);
}

// "%s" marks the place of an argument in the formula templates. A percent sign
// from the file must not be mistaken for it. parseRPN() turns "%%" back into "%"
inline std::string escape_percent(const std::string& input) {
  std::string result;
  result.reserve(input.length());

  for (char c : input) {
    if (c == '%') result += "%%";
    else result += c;
  }

  return result;
}

inline std::string escape_quote(const std::string& input) {
  std::string result;
  result.reserve(input.length());

  for (char c : input) {
    switch (c) {
      case '\"':
        result += "\"\"";
        break;
      case '\n':
        result += "&#xA;";
        break;
      default:
        result += c;
        break;
    }
  }

  return result;
}

inline std::string escape_xml(const std::string& input) {
  std::string result;
  result.reserve(input.length());

  for (char c : input) {
    switch (c) {
      case '&':
        result += "&amp;";
        break;
      case '\"':
        result += "&quot;";
        break;
      case '\'':
        result += "&apos;";
        break;
      case '<':
        result += "&lt;";
        break;
      case '>':
        result += "&gt;";
        break;
      default:
        if (static_cast<unsigned char>(c) < 0x20 && c != '\t' && c != '\n' && c != '\r') {
          // not allowed in XML, written the way Excel writes it
          char code[8];
          std::snprintf(code, sizeof(code), "_x%04X_", static_cast<unsigned>(static_cast<unsigned char>(c)));
          result += code;
        } else {
          result += c;
        }
        break;
    }
  }

  return result;
}

inline std::string wrap_xml(const std::string& str) {
  if (!str.empty() && isspace(str[0])) {
    return "<t xml:space=\"preserve\">" + str + "</t>";
  } else {
    return "<t>" + str + "</t>";
  }
}

inline std::string to_utf8(const std::u16string& u16str) {
  std::string utf8str;
  utf8str.reserve(u16str.length() * 3);  // Reserve enough space for UTF-8 characters

  for (std::size_t i = 0; i < u16str.length(); ++i) {
    char16_t u16char = u16str[i];

    // Determine the endianness of the system
    bool isLittleEndian = is_big_endian();
    char16_t networkOrderChar = u16char;
    if (isLittleEndian) {
      networkOrderChar = static_cast<char16_t>((u16char << 8) | (u16char >> 8));
    }

    if (networkOrderChar <= 0x7F) {
      // Single-byte UTF-8 character (0x00 - 0x7F)
      utf8str.push_back(static_cast<char>(networkOrderChar));
    } else if (networkOrderChar <= 0x7FF) {
      // Two-byte UTF-8 character (0x80 - 0x07FF)
      utf8str.push_back(static_cast<char>(0xC0 | (networkOrderChar >> 6)));
      utf8str.push_back(static_cast<char>(0x80 | (networkOrderChar & 0x3F)));
    } else {
      // Three-byte or four-byte UTF-8 character
      if (networkOrderChar >= 0xD800 && networkOrderChar <= 0xDBFF &&
          i + 1 < u16str.length()) {
        char16_t high_surrogate = networkOrderChar;
        char16_t low_surrogate = u16str[++i];

        // Calculate the code point from the surrogate pair
        int32_t code_point = ((high_surrogate - 0xD800) << 10) + (low_surrogate - 0xDC00) + 0x10000;

        // Four-byte UTF-8 character (0x10000 - 0x10FFFF)
        utf8str.push_back(static_cast<char>(0xF0 | (code_point >> 18)));
        utf8str.push_back(static_cast<char>(0x80 | ((code_point >> 12) & 0x3F)));
        utf8str.push_back(static_cast<char>(0x80 | ((code_point >> 6) & 0x3F)));
        utf8str.push_back(static_cast<char>(0x80 | (code_point & 0x3F)));
      } else {
        // Three-byte UTF-8 character (0x0800 - 0xFFFF)
        utf8str.push_back(static_cast<char>(0xE0 | (networkOrderChar >> 12)));
        utf8str.push_back(static_cast<char>(0x80 | ((networkOrderChar >> 6) & 0x3F)));
        utf8str.push_back(static_cast<char>(0x80 | (networkOrderChar & 0x3F)));
      }
    }
  }

  return utf8str;
}

inline std::string read_xlwidestring(std::string& mystring, std::istream& sas) {
  size_t size = mystring.size();
  std::u16string str;
  str.resize(size);

  if (size && !sas.read((char*)&str[0], static_cast<std::streamsize>(size * 2)))
    Rcpp::stop("char: a binary read error occurred");

  std::string outstr = to_utf8(str);
  outstr.erase(std::remove(outstr.begin(), outstr.end(), '\0'), outstr.end());

  return (outstr);
}

inline void check_len(std::istream& sas, uint64_t need_bytes) {
  if (need_bytes < 0x10000) return;
  std::streampos cur = sas.tellg();
  if (cur == std::streampos(-1)) return;
  sas.seekg(0, std::ios::end);
  std::streampos end = sas.tellg();
  sas.seekg(cur, std::ios::beg);
  if (end == std::streampos(-1) || end < cur) return;
  if (static_cast<uint64_t>(end) - static_cast<uint64_t>(cur) < need_bytes)
    Rcpp::stop("corrupt file: string length exceeds remaining data");
}

inline std::string PtrStr(std::istream& sas, bool swapit) {
  uint16_t len = 0;
  len = readbin(len, sas, swapit);
  check_len(sas, static_cast<uint64_t>(len) * 2);
  std::string str(len, '\0');
  return read_xlwidestring(str, sas);
}

inline std::string LPWideString(std::istream& sas, bool swapit) {
  uint16_t len = 0;
  len = readbin(len, sas, swapit);
  check_len(sas, static_cast<uint64_t>(len) * 2);
  std::string str(len, '\0');
  return read_xlwidestring(str, sas);
}

inline std::string XLWideString(std::istream& sas, bool swapit) {
  uint32_t len = 0;
  len = readbin(len, sas, swapit);
  if (len == 0xFFFFFFFF || len == 0) return "";
  check_len(sas, static_cast<uint64_t>(len) * 2);
  std::string str(len, '\0');
  return read_xlwidestring(str, sas);
}

// same, but can be NULL
inline std::string XLNullableWideString(std::istream& sas, bool swapit) {
  uint32_t len = 0;
  len = readbin(len, sas, swapit);
  if (len == 0xFFFFFFFF) {
    return "";
  }
  check_len(sas, static_cast<uint64_t>(len) * 2);
  std::string str(len, '\0');

  return read_xlwidestring(str, sas);
}

// should really add a reliable function to get all these tricky bits
// bit 1 from uint8_t
// bit 2 from uint8_t
// bits 1-n from uint8_t
// bits 5-7 from uint8_t
// bit 8 from uint8_t

inline int32_t RECORD_ID(std::istream& sas, bool swapit) {
  uint8_t var1 = 0, var2 = 0;
  var1 = readbin(var1, sas, swapit);

  if (var1 & 0x80) {
    var2 = readbin(var2, sas, swapit);

    // If the high bit is 1, then it's a two-byte record type
    int32_t recordType = ((var2 & 0x7F) << 7) | (var1 & 0x7F);
    if (recordType >= 128 && recordType < 16384) {
      return recordType;
    }
  } else {
    // If the high bit is not 1, then it's a one-byte record type
    int32_t recordType = var1;
    if (recordType >= 0 && recordType < 128) {
      return recordType;
    }
  }
  return -1;
}

inline int32_t RECORD_SIZE(std::istream& sas, bool swapit) {
  int8_t sar1 = 0, sar2 = 0, sar3 = 0, sar4 = 0;

  sar1 = readbin(sar1, sas, swapit);
  if (sar1 & 0x80) sar2 = readbin(sar2, sas, swapit);
  if (sar2 & 0x80) sar3 = readbin(sar3, sas, swapit);
  if (sar3 & 0x80) sar4 = readbin(sar4, sas, swapit);

  // Rcpp::Rcout << sar1 << ": " << sar2 << ": " << sar3 << ": " << sar4 << std::endl;

  if (sar2 != 0 && sar3 != 0 && sar4 != 0) {
    int32_t recordType = ((sar4 & 0x7F) << 21) | ((sar3 & 0x7F) << 14) | ((sar2 & 0x7F) << 7) | (sar1 & 0x7F);
    return recordType;
  }

  if (sar2 != 0 && sar3 != 0 && sar4 == 0) {
    int32_t recordType = ((sar3 & 0x7F) << 14) | ((sar2 & 0x7F) << 7) | (sar1 & 0x7F);
    return recordType;
  }

  if (sar2 != 0 && sar3 == 0 && sar4 == 0) {
    int32_t recordType = ((sar2 & 0x7F) << 7) | (sar1 & 0x7F);
    return recordType;
  }

  if (sar2 == 0 && sar3 == 0 && sar4 == 0) {
    // Rcpp::Rcout << "yes" << std::endl;
    int32_t recordType = sar1;
    return recordType;
  }

  // Return -1 if the record type is invalid
  return -1;
}

inline int32_t RECORD(int32_t& rid, int32_t& rsize, std::istream& sas, bool swapit) {
  /* Record ID ---------------------------------------------------------------*/
  rid = RECORD_ID(sas, swapit);

  /* Record Size -------------------------------------------------------------*/
  rsize = RECORD_SIZE(sas, swapit);

  // the readers skip records with seekg(size): a negative size would move back
  // and read the same records again and again
  // #nocov start: corrupt file
  if (rsize < 0) Rcpp::stop("xlsb: corrupt record size");
  // #nocov end

  return 0;
}

inline std::string cell_style(int32_t style) {
  std::string out = "";
  if (style > 0) {
    out = out + " s=\"" + std::to_string(style) + "\"";
  }
  return out;
}

inline std::string halign(int32_t style) {
  std::string out = "";
  std::string hali = "";
  if (style > 0) {
    if (style == 1) hali = "general"; // default
    if (style == 1) hali = "left";
    if (style == 2) hali = "center";
    if (style == 3) hali = "right";
    if (style == 4) hali = "fill";
    if (style == 5) hali = "justify";
    if (style == 6) hali = "centerContinuous";
    if (style == 7) hali = "distributed";

    out = out + " horizontal=\"" + hali + "\"";
  }
  return out;
}

inline std::string to_dynamic_filter(uint32_t type) {
  static const char* const names[35] = {"", "aboveAverage", "belowAverage", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek",
                                        "lastWeek", "nextMonth", "thisMonth", "lastMonth", "nextQuarter", "thisQuarter", "lastQuarter",
                                        "nextYear", "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3", "Q4", "M1", "M2", "M3",
                                        "M4", "M5", "M6", "M7", "M8", "M9", "M10", "M11", "M12"};
  return type < 35 ? names[type] : "";
}

inline std::string to_iconset(uint32_t style) {
  std::string out = "";
  if (style != 0xFFFFFFFF) {
    if (style == 0) out = "3Arrows";
    if (style == 1) out = "3ArrowsGray";
    if (style == 2) out = "3Flags";
    if (style == 3) out = "3TrafficLights1";
    if (style == 4) out = "3TrafficLights2";
    if (style == 5) out = "3Signs";
    if (style == 6) out = "3Symbols";
    if (style == 7) out = "3Symbols2";
    if (style == 8) out = "4Arrows";
    if (style == 9) out = "4ArrowsGray";
    if (style == 10) out = "4RedToBlack";
    if (style == 11) out = "4Rating";
    if (style == 12) out = "4TrafficLights";
    if (style == 13) out = "5Arrows";
    if (style == 14) out = "5ArrowsGray";
    if (style == 15) out = "5Rating";
    if (style == 16) out = "5Quarters";
    // beg iconset 14
    if (style == 17) out = "3Stars";
    if (style == 18) out = "3Triangles";
    if (style == 19) out = "5Boxes";
    // end iconset 14
  } else {
    out = "";
  }

  return out;
}

inline std::string valign(int32_t style) {
  std::string out = "";
  std::string vali = "";
  if (style >= 0) {
    if (style == 0) vali = "top";
    if (style == 1) vali = "center";
    if (style == 2) vali = "bottom";
    if (style == 3) vali = "justify";
    if (style == 4) vali = "distributed";

    out = out + " vertical=\"" + vali + "\"";
  }
  return out;
}

inline std::vector<std::pair<int, int>> StrRun(std::istream& sas, uint32_t dwSizeStrRun, bool swapit) {
  uint16_t ich = 0, ifnt = 0;

  // something?
  std::vector<std::pair<int, int>> str_run;
  for (uint8_t i = 0; i < dwSizeStrRun; ++i) {
    ich  = readbin(ich, sas, swapit);
    ifnt = readbin(ifnt, sas, swapit);
    // Rprintf("Styled string will be unstyled - strRun: %d %d\n", ich, ifnt);
    str_run.push_back({ich, ifnt});
  }

  return str_run;
}

// Function to get a safe substring from a UTF-8 string
inline std::string utf8_substr(const std::string& str, int32_t start, int32_t length) {
  size_t byte_pos = 0;  // Byte position in the original string
  size_t char_pos = 0;  // Character position

  // Find the byte position of the start character
  while (char_pos < static_cast<size_t>(start) && byte_pos < str.size()) {
    if ((str[byte_pos] & 0x80) == 0) {
      // Single-byte character (ASCII)
      byte_pos += 1;
    } else if ((str[byte_pos] & 0xE0) == 0xC0) {
      // Two-byte character
      byte_pos += 2;
    } else if ((str[byte_pos] & 0xF0) == 0xE0) {
      // Three-byte character
      byte_pos += 3;
    } else if ((str[byte_pos] & 0xF8) == 0xF0) {
      // Four-byte character
      byte_pos += 4;
    } else {
      Rcpp::stop("Invalid UTF-8 encoding detected.");
    }
    ++char_pos;
  }

  size_t start_byte_pos = byte_pos;

  // Find the byte position of the end character
  while (char_pos < static_cast<size_t>(start + length) && byte_pos < str.size()) {
    if ((str[byte_pos] & 0x80) == 0) {
      // Single-byte character (ASCII)
      byte_pos += 1;
    } else if ((str[byte_pos] & 0xE0) == 0xC0) {
      // Two-byte character
      byte_pos += 2;
    } else if ((str[byte_pos] & 0xF0) == 0xE0) {
      // Three-byte character
      byte_pos += 3;
    } else if ((str[byte_pos] & 0xF8) == 0xF0) {
      // Four-byte character
      byte_pos += 4;
    } else {
      Rcpp::stop("Invalid UTF-8 encoding detected.");
    }
    ++char_pos;
  }

  return str.substr(start_byte_pos, byte_pos - start_byte_pos);
}

inline std::string to_rich_text(const std::string& str, const std::vector<std::pair<int, int>>& str_runs) {
  std::string result;
  int32_t start = 0, len = 0;

  for (size_t str_run = 0; str_run < str_runs.size(); ++str_run) {
    if (str_run == 0 && str_runs[0].first > 0) {
      start = 0;
      len = str_runs[str_run].first;

      std::string part = utf8_substr(str, start, len);

      result += "<r><FONT_" + std::to_string(str_runs[str_run].second) + "/>" + wrap_xml(escape_xml(part)) + "</r>";
    }

    start = str_runs[str_run].first;
    if ((str_run + 1) < str_runs.size())
      len = str_runs[str_run + 1].first - start;
    else
      len = static_cast<int32_t>(str.size()) - start;

    std::string part = utf8_substr(str, start, len);

    result += "<r><FONT_" + std::to_string(str_runs[str_run].second) + "/>" + wrap_xml(escape_xml(part)) + "</r>";
  }

  return result;
}

inline void PhRun(std::istream& sas, uint32_t dwPhoneticRun, bool swapit) {
  uint16_t ichFirst = 0, ichMom = 0, cchMom = 0, ifnt = 0, AB = 0;
  // Files written by Excel have runs of 3 fields (ichFirst, ichMom, cchMom) followed by a single
  // ifnt and phType/alcH. This differs from the 10 byte PhRun of MS-XLSB, but is identical for one run.
  for (uint32_t i = 0; i < dwPhoneticRun; ++i) {
    ichFirst = readbin(ichFirst, sas, swapit);
    ichMom = readbin(ichMom, sas, swapit);
    cchMom = readbin(cchMom, sas, swapit);
  }
  ifnt = readbin(ifnt, sas, swapit);
  AB = readbin(AB, sas, swapit);
}

inline std::string RichStr(std::istream& sas, bool swapit) {
  uint8_t AB = 0;  // , unk = 0
  bool A = 0, B = 0;
  AB = readbin(AB, sas, swapit);

  A = AB & 0x01;
  B = (AB >> 1) & 0x01;
  // remaining 6 bits are ignored
  // unk = AB & 0x3F;
  // if (debug) if (unk) Rcpp::Rcout << std::to_string(unk) << std::endl;

  std::vector<std::pair<int, int>> str_run;

  std::string str = XLWideString(sas, swapit);

  uint32_t dwSizeStrRun = 0, dwPhoneticRun = 0;

  if (A) {  //  || unk
    // Rcpp::Rcout << "a" << std::endl;
    // number of runs following
    dwSizeStrRun = readbin(dwSizeStrRun, sas, swapit);
    if (dwSizeStrRun > 0x7FFF) Rcpp::stop("dwSizeStrRun to large");
    str_run = StrRun(sas, dwSizeStrRun, swapit);

    str = to_rich_text(str, str_run);
  } else {
    str = wrap_xml(escape_xml(str));
  }

  if (B) {
    // Rcpp::Rcout << "b" << std::endl;
    std::string phoneticStr = XLWideString(sas, swapit);

    // number of runs following
    dwPhoneticRun = readbin(dwPhoneticRun, sas, swapit);
    if (dwPhoneticRun > 0x7FFF) Rcpp::stop("dwPhoneticRun to large");
    PhRun(sas, dwPhoneticRun, swapit);
  }

  return (str);
}

inline void ProductVersion(std::istream& sas, bool swapit, bool debug, bool frt) {
  uint16_t version = 0, flags = 0;
  version = readbin(version, sas, swapit);  // 3586 - x14?
  flags = readbin(flags, sas, swapit);      // 0

  FRTVersionFlags view_flags(flags);

  if (frt && view_flags.reserved() != 0) Rcpp::stop("product version reserved not 0 but %d", (int32_t)view_flags.reserved());
  if (debug) Rprintf("ProductVersion: %d: %d: %d\n", version, (int32_t)view_flags.product(), (int32_t)view_flags.reserved());
}

inline std::vector<int32_t> UncheckedRfX(std::istream& sas, bool swapit) {
  std::vector<int32_t> out;
  int32_t rwFirst = 0, rwLast = 0, colFirst = 0, colLast = 0;

  out.push_back(readbin(rwFirst, sas, swapit));
  out.push_back(readbin(rwLast, sas, swapit));
  out.push_back(readbin(colFirst, sas, swapit));
  out.push_back(readbin(colLast, sas, swapit));

  return (out);
}

inline std::vector<int32_t> UncheckedSqRfX(std::istream& sas, bool swapit) {
  std::vector<int32_t> out;
  int32_t crfx = 0;
  crfx = readbin(crfx, sas, swapit);
  out.push_back(crfx);

  for (int32_t i = 0; i < crfx; ++i) {
    std::vector<int32_t> ucrfx = UncheckedRfX(sas, swapit);
    out.insert(out.end(), ucrfx.begin(), ucrfx.end());
  }

  return out;
}

inline int32_t UncheckedCol(std::istream& sas, bool swapit) {
  int32_t col = 0;
  col = readbin(col, sas, swapit);
  if (col >= 0 && col <= 16383)
    return col;
  else
    Rcpp::stop("col size bad: %d @ %d", col, sas.tellg());
}

inline int32_t UncheckedRw(std::istream& sas, bool swapit) {
  int32_t row = 0;
  row = readbin(row, sas, swapit);
  if (row >= 0 && row <= 1048575)
    return row;
  else
    Rcpp::stop("row size bad: %d @ %d", row, sas.tellg());
}

inline uint16_t ColShort(std::istream& sas, bool swapit) {
  uint16_t col = 0;
  col = readbin(col, sas, swapit);
  if (col <= 16383)
    return col;
  else
    Rcpp::stop("col size bad: %d @ %d", col, sas.tellg());
}

inline std::vector<int32_t> ColRelShort(std::istream& sas, bool swapit) {
  uint16_t tmp = 0;
  tmp = readbin(tmp, sas, swapit);

  ColRelShortFlags view_flags(tmp);

  std::vector<int32_t> out(3);
  out[0] = view_flags.col();
  out[1] = view_flags.fColRel();
  out[2] = view_flags.fRwRel();

  return out;
}

inline std::string Loc(std::istream& sas, bool swapit) {
  std::vector<int32_t> col;
  int32_t row = 0;
  row = UncheckedRw(sas, swapit);
  col = ColRelShort(sas, swapit);

  bool fColRel = col[1];
  bool fRwRel  = col[2];

  std::string out;

  if (!fColRel) out += "$";
  out += int_to_col(col[0] + 1);

  if (!fRwRel) out += "$";
  out += std::to_string(row + 1);

  return out;
}

// RgceLocRel
inline std::string LocRel(std::istream& sas, bool swapit, int32_t col, int32_t row) {
  std::vector<int32_t> col_rel;
  int32_t row_rel = 0;
  row_rel = readbin(row_rel, sas, swapit);
  col_rel = ColRelShort(sas, swapit);

  bool fColRel = col_rel[1];
  bool fRwRel  = col_rel[2];

  std::string out;

  if (fRwRel) {
    row_rel += row;

    if (row_rel < 0x00000000)
      row_rel += 0x00100000;
    else if (row_rel > 0x000FFFFF)
      row_rel -= 0x00100000;
  }

  if (fColRel) {
    col_rel[0] += col;

    if (col_rel[0] < 0x0000)
      col_rel[0] += 0x4000;
    else if (col_rel[0] > 0x3FFF)
      col_rel[0] -= 0x4000;
  }

  if (!fColRel) out += "$";
  out += int_to_col(col_rel[0] + 1);

  if (!fRwRel) out += "$";
  out += std::to_string(row_rel + 1);

  return out;
}

inline std::string Area(std::istream& sas, bool swapit) {
  std::vector<int32_t> col0(3), col1(3);
  int32_t row0 = 0, row1 = 0;
  row0 = UncheckedRw(sas, swapit);  // rowFirst
  row1 = UncheckedRw(sas, swapit);  // rowLast
  col0 = ColRelShort(sas, swapit);  // columnFirst
  col1 = ColRelShort(sas, swapit);  // columnLast

  bool fColRel0 = col0[1];
  bool fRwRel0  = col0[2];
  bool fColRel1 = col1[1];
  bool fRwRel1  = col1[2];

  std::string out;

  if (row0 == 0 && row1 == 1048575) {
    if (!fColRel0) out += "$";
    out += int_to_col(col0[0] + 1);
    out += ":";
    if (!fColRel1) out += "$";
    out += int_to_col(col1[0] + 1);
    return out;
  }

  if (col0[0] == 0 && col1[0] == 16383) {
    if (!fRwRel0) out += "$";
    out += std::to_string(row0 + 1);
    out += ":";
    if (!fRwRel1) out += "$";
    out += std::to_string(row1 + 1);
    return out;
  }

  if (!fColRel0) out += "$";
  out += int_to_col(col0[0] + 1);

  if (!fRwRel0) out += "$";
  out += std::to_string(row0 + 1);

  out += ":";

  if (!fColRel1) out += "$";
  out += int_to_col(col1[0] + 1);

  if (!fRwRel1) out += "$";
  out += std::to_string(row1 + 1);

  return out;
}

inline std::string AreaRel(std::istream& sas, bool swapit, int32_t col, int32_t row) {
  std::vector<int32_t> col_rel0(3), col_rel1(3);
  int32_t row_rel0 = 0, row_rel1 = 0;
  row_rel0 = UncheckedRw(sas, swapit);  // rowFirst
  row_rel1 = UncheckedRw(sas, swapit);  // rowLast
  col_rel0 = ColRelShort(sas, swapit);  // columnFirst
  col_rel1 = ColRelShort(sas, swapit);  // columnLast

  bool fColRel0 = col_rel0[1];
  bool fRwRel0  = col_rel0[2];
  bool fColRel1 = col_rel1[1];
  bool fRwRel1  = col_rel1[2];

  bool wholeColumn = (row_rel0 == 0 && row_rel1 == 1048575);
  bool wholeRow = (col_rel0[0] == 0 && col_rel1[0] == 16383);

  std::string out;

  if (fRwRel0) {
    row_rel0 += row;

    if (row_rel0 < 0x00000000)
      row_rel0 += 0x00100000;
    else if (row_rel0 > 0x000FFFFF)
      row_rel0 -= 0x00100000;
  }

  if (fColRel0) {
    col_rel0[0] += col;

    if (col_rel0[0] < 0x0000)
      col_rel0[0] += 0x4000;
    else if (col_rel0[0] > 0x3FFF)
      col_rel0[0] -= 0x4000;
  }

  if (fRwRel1) {
    row_rel1 += row;

    if (row_rel1 < 0x00000000)
      row_rel1 += 0x00100000;
    else if (row_rel1 > 0x000FFFFF)
      row_rel1 -= 0x00100000;
  }

  if (fColRel1) {
    col_rel1[0] += col;

    if (col_rel1[0] < 0x0000)
      col_rel1[0] += 0x4000;
    else if (col_rel1[0] > 0x3FFF)
      col_rel1[0] -= 0x4000;
  }

  if (wholeColumn) {
    if (!fColRel0) out += "$";
    out += int_to_col(col_rel0[0] + 1);
    out += ":";
    if (!fColRel1) out += "$";
    out += int_to_col(col_rel1[0] + 1);
    return out;
  }

  if (wholeRow) {
    if (!fRwRel0) out += "$";
    out += std::to_string(row_rel0 + 1);
    out += ":";
    if (!fRwRel1) out += "$";
    out += std::to_string(row_rel1 + 1);
    return out;
  }

  if (!fColRel0) out += "$";
  out += int_to_col(col_rel0[0] + 1);

  if (!fRwRel0) out += "$";
  out += std::to_string(row_rel0 + 1);

  out += ":";

  if (!fColRel1) out += "$";
  out += int_to_col(col_rel1[0] + 1);

  if (!fRwRel1) out += "$";
  out += std::to_string(row_rel1 + 1);

  return out;
}

inline std::vector<int32_t> Cell(std::istream& sas, bool swapit) {
  std::vector<int32_t> out(3);

  out[0] = UncheckedCol(sas, swapit);

  int32_t unk1 = 0;
  unk1 = readbin(unk1, sas, swapit);

  out[1] = unk1 & 0xFFFFFF;            // iStyleRef
  out[2] = (unk1 & 0x02000000) >> 24;  // fPhShow
  // unused

  return (out);
}

// The cell of a short record: the column is not stored
inline std::vector<int32_t> ShortCell(int32_t col, std::istream& sas, bool swapit) {
  int32_t unk1 = 0;
  unk1 = readbin(unk1, sas, swapit);

  return {col, unk1 & 0xFFFFFF, (unk1 & 0x02000000) >> 24};
}

// The zero based column of a short record is the one right of the previous cell in the row
inline int32_t next_col(const std::vector<xml_col>& cells) {
  int32_t col = cells.empty() ? 0 : cell_to_colint(cells.back().c_r);
  if (col > 16383) Rcpp::stop("column exceeds valid range");
  return col;
}

inline std::vector<std::string> dims_to_cells(int32_t firstRow, int32_t lastRow, int32_t firstCol, int32_t lastCol) {
  std::vector<int32_t> cols, rows;
  for (int32_t i = firstCol; i <= lastCol; ++i) {
    cols.push_back(i);
  }

  for (int32_t i = firstRow; i <= lastRow; ++i) {
    rows.push_back(i);
  }

  std::vector<std::string> cells;
  for (int32_t col : cols) {
    for (int32_t row : rows) {
      cells.push_back(int_to_col(col) + std::to_string(row));
    }
  }

  return cells;
}

inline std::vector<int32_t> brtColor(std::istream& sas, bool swapit) {
  uint8_t AB = 0, xColorType = 0, index = 0, bRed = 0, bGreen = 0, bBlue = 0, bAlpha = 0;
  int16_t nTintAndShade = 0;

  AB = readbin(AB, sas, swapit);
  // bool fValidRGB = AB & 0x01;
  // Rprintf("valid RGB color: %d", fValidRGB);
  xColorType = AB >> 1;
  // 0x00 picked by application
  // 0x01 color index value
  // 0x02 argb color
  // 0x03 theme color

  index = readbin(index, sas, swapit);
  // 0x00 Undefined
  // 0x01 Icv() ...
  // 0x02 Undefined
  // 0x03 clrScheme subelement

  nTintAndShade = readbin(nTintAndShade, sas, swapit);

  bRed   = readbin(bRed, sas, swapit);
  bGreen = readbin(bGreen, sas, swapit);
  bBlue  = readbin(bBlue, sas, swapit);
  bAlpha = readbin(bAlpha, sas, swapit);

  std::vector<int32_t> out(7);
  out[0] = xColorType;
  out[1] = index;
  out[2] = nTintAndShade;
  out[3] = bRed;
  out[4] = bGreen;
  out[5] = bBlue;
  out[6] = bAlpha;

  return out;
}

inline std::string as_border_style(int32_t style) {
  if (style == 0) return "none";
  if (style == 1) return "thin";
  if (style == 2) return "medium";
  if (style == 3) return "dashed";
  if (style == 4) return "dotted";
  if (style == 5) return "thick";
  if (style == 6) return "double";
  if (style == 7) return "hair";
  if (style == 8) return "mediumDashed";
  if (style == 9) return "dashDot";
  if (style == 10) return "mediumDashDot";
  if (style == 11) return "dashDotDot";
  if (style == 12) return "mediumDashDotDot";
  if (style == 13) return "slantDashDot";
  return "";
}

inline std::string to_argb(int32_t a, int32_t r, int32_t g, int32_t b) {
  std::stringstream out;
  out << std::uppercase << std::hex <<
    std::setw(2) << std::setfill('0') << (int32_t)a <<
      std::setw(2) << std::setfill('0') << (int32_t)r <<
        std::setw(2) << std::setfill('0') << (int32_t)g <<
          std::setw(2) << std::setfill('0') << (int32_t)b;
  return out.str();
}

inline std::string brtBorder(std::string type, std::istream& sas, bool swapit) {
  uint8_t dg = 0, reserved = 0;

  dg = readbin(dg, sas, swapit);
  reserved = readbin(reserved, sas, swapit);

  std::vector<int32_t> color = brtColor(sas, swapit);

  std::stringstream out;

  out << "<" << type << " style = \"" << as_border_style(dg) << "\"";
  if (dg > 0) {
    double tint = 0.0;
    if (color[2] != 0) tint = (double)color[2]/32767;

    std::stringstream stream;
    stream << std::setprecision(16) << tint;

    if (color[0] == 0x00)
      out << "><color auto=\"1\" />" << std::endl;
    if (color[0] == 0x01)
      out << "><color indexed=\"" << color[1] << "\" />";
    if (color[0] == 0x02)
      out << "><color rgb=\"" << to_argb(color[6], color[3], color[4], color[5]) << "\" />";
    if (color[0] == 0x03)
      out << "><color theme=\"" << color[1] << "\" tint=\"" << stream.str() << "\" />";

    out << "</" << type << ">" << std::endl;
  } else {
    out << "/>" << std::endl;
  }

  return out.str();
}

inline double Xnum(std::istream& sas, bool swapit) {
  double out = 0;
  out = readbin(out, sas, swapit);
  return out;
}

inline double RkNumber(int32_t val) {
  double out;
  if (val & 0x02) {  // integer
    int32_t tmp = val >> 2;
    out = static_cast<double>(tmp);
  } else {  // double
    uint64_t tmp = static_cast<uint32_t>(val) & 0xfffffffcU;
    tmp <<= 32;
    memcpy(&out, &tmp, sizeof(uint64_t));
  }

  if (val & 0x01) {
    out /= 100.0;
  }
  return out;
}

inline std::string BErr(std::istream& sas, bool swapit) {
  uint8_t error = 0;
  error = readbin(error, sas, swapit);

  if (error == 0x00) return "#NULL!";
  if (error == 0x07) return "#DIV/0!";
  if (error == 0x0F) return "#VALUE!";
  if (error == 0x17) return "#REF!";
  if (error == 0x1D) return "#NAME?";
  if (error == 0x24) return "#NUM!";
  if (error == 0x2A) return "#N/A";
  if (error == 0x2B) return "#GETTING_DATA";

  return "unknown_ERROR";
}

inline std::string valType(uint8_t type) {

  if (type == 0x0) return "none";
  if (type == 0x1) return "whole";
  if (type == 0x2) return "decimal";
  if (type == 0x3) return "list";
  if (type == 0x4) return "date";
  if (type == 0x5) return "time";
  if (type == 0x6) return "textLength";
  if (type == 0x7) return "custom";

  return "unknown_type";
}

inline std::string typOperator(uint8_t oprtr) {
  if (oprtr == 0x0) return "between";
  if (oprtr == 0x1) return "notBetween";
  if (oprtr == 0x2) return "equal";
  if (oprtr == 0x3) return "notEqual";
  if (oprtr == 0x4) return "greaterThan";
  if (oprtr == 0x5) return "lessThan";
  if (oprtr == 0x6) return "greaterThanOrEqual";
  if (oprtr == 0x7) return "lessThanOrEqual";

  return "unknown_operator";
}

inline std::string grbitSgnOperator(int8_t oprtr) {
  if (oprtr == 0x01) return "lessThan";
  if (oprtr == 0x02) return "equal";
  if (oprtr == 0x03) return "lessThanOrEqual";
  if (oprtr == 0x04) return "greaterThan";
  if (oprtr == 0x05) return "notEqual";
  if (oprtr == 0x06) return "greaterThanOrEqual";

  return "unknown_operator";
}

inline std::vector<int32_t> Xti(std::istream& sas, bool swapit) {
  int32_t firstSheet = 0, lastSheet = 0;
  int32_t externalLink = 0;  // TODO actually uint32?
  externalLink = readbin(externalLink, sas, swapit);
  // scope
  // -2 workbook
  // -1 heet level
  // >= 0 sheet level
  firstSheet = readbin(firstSheet, sas, swapit);
  lastSheet = readbin(lastSheet, sas, swapit);

  // Rprintf("Xti: %d %d %d\n", externalLink, firstSheet, lastSheet);
  std::vector<int32_t> out(3);
  out[0] = externalLink;
  out[1] = firstSheet;
  out[2] = lastSheet;

  return out;
}

// first half little endian, second half big endian
inline std::string guid_str(const std::vector<int32_t>& guid_ints) {
  std::ostringstream guidStream;

  guidStream << std::uppercase << std::hex << std::setfill('0');

  guidStream << std::setw(2) << ((guid_ints[0] >> 24) & 0xFF)
             << std::setw(2) << ((guid_ints[0] >> 16) & 0xFF)
             << std::setw(2) << ((guid_ints[0] >> 8) & 0xFF)
             << std::setw(2) << (guid_ints[0] & 0xFF) << "-";

  guidStream << std::setw(2) << ((guid_ints[1] >> 8) & 0xFF)
             << std::setw(2) << (guid_ints[1] & 0xFF) << "-";

  guidStream << std::setw(2) << ((guid_ints[1] >> 24) & 0xFF)
             << std::setw(2) << ((guid_ints[1] >> 16) & 0xFF) << "-";

  guidStream << std::setw(2) << (guid_ints[2] & 0xFF)
             << std::setw(2) << ((guid_ints[2] >> 8) & 0xFF) << "-"
             << std::setw(2) << ((guid_ints[2] >> 16) & 0xFF)
             << std::setw(2) << ((guid_ints[2] >> 24) & 0xFF)
             << std::setw(2) << (guid_ints[3] & 0xFF)
             << std::setw(2) << ((guid_ints[3] >> 8) & 0xFF)
             << std::setw(2) << ((guid_ints[3] >> 16) & 0xFF)
             << std::setw(2) << ((guid_ints[3] >> 24) & 0xFF)
  ;

  return guidStream.str();
}

// bool isOperator(const std::string& token) {
//   return token == "+" || token == "-" || token == "*" || token == "/" ||
//     token == "^" || token == "%" || token == "="  || token == "&lt;&gt;" ||
//     token == "&lt;" || token == "&gt;" || token == "&le;" || token == "&ge;" ||
//     token == " " || token == "&amp;" || token == ":" || token == "," ||
//     token == "#" || token == "@";
// }

inline std::string array_elements(const std::vector<std::string>& elements, int32_t n, int32_t k) {
  std::stringstream ss;
  ss << "{";
  for (int32_t i = 0; i < n; ++i) {
    if (i > 0)
      ss << ";";
    for (int32_t j = 0; j < k; ++j) {
      if (j > 0)
        ss << ",";
      size_t index = static_cast<size_t>(i * k + j);
      if (index < elements.size()) {
        // check if it needs escaping
        ss << elements[index];
      }
    }
  }
  ss << "}";
  return ss.str();
}

#include <stack>

// undo the newline escaping
inline std::string replaceXmlEscapesWithNewline(const std::string& input) {
  std::string output = input;
  std::string search1 = "&#xA;";
  std::string search2 = "&amp;#xA;";
  std::string replacement = "\n";

  size_t pos = 0;

  // Replace "&#xA;"
  while ((pos = output.find(search1, pos)) != std::string::npos) {
    output.replace(pos, search1.length(), replacement);
    pos += replacement.length();
  }

  pos = 0;

  // Replace "&amp;#xA;"
  while ((pos = output.find(search2, pos)) != std::string::npos) {
    output.replace(pos, search2.length(), replacement);
    pos += replacement.length();
  }

  return output;
}

inline std::string parseRPN(const std::string& expression) {
  std::istringstream iss(expression);
  std::string line;
  std::stack<std::string> formulaStack;

  while (std::getline(iss, line)) {
    if (line.empty()) {
      break;  // Stop parsing at the first empty line
    }
    std::string token = line;

    // find the placeholders, "%%" is a literal percent sign
    std::vector<size_t> slots;
    for (size_t k = 0; k + 1 < token.size(); ++k) {
      if (token[k] != '%') continue;
      if (token[k + 1] == 's') slots.push_back(k);
      if (token[k + 1] == 's' || token[k + 1] == '%') ++k;
    }

    // the last placeholder takes the top of the stack. Some functions are
    // actually empty like RAND(), their placeholders are replaced by nothing
    std::vector<std::string> args(slots.size());
    for (size_t k = slots.size(); k > 0; --k) {
      if (!formulaStack.empty()) {
        args[k - 1] = formulaStack.top();
        formulaStack.pop();
      }
    }

    std::string out;
    size_t slot = 0;
    for (size_t k = 0; k < token.size(); ++k) {
      if (slot < slots.size() && k == slots[slot]) {
        out += args[slot++];
        ++k;
      } else if (token[k] == '%' && k + 1 < token.size() && token[k + 1] == '%') {
        out += '%';
        ++k;
      } else {
        out += token[k];
      }
    }
    formulaStack.push(out);
  }

  std::string parsedFormula;
  while (!formulaStack.empty()) {
    if (parsedFormula.empty()) {
      parsedFormula = formulaStack.top();
    } else {
      parsedFormula = formulaStack.top() + " " + parsedFormula;
    }
    formulaStack.pop();
  }

  return replaceXmlEscapesWithNewline(parsedFormula);
}

// Formulas in xlsb files refer to sheets (through the XTI table of the workbook),
// to defined names and to tables by their number. The texts for these numbers are
// read before any formula, from the workbook, the external links and the tables,
// and the formulas are written with them.
struct XlsbTable {
  std::string name;
  std::vector<std::string> columns;
};

struct XlsbContext {
  std::vector<std::string> xti;          // sheet part of a 3D reference, without "!". "#REF" for a deleted sheet
  std::vector<std::string> names;        // defined names, PtgName counts from 1
  std::map<uint32_t, XlsbTable> tables;  // tables by their id
};

// the context is created once in R and handed to every function that reads formulas
inline XlsbContext xlsb_context_from_list(const Rcpp::List& x) {
  XlsbContext ctx;
  if (x.size() == 0) return ctx;
  std::vector<utf8_string> xti = Rcpp::as<std::vector<utf8_string>>(x["xti"]);
  std::vector<utf8_string> names = Rcpp::as<std::vector<utf8_string>>(x["names"]);
  std::vector<utf8_string> table_name = Rcpp::as<std::vector<utf8_string>>(x["table_name"]);
  Rcpp::IntegerVector table_id = x["table_id"];
  Rcpp::List table_columns = x["table_columns"];
  // the formulas are written to xml, their tokens are separated by line breaks
  auto as_text = [](const std::string& x) {
    std::string out;
    out.reserve(x.length());
    for (char c : x) {
      switch (c) {
        case '&': out += "&amp;"; break;
        case '<': out += "&lt;"; break;
        case '>': out += "&gt;"; break;
        case '\n': out += "&#xA;"; break;
        default: out += c; break;
      }
    }
    return out;
  };
  for (size_t i = 0; i < xti.size(); ++i) ctx.xti.push_back(as_text(xti[i]));
  for (size_t i = 0; i < names.size(); ++i) ctx.names.push_back(as_text(names[i]));
  for (R_xlen_t i = 0; i < table_id.size(); ++i) {
    XlsbTable t;
    t.name = as_text(table_name[static_cast<size_t>(i)]);
    std::vector<utf8_string> cols = Rcpp::as<std::vector<utf8_string>>(table_columns[i]);
    for (size_t j = 0; j < cols.size(); ++j) t.columns.push_back(as_text(cols[j]));
    ctx.tables[static_cast<uint32_t>(table_id[i])] = t;
  }
  return ctx;
}

inline std::string rgce(std::string fml_out, std::istream& sas, bool swapit, bool debug, int32_t col, int32_t row, int32_t &sharedFml, bool has_revision_record, std::streampos pos, std::vector<int32_t> &ptgextra, const XlsbContext& ctx) {

  int8_t val1 = 0;
  // std::vector<int32_t> ptgextra;
  if (debug) Rcpp::Rcout << ".";

  while (sas.tellg() < pos) {
    // 1
    uint8_t val2 = 0, controlbit = 0;
    val1 = readbin(val1, sas, swapit);

    controlbit = (val1 & 0x80) >> 7;
    if (controlbit != 0) Rcpp::warning("controlbit unexpectedly not 0");
    val1 &= 0x7F;  // the remaining 7 bits form ptg
    // for some Ptgs only the first 5 are of interest
    // and 6 and 7 contain DataType information
    if (debug) Rprintf("Formula: %d %d\n", val1, val2);

    switch (val1) {
      case PtgList_PtgSxName:
      case PtgAttr: {
        if (debug) Rcpp::Rcout << "reading eptg @ " << sas.tellg() << std::endl;
        val2 = readbin(val2, sas, swapit); // full 8 bit forming eptg
        if (debug) Rcpp::Rcout << "PtgAttr: " << std::hex << (int)val1 << ": "<< (int)val2 << std::dec << std::endl;
        switch(val2) {
          case PtgList: {
            RgbExtra typ = PtgExtraList;

            if (debug) Rcpp::Rcout << "PtgList " << sas.tellg() << std::endl;
            uint16_t ixti = 0, flags = 0;
            uint32_t listIndex = 0;
            uint16_t colFirst = 0, colLast = 0;

            // ixti = location of table
            ixti = readbin(ixti, sas, swapit);

            // B:
            // 0x00 columns consist of all columns in table
            // 0x01 one column wide, only colFirst required
            // 0x02 columns from colFirst to colLast
            // rowType = PtgRowType()
            // squareBracketSpace: spacing?
            // commaSpace: comma space?
            // unused
            // type: PtgDataType()
            // invalid: bool
            // nonresident: bool
            flags = readbin(flags, sas, swapit);

            // table identifier: unused if invalid=1 || nonresident=1
            listIndex = readbin(listIndex, sas, swapit);

            // cols: unused if invalid = 1 || nonresident = 1 || columns = 0
            colFirst  = ColShort(sas, swapit);
            colLast   = ColShort(sas, swapit);

            PtgListFlags view_flags(flags);

            if (debug) {  // #nocov start
              Rprintf("%d\t%d\t%d\t%d\t%d\t%d\t%d\t%d\t%d\n",
                (uint32_t)view_flags.columns(),
                (uint32_t)view_flags.commaSpace(),
                (uint32_t)view_flags.invalid(),
                (uint32_t)view_flags.nonresident(),
                (uint32_t)view_flags.reserved2(),
                (uint32_t)view_flags.rowType(),
                (uint32_t)view_flags.squareBracketSpace(),
                (uint32_t)view_flags.type(),
                (uint32_t)view_flags.unused()
              );
            }  // #nocov end

            if (view_flags.nonresident())  // different workbook and invalid == 0
              ptgextra.push_back(typ);

            // A1 notation cell
            // something like this: Table1[[#This Row],[a]]
            std::map<uint32_t, XlsbTable>::const_iterator table = ctx.tables.find(listIndex);
            if (table == ctx.tables.end()) {
              fml_out += "#REF!\n";
              break;
            }
            fml_out += escape_percent(table->second.name);

            bool no_row_type = view_flags.invalid() == 1 || view_flags.nonresident() == 1;

            fml_out += "[";

            bool need_bracket = view_flags.columns() > 0 ||
                (view_flags.columns() == 0 &&
                  (view_flags.rowType() == dataheaders ||
                    view_flags.rowType() == datatotals)
                );

            // if rowType == 0 no #Data etc is added
            if (!no_row_type && view_flags.rowType()) {
              if (need_bracket) fml_out += "[";
              if (view_flags.rowType() == data)        fml_out += "";
              if (view_flags.rowType() == all)         fml_out += "#All";
              if (view_flags.rowType() == headers)     fml_out += "#Headers";
              if (view_flags.rowType() == data2)       fml_out += "#Data";
              if (view_flags.rowType() == dataheaders) fml_out += "#Headers],[#Data";
              if (view_flags.rowType() == totals)      fml_out += "#Totals";
              if (view_flags.rowType() == datatotals)  fml_out += "#Data],[#Totals";
              if (view_flags.rowType() == current)     fml_out += "#This Row";
              if (need_bracket) fml_out += "]";
              if (view_flags.columns() > 0) fml_out += ",";
            }

            // not sure what is supposed to happen in this case?
            // have to replace colFirst with a variable name
            if (!(view_flags.invalid() == 1 || view_flags.nonresident() == 1 || view_flags.columns() == 0)) {
              // Rcpp::Rcout << "colFirst" << std::endl;
              if (view_flags.columns() > 1 || view_flags.rowType() > data) fml_out += "[";
              fml_out += colFirst < table->second.columns.size() ? escape_percent(table->second.columns[colFirst]) : std::string("#REF!");
              if (view_flags.columns() > 1 || view_flags.rowType() > data) fml_out  += "]";
            }

            // have to replace colLast with a variable name
            if ((colFirst < colLast) && !(view_flags.invalid() == 1 || view_flags.nonresident() == 1 || view_flags.columns() == 0)) {
              // Rcpp::Rcout << "colLast" << std::endl;
              fml_out += ":[";
              fml_out += colLast < table->second.columns.size() ? escape_percent(table->second.columns[colLast]) : std::string("#REF!");
              if (view_flags.columns() > 1 || view_flags.rowType() > data) fml_out  += "]";
            }

            fml_out += "]";
            fml_out += "\n";

            // Do something with this, just ... what?
            if (debug) Rprintf("PtgList: %d, %d, %d, %d\n", ixti, listIndex, colFirst, colLast);

            // if (debug)
            // Rcpp::warning("formulas with table references are not implemented.");

            break;
          }

          case PtgAttrSemi: {
            // function is volatile and has to be calculated every time the
            // workbook is opened
            if (debug) Rcpp::Rcout << "PtgAttrSemi" << std::endl;

            if ((val2  & 1) != 1) Rcpp::stop("wrong value");
            // val2[1] == 1
            // val2[2:8] == 0
            uint16_t unused = 0;
            unused = readbin(unused, sas, swapit);
            // Rcpp::Rcout << unused << std::endl;
            break;
          }

          // beg control tokens. according to manual they can be ignored
          case PtgAttrIf:
          case PtgAttrIfError:
          case PtgAttrGoTo: {
            if (debug) Rcpp::Rcout << "PtgAttrIf" <<std::endl;

            uint16_t offset = 0;

            offset = readbin(offset, sas, swapit);

            break;
          }

          case PtgAttrChoose: {
            if (debug) Rcpp::Rcout << "PtgAttrChoose" <<std::endl;

            uint16_t cOffset = 0, rgOffset = 0;

            cOffset = readbin(cOffset, sas, swapit);

            // some offsets, currently unused
            for (int16_t off = 0; off < (cOffset + 1); ++off) {
              rgOffset = readbin(rgOffset, sas, swapit);
              if (debug) Rcpp::Rcout << rgOffset << std::endl;
            }

            break;
          }
            // end control tokens

          case PtgAttrSpace: {
            uint8_t type = 0, cch = 0;

            if (((val2 >> 6) & 1) != 1) Rcpp::stop("wrong value");

            // PtgAttrSpaceType
            type = readbin(type, sas, swapit);
            // 0-6 various different types where to add the whitespace
            cch = readbin(cch, sas, swapit);

            // hm, there is also " " as operator. genius move ...
            // fml_out += "%s";
            for (uint8_t i = 0; i < cch; ++i) {
              fml_out += " ";
            }
            // fml_out += "%s";
            // fml_out += "\n";

            if (debug) Rprintf("AttrSpace: %d %d\n", type, cch);
            break;
          }

          case PtgAttrSpaceSemi: {
            // type: A PtgAttrSpaceType
            uint8_t type = 0, cch = 0;
            type = readbin(type, sas, swapit);
            cch = readbin(cch, sas, swapit);

            if (debug) Rprintf("PtgAttrSpaceSemi: %d %d\n", type, cch);
            break;
          }

          case PtgAttrSum: {
            if (debug) Rcpp::Rcout << "PtgAttrSum" << std::endl;
            // val2[1:4] == 0
            // val2[5]   == 1
            // val2[6:8] == 0
            uint16_t unused = 0;
            unused = readbin(unused, sas, swapit);
            // Rcpp::Rcout << unused << std::endl;
            fml_out += "SUM(%s)";  // maybe attr because it is a single cell function?
            fml_out += "\n";
            break;
          }

          case PtgAttrBaxcel:
          case PtgAttrBaxcel2: {
            // val1[8]   == bitSemi if Rgce is volatile
            // val2[1:4] == 0
            // val2[5]   == 1
            // val2[6:8] == 0

            uint16_t unused = 0;
            unused = readbin(unused, sas, swapit);
            Rcpp::warning("PtgAttrBaxcel: unhandled formula thing");
            break;
          }

          default: {
            Rprintf("Undefined Formula_TWO: %d %d\n", val1, val2);
            break;
          }
        }

        break;
      }

      case PtgRange: {
        if (debug) Rcpp::Rcout << ":" <<std::endl;
        fml_out += "%s:%s";
        fml_out += "\n";
        break;
      }

      case PtgUnion: {
        if (debug) Rcpp::Rcout << "," <<std::endl;
        fml_out += "%s,%s";
        fml_out += "\n";
        break;
      }

      case PtgIsect: {
        if (debug) Rcpp::Rcout << " " <<std::endl;
        fml_out += "%s %s";
        fml_out += "\n";
        break;
      }

      case PtgAdd: {
        if (debug) Rcpp::Rcout << "+" <<std::endl;
        fml_out += "%s+%s";
        fml_out += "\n";
        break;
      }

      case PtgSub: {
        if (debug) Rcpp::Rcout << "-" <<std::endl;
        fml_out += "%s-%s";
        fml_out += "\n";
        break;
      }

      case PtgMul: {
        if (debug) Rcpp::Rcout << "*" <<std::endl;
        fml_out += "%s*%s";
        fml_out += "\n";
        break;
      }

      case PtgDiv: {
        if (debug) Rcpp::Rcout << "/" <<std::endl;
        fml_out += "%s/%s";
        fml_out += "\n";
        break;
      }

      case PtgPercent: {
        if (debug) Rcpp::Rcout << "%" <<std::endl;
        fml_out += "%s%";
        fml_out += "\n";
        break;
      }

      case PtgPower: {
        if (debug) Rcpp::Rcout << "^" <<std::endl;
        fml_out += "%s^%s";
        fml_out += "\n";
        break;
      }

      case PtgConcat: {
        if (debug) Rcpp::Rcout << "&" <<std::endl;
        fml_out += "%s&amp;%s";
        fml_out += "\n";
        break;
      }

      case PtgEq: {
        if (debug) Rcpp::Rcout << "=" <<std::endl;
        fml_out += "%s=%s";
        fml_out += "\n";
        break;
      }

      case PtgGt: {
        if (debug) Rcpp::Rcout << ">" <<std::endl;
        fml_out += "%s&gt;%s";
        fml_out += "\n";
        break;
      }

      case PtgGe: {
        if (debug) Rcpp::Rcout << ">=" <<std::endl;
        fml_out += "%s&gt;=%s";
        fml_out += "\n";
        break;
      }

      case PtgLt: {
        if (debug) Rcpp::Rcout << "<" <<std::endl;
        fml_out += "%s&lt;%s";
        fml_out += "\n";
        break;
      }

      case PtgLe: {
        if (debug) Rcpp::Rcout << "<=" <<std::endl;
        fml_out += "%s&lt;=%s";
        fml_out += "\n";
        break;
      }

      case PtgNe: {
        if (debug) Rcpp::Rcout << "!=" <<std::endl;
        fml_out += "%s&lt;&gt;%s";
        fml_out += "\n";
        break;
      }

      case PtgUPlus: {
        if (debug) Rcpp::Rcout << "+val" <<std::endl;
        fml_out += "+%s";
        fml_out += "\n";
        break;
      }

      case PtgUMinus: {
        if (debug) Rcpp::Rcout << "-val" <<std::endl;
        fml_out += "-%s";
        fml_out += "\n";
        break;
      }

      case PtgParen: {
        if (debug) Rcpp::Rcout << "()" <<std::endl;
        fml_out += "(%s)";
        fml_out += "\n";
        break;
      }

      case PtgMissArg: {
        if (debug) Rcpp::Rcout << "MISSING()" <<std::endl;
        fml_out += " ";
        fml_out += "\n";
        break;
      }

      case PtgInt: {
        if (debug) Rcpp::Rcout << "PtgInt" <<std::endl;
        uint16_t integer = 0;
        integer = readbin(integer, sas, swapit);
        // Rcpp::Rcout << integer << std::endl;
        fml_out += std::to_string(integer);
        fml_out += "\n";
        break;
      }

      case PtgNum: {
        if (debug) Rcpp::Rcout << "PtgNum" <<std::endl;
        double value = Xnum(sas, swapit);
        fml_out += xls_num(value);
        fml_out += "\n";
        break;
      }

      case PtgStr: {
        if (debug) Rcpp::Rcout << "PtgStr" <<std::endl;

        std::string esc_quote = PtrStr(sas, swapit);
        // Rcpp::Rcout << esc_quote << std::endl;
        if (esc_quote == "\n") fml_out += '\"'; // + escape_quote(esc_quote) + "\"";
        else fml_out += "\"" + escape_percent(escape_xml(escape_quote(esc_quote))) + "\"";
        fml_out += "\n";

        break;
      }

      case PtgArray:
      case PtgArray2:
      case PtgArray3: {
        if (debug) Rcpp::Rcout << "PtgArray" <<std::endl;

        RgbExtra typ = PtgExtraArray;
        ptgextra.push_back(typ);

        // ptg_extra_array = true;
        uint16_t unused2 = 0;
        uint32_t unused1 = 0, unused3 = 0, unused4 = 0;
        unused1 = readbin(unused1, sas, swapit);
        unused2 = readbin(unused2, sas, swapit);
        unused3 = readbin(unused3, sas, swapit);
        unused4 = readbin(unused4, sas, swapit);

        // TODO: this saves the spot for the array. the formula is still broken:
        // in the formula parser the stack will remain in reverse order
        // something like SUM(@array@) {"myarray"} will be returned. *sigh*
        // NOTE: maybe it's better to push the formula to a string vector and find
        // and replace @array@ with array information
        fml_out += "@array@";
        fml_out += "\n";

        break;
      }

      case PtgRef:
      case PtgRef2:
      case PtgRef3: {
        if (debug) Rcpp::Rcout << "PtgRef" <<std::endl;
        // uint8_t ptg8 = 0, ptg = 0, PtgDataType = 0, null = 0;
        //
        // 2
        // Rprintf("PtgRef2: %d, %d, %d\n", ptg, PtgDataType, null);

        // val1[6:7] == PtgDataType

        fml_out += Loc(sas, swapit);
        fml_out += "\n";

        if (debug) Rcpp::Rcout << sas.tellg() << std::endl;

        break;
      }

      case PtgRef3d:
      case PtgRef3d2:
      case PtgRef3d3: {
        if (debug) Rcpp::Rcout << "PtgRef3d" <<std::endl;
        // need_ptg_revextern = true;
        RgbExtra typ = RevExtern;
        if (has_revision_record)
          ptgextra.push_back(typ);

        uint16_t ixti = 0;
        if (debug) Rprintf("XtiIndex: %d\n", ixti);
        ixti = readbin(ixti, sas, swapit);  // XtiIndex

        // a reference to a deleted sheet is only #REF!, the cells are dropped
        std::string cells = Loc(sas, swapit);
        if (ixti == 0xFFFF || ixti >= ctx.xti.size() || ctx.xti[ixti] == "#REF") {
          fml_out += "#REF!";
        } else {
          fml_out += escape_percent(ctx.xti[ixti]) + "!" + cells;
        }
        fml_out += "\n";

        if (debug) Rcpp::Rcout << sas.tellg() << std::endl;

        break;
      }

      case PtgRefN:
      case PtgRefN2:
      case PtgRefN3: {
        if (debug) Rcpp::Rcout << "PtgRefN" <<std::endl;

        // A1 notation cell
        fml_out += LocRel(sas, swapit, col, row);
        fml_out += "\n";

        break;
      }

      case PtgArea:
      case PtgArea2:
      case PtgArea3: {
        if (debug) Rcpp::Rcout << "PtgArea" <<std::endl;

        // A1 notation cell
        fml_out += Area(sas, swapit);
        fml_out += "\n";

        break;
      }

      case PtgArea3d:
      case PtgArea3d2:
      case PtgArea3d3: {
        if (debug) Rcpp::Rcout << "PtgArea3d" <<std::endl;

        // need_ptg_revextern = true;
        RgbExtra typ = RevExtern;
        if (has_revision_record)
          ptgextra.push_back(typ);

        uint16_t ixti = 0;

        ixti = readbin(ixti, sas, swapit);
        if (debug) Rprintf("ixti in PtgArea3d: %d\n", ixti);

        // a reference to a deleted sheet is only #REF!, the cells are dropped
        std::string cells = Area(sas, swapit);
        if (ixti == 0xFFFF || ixti >= ctx.xti.size() || ctx.xti[ixti] == "#REF") {
          fml_out += "#REF!";
        } else {
          fml_out += escape_percent(ctx.xti[ixti]) + "!" + cells;
        }
        fml_out += "\n";

        if (debug) Rcpp::Rcout << sas.tellg() << std::endl;

        break;
      }

      case PtgAreaN:
      case PtgAreaN2:
      case PtgAreaN3: {
        if (debug) Rcpp::Rcout << "PtgAreaN" <<std::endl;

        // A1 notation cell
        fml_out += AreaRel(sas, swapit, col, row);
        fml_out += "\n";

        break;
      }

      case PtgMemArea:
      case PtgMemArea2:
      case PtgMemArea3: {
        if (debug) Rcpp::Rcout << "PtgMemArea" <<std::endl;

        // need_ptg_extra_mem = true;
        RgbExtra typ = PtgExtraMem;
        ptgextra.push_back(typ);

        uint16_t cce = 0;
        uint32_t unused = 0;
        unused = readbin(unused, sas, swapit);
        cce = readbin(cce, sas, swapit);
        // number of bytes for PtgExtraMem section?

        break;
      }

      case PtgName:
      case PtgName2:
      case PtgName3: {
        if (debug) Rcpp::Rcout << "PtgName" <<std::endl;

        // need_ptg_revnametabid = true;
        RgbExtra typ = RevNameTabid;
        if (has_revision_record)
          ptgextra.push_back(typ);

        uint32_t nameindex = 0;
        nameindex = readbin(nameindex, sas, swapit);
        // Rcpp::Rcout << nameindex << std::endl;
        // fml_out += std::to_string(nameindex);

        if (nameindex >= 1 && nameindex <= ctx.names.size())
          fml_out += escape_percent(ctx.names[nameindex - 1]);
        else
          fml_out += "#NAME?";
        fml_out += "\n";

        break;
      }

      case PtgNameX:
      case PtgNameX2:
      case PtgNameX3: {
        if (debug) Rcpp::Rcout << "PtgNameX" <<std::endl;

        // need_ptg_revname = true;
        RgbExtra typ = RevName;
        if (has_revision_record)
          ptgextra.push_back(typ);

        // not yet found
        uint16_t ixti = 0;
        uint32_t nameindex = 0;
        ixti = readbin(ixti, sas, swapit);
        nameindex = readbin(nameindex, sas, swapit);
        // Rcpp::Rcout << nameindex << std::endl;
        // fml_out += std::to_string(ixti);
        // fml_out += std::to_string(nameindex);

        if (nameindex >= 1 && nameindex <= ctx.names.size())
          fml_out += escape_percent(ctx.names[nameindex - 1]);
        else
          fml_out += "#NAME?";
        fml_out += "\n";

        break;
      }

      case PtgRefErr:
      case PtgRefErr2:
      case PtgRefErr3: {
        if (debug) Rcpp::Rcout << "PtgRefErr" <<std::endl;

        uint16_t unused2 = 0;
        uint32_t unused1 = 0;

        unused1 = readbin(unused1, sas, swapit);
        unused2 = readbin(unused2, sas, swapit);

        fml_out += "#REF!";
        fml_out += "\n";

        break;
      }

      case PtgRefErr3d:
      case PtgRefErr3d2:
      case PtgRefErr3d3: {
        if (debug) Rcpp::Rcout << "PtgRefErr3d" <<std::endl;

        // need_ptg_revextern = true;
        RgbExtra typ = RevExtern;
        if (has_revision_record)
          ptgextra.push_back(typ);

        uint16_t ixti = 0, unused2 = 0;
        uint32_t unused1 = 0;

        ixti = readbin(ixti, sas, swapit);
        unused1 = readbin(unused1, sas, swapit);
        unused2 = readbin(unused2, sas, swapit);

        if (ixti != 0xFFFF && ixti < ctx.xti.size() && ctx.xti[ixti] != "#REF") {
          fml_out += escape_percent(ctx.xti[ixti]) + "!";
        }
        fml_out += "#REF!";
        fml_out += "\n";

        if (debug) Rcpp::Rcout << sas.tellg() << std::endl;

        break;
      }

      case PtgAreaErr:
      case PtgAreaErr2:
      case PtgAreaErr3: {
        if (debug) Rcpp::Rcout << "PtgAreaErr" <<std::endl;

        uint32_t unused1 = 0, unused2 = 0, unused3 = 0;
        unused1 = readbin(unused1, sas, swapit);
        unused2 = readbin(unused2, sas, swapit);
        unused3 = readbin(unused3, sas, swapit);

        // could not reproduce this locally
        fml_out += "#REF!";
        fml_out += "\n";

        if (debug) Rcpp::Rcout << sas.tellg() << std::endl;

        break;
      }

      case PtgAreaErr3d:
      case PtgAreaErr3d2:
      case PtgAreaErr3d3: {
        if (debug) Rcpp::Rcout << "PtgAreaErr3d" <<std::endl;

        // need_ptg_revextern = true;
        RgbExtra typ = RevExtern;
        if (has_revision_record)
          ptgextra.push_back(typ);

        uint16_t ixti = 0;
        uint32_t unused1 = 0, unused2 = 0, unused3 = 0;

        ixti = readbin(ixti, sas, swapit);
        unused1 = readbin(unused1, sas, swapit);
        unused2 = readbin(unused2, sas, swapit);
        unused3 = readbin(unused3, sas, swapit);

        if (ixti != 0xFFFF && ixti < ctx.xti.size() && ctx.xti[ixti] != "#REF") {
          fml_out += escape_percent(ctx.xti[ixti]) + "!";
        }
        fml_out += "#REF!";
        fml_out += "\n";

        if (debug) Rcpp::Rcout << sas.tellg() << std::endl;

        break;
      }

      case PtgFunc:
      case PtgFunc2:
      case PtgFunc3: {
        if (debug) Rcpp::Rcout << "PtgFunc" <<std::endl;

        uint16_t iftab = 0;
        iftab = readbin(iftab, sas, swapit);

        std::string fml = Ftab(iftab);

        fml_out += fml;
        fml_out += "\n";

        break;
      }

      case PtgFuncVar:
      case PtgFuncVar2:
      case PtgFuncVar3: {
        if (debug) Rcpp::Rcout << "PtgFuncVar" <<std::endl;

        uint8_t cparams = 0;  // number of parameters
        bool fCeFunc = 0;
        cparams = readbin(cparams, sas, swapit);

        uint16_t tab = 0;
        tab = readbin(tab, sas, swapit);
        // tab[16] == fCeFunc bool
        // tab[1:15] == tab

        // TODO add a check that Ftab() returns only functions
        // with variable number of  arguments
        fCeFunc = (tab >> 15) & 0x0001;
        tab &= 0x7FFF;
        std::string fname = fCeFunc ? Cetab(tab) : Ftab(tab);
        // the arguments are added below, a fixed argument template must not
        // contribute its own
        if (fname.find('(') != std::string::npos) fname.erase(fname.find('('));
        fml_out += fname;

        fml_out += "(";
        if (cparams) fml_out += "%s"; // RAND() needs no argument
        for (uint8_t i = 1; i < cparams; ++i) {
          fml_out += ",%s";
        }
        fml_out += ")\n";

        if (debug) Rprintf("PtgFuncVar: %d %d %d\n", cparams, tab, fCeFunc);

        break;
      }

      case PtgErr: {
        if (debug) Rcpp::Rcout << "PtgErr" <<std::endl;

        fml_out += BErr(sas, swapit);
        fml_out += "\n";
        break;
      }

      case PtgBool: {
        if (debug) Rcpp::Rcout << "PtgBool" <<std::endl;

        int8_t boolean = 0;
        boolean = readbin(boolean, sas, swapit);
        fml_out += boolean ? "TRUE" : "FALSE";
        fml_out += "\n";
        break;
      }

      case PtgExp: {
        if (debug) Rcpp::Rcout << "PtgExp" <<std::endl;

        // this is a reference to the cell that contains the shared formula
        int32_t ptg_row = UncheckedRw(sas, swapit) + 1;
        if (debug) Rcpp::Rcout << "PtgExp: " << ptg_row << std::endl;
        sharedFml = ptg_row;
        break;
      }

      case PtgMemFunc:
      case PtgMemFunc2:
      case PtgMemFunc3: {
        if (debug) Rcpp::Rcout << "PtgMemFunc" <<std::endl;

        uint16_t cce = 0;
        cce = readbin(cce, sas, swapit);  // count of bytes in the binary reference expression
        break;
      }

      case PtgMemErr:
      case PtgMemErr2:
      case PtgMemErr3: {
        if (debug) Rcpp::Rcout << "PtgMemErr" <<std::endl;

        uint8_t unused1 = 0;
        uint16_t unused2 = 0, cce = 0;

        // Error txt is already in the value field
        // fml_out += BErr(sas, swapit);
        // fml_out += "\n";

        std::string err_str = "";
        err_str = BErr(sas, swapit);

        if (debug) Rcpp::Rcout << "PtgMemErr: " << err_str << std::endl;

        unused1 = readbin(unused1, sas, swapit);
        unused2 = readbin(unused2, sas, swapit);
        cce = readbin(cce, sas, swapit);  // count of bytes in the binary reference expression

        break;
      }

      case PtgMemNoMem:
      case PtgMemNoMem2:
      case PtgMemNoMem3: {
        if (debug) Rcpp::Rcout << "PtgMemNoMem" <<std::endl;

        uint32_t unused = 0;
        unused = readbin(unused, sas, swapit);

        uint16_t cce = 0;
        cce = readbin(cce, sas, swapit);  // count of bytes in the binary reference expression

        break;
      }

      default: {
        // if (debug)
        Rcpp::warning("Undefined Formula: %d %d\n", val1, val2);
        break;
      }
    }
  }

  if (sas.tellg() != pos) {
    // somethings not correct
    Rcpp::Rcout << "[fml] unexpected position when parsing head" << std::endl;
    sas.seekg(pos, sas.beg);
  }

  return fml_out;
}

inline std::string rgcb(std::string fml_out, std::istream& sas, bool swapit, bool debug, int32_t row, std::streampos pos, std::vector<int32_t> &ptgextra) {

  int8_t val1 = 0;
  // std::vector<int32_t> ptgextra;
  // RgbExtra
  for (size_t cntr = 0; cntr < ptgextra.size(); ++cntr) {
    val1 = static_cast<int8_t>(ptgextra[cntr]);

    if (debug) Rcpp::Rcout << cntr << ": " << (int32_t)val1 << std::endl;

    switch (val1) {
      case PtgExtraCol: {
        // need_ptg_extra_col = true;
        if (debug) Rcpp::Rcout << "PtgExtraCol" << std::endl;
        int32_t ptg_col = UncheckedCol(sas, swapit);
        if (debug) Rcpp::Rcout << "cb PtgExp: " << int_to_col(ptg_col+1) << std::endl;

        fml_out += int_to_col(ptg_col + 1);
        fml_out += std::to_string(row);
        fml_out += "\n";
        break;
      }

      case PtgExtraArray: {
        if (debug) Rcpp::Rcout << "PtgExtraArray" << std::endl;

        int32_t rows = 0, cols = 0;
        // actually its DRw() and DCol(), but it does not matter?
        rows = UncheckedRw(sas, swapit);
        cols = UncheckedCol(sas, swapit);

        std::string array = "";
        std::vector<std::string> array_elems;  // (cols*rows);

        if (debug) Rcpp::Rcout << rows << ": " << cols << std::endl;

        // number of elements in row order: must be equal to rows * cols
        for (int32_t rr = 0; rr < rows; ++rr) {
          for (int32_t cc = 0; cc < cols; ++cc) {
            // blob (it is actually called this way)
            uint8_t reserved = 0;
            reserved = readbin(reserved, sas, swapit);

            if (debug) Rcpp::Rcout << (int32_t)reserved << std::endl;

            // SerBool
            if (reserved == 0x02) {
              if (debug) Rcpp::Rcout << "SerBool" << std::endl;
              uint8_t f = 0;
              f = readbin(f, sas, swapit);
              std::string val = (f == 1) ? "TRUE" : "FALSE";

              if (debug) Rcpp::Rcout << (int32_t)f << std::endl;
              array_elems.push_back(val);
            }

            // SerErr
            if (reserved == 0x04) {
              if (debug) Rcpp::Rcout << "SerErr" << std::endl;
              uint8_t reserved2 = 0;
              uint16_t reserved3 = 0;
              std::string strerr = BErr(sas, swapit);
              reserved2 = readbin(reserved2, sas, swapit);
              reserved3 = readbin(reserved3, sas, swapit);

              if (debug) Rcpp::Rcout << strerr << std::endl;
              array_elems.push_back(strerr);
            }

            // SerNum
            if (reserved == 0x00) {
              if (debug) Rcpp::Rcout << "SerNum" << std::endl;
              double xnum = 0.0;
              xnum = Xnum(sas, swapit);

              if (debug) Rcpp::Rcout << xnum << std::endl;
              array_elems.push_back(xls_num(xnum));
            }

            // SerStr
            if (reserved == 0x01) {
              if (debug) Rcpp::Rcout << "SerStr" << std::endl;
              uint16_t cch = 0;
              cch = readbin(cch, sas, swapit);
              std::string rgch(cch, '\0');
              rgch = read_xlwidestring(rgch, sas);
              rgch = "\"" + escape_percent(escape_quote(rgch)) + "\"";

              if (debug) Rcpp::Rcout << rgch << std::endl;
              array_elems.push_back(rgch);
            }
          }
        }

        array += array_elements(array_elems, rows, cols);

        size_t fi = fml_out.find("@array@");

        if (fi != std::string::npos) {
          if (debug) Rcpp::Rcout << "replacing @array@" << std::endl;
          fml_out.replace(fi, 7, array);
        } else {
          if (debug) Rcpp::Rcout << "no  @array@" <<  fml_out << std::endl;
          fml_out += array;
          fml_out += "\n";
        }

        if (debug) Rcpp::Rcout << fml_out << std::endl;

        break;
      }

      case PtgExtraMem: {
        // not sure what this is good for
        if (debug) Rcpp::Rcout << "PtgExtraMem: " << (int32_t)val1 << std::endl;

        int32_t count = 0;
        count = readbin(count, sas, swapit);

        for (int32_t cnt = 0; cnt < count; ++cnt) {
          std::vector<int32_t> ucrfx = UncheckedRfX(sas, swapit);
        }

        break;
      }

      case RevNameTabid: {
        // Rcpp::stop("Skip");
        if (debug) Rcpp::Rcout << "RevNameTabid: " << (int32_t)val1 << std::endl;
        sas.seekg(pos, sas.beg);
        break;
      }

      case RevName: {
        // Rcpp::stop("Skip");
        if (debug) Rcpp::Rcout << "RevName: " << (int32_t)val1 << std::endl;
        sas.seekg(pos, sas.beg);
        break;
      }

      case PtgExtraList: {
        // Rcpp::stop("Skip");
        if (debug) Rcpp::Rcout << "PtgExtraList: " << (int32_t)val1 << std::endl;
        sas.seekg(pos, sas.beg);
        break;
      }

      case RevExtern: {  // do i need this?
        if (debug) Rcpp::Rcout << "RevExtern" << std::endl;

        sas.seekg(pos, sas.beg);
        break;

        // I fear that I have to, but on another rainy day
        // The issue I was tackling is an array in a reference

        // uint16_t book = 0;
        // book = readbin(book, sas, swapit);
        // if ((book >> 8) & 0xFF == 0x01) {
        //   if (book & 0xFF != 0x02)
        //     Rcpp::stop("not two");
        // } else {
        //   uint8_t flags = 0;
        //   flags = readbin(flags, sas, swapit);
        //   std::string str(book, '\0');
        //   return read_xlwidestring(str, sas);
        //
        // }
      }

      default: {
        // Rcpp::stop("Skip");
        Rcpp::Rcout << "undefined cb: " << (int32_t)val1 << std::endl;
        sas.seekg(pos, sas.beg);
        break;
      }
    }
  }

  if (sas.tellg() != pos) {
    // somethings not correct
    sas.seekg(pos, sas.beg);
  }

  return fml_out;
}

inline std::string CellParsedFormula(std::istream& sas, bool swapit, bool debug, int32_t col, int32_t row, int32_t &sharedFml, bool has_revision_record, const XlsbContext& ctx) {
  // bool ptg_extra_array = false;
  uint32_t cce = 0, cb = 0;
  std::vector<int32_t> ptgextra;

  if (debug) Rcpp::Rcout << "CellParsedFormula: " << sas.tellg() << std::endl;

  cce = readbin(cce, sas, swapit);
  if (cce >= 16385) Rcpp::stop("wrong cce size");
  if (debug) Rcpp::Rcout << "cce: " << cce << std::endl;

  std::streampos pos = sas.tellg();
  // sas.seekg(cce, sas.cur);
  pos += cce;

  std::string fml_out;

  fml_out = rgce(fml_out, sas, swapit, debug, col, row, sharedFml, has_revision_record, pos, ptgextra, ctx);

  cb = readbin(cb, sas, swapit);  // is there a control bit, even if CB is empty?

  if (debug) Rcpp::Rcout << "cb: " << cb << std::endl;

  pos = sas.tellg();
  // sas.seekg(cce, sas.cur);

  pos += cb;

  if (debug) {  // #nocov start
    Rcpp::Rcout << ".";
    // Rprintf("Formula cb: %d\n", val1);
    Rprintf("%d: %d\n", (int)sas.tellg(), (int)pos);
  }  // #nocov end

  if (debug) Rcpp::Rcout << "--- formula ---\n" << fml_out << std::endl;

  fml_out = rgcb(fml_out, sas, swapit, debug, row, pos, ptgextra);

  if (debug) {  // #nocov start
    Rcpp::Rcout << "...fml..." << std::endl;
    Rcpp::Rcout << fml_out << std::endl;
  }  // #nocov end

  std::string inflix = parseRPN(fml_out);

  return inflix;
}

inline std::string FRTParsedFormula(std::istream& sas, bool swapit, bool debug, int32_t col, int32_t row, int32_t &sharedFml, bool has_revision_record, const XlsbContext& ctx) {
  // bool ptg_extra_array = false;
  uint32_t cce = 0, cb = 0;
  std::vector<int32_t> ptgextra;

  if (debug) Rcpp::Rcout << "CellParsedFormula: " << sas.tellg() << std::endl;

  cce = readbin(cce, sas, swapit);
  if (cce >= 16385) Rcpp::stop("wrong cce size");
  if (debug) Rcpp::Rcout << "cce: " << cce << std::endl;

  cb = readbin(cb, sas, swapit);  // is there a control bit, even if CB is empty?

  std::streampos pos = sas.tellg();
  pos += cce;

  std::string fml_out;

  fml_out = rgce(fml_out, sas, swapit, debug, col, row, sharedFml, has_revision_record, pos, ptgextra, ctx);

  if (debug) Rcpp::Rcout << "cb: " << cb << std::endl;

  pos = sas.tellg();
  pos += cb;

  if (debug) {  // #nocov start
    Rcpp::Rcout << ".";
    Rprintf("%d: %d\n", (int)sas.tellg(), (int)pos);
  }  // #nocov end

  if (debug) Rcpp::Rcout << "--- formula ---\n" << fml_out << std::endl;

  fml_out = rgcb(fml_out, sas, swapit, debug, row, pos, ptgextra);

  if (debug) {  // #nocov start
    Rcpp::Rcout << "...fml..." << std::endl;
    Rcpp::Rcout << fml_out << std::endl;
  }  // #nocov end

  std::string inflix = parseRPN(fml_out);

  return inflix;
}

// XFPropColor and BrtColor: flags with the type of the color (7 bits), index, tint and RGBA
inline std::string xlsb_color_attr(const std::vector<uint8_t>& d, size_t at) {
  if (at + 8 > d.size()) return std::string();
  unsigned type = (d[at] >> 1) & 0x7Fu;
  unsigned icv = d[at + 1];
  int tint = static_cast<int16_t>(static_cast<uint16_t>(d[at + 2] | (d[at + 3] << 8)));

  std::string x;
  if (type == 0) {
    return " auto=\"1\"";
  } else if (type == 1) {
    return " indexed=\"" + std::to_string(icv) + "\"";
  } else if (type == 2) {
    char hex[16];
    std::snprintf(hex, sizeof(hex), "%02X%02X%02X%02X", d[at + 7], d[at + 4], d[at + 5], d[at + 6]);
    x = std::string(" rgb=\"") + hex + "\"";
  } else if (type == 3) {
    x = " theme=\"" + std::to_string(icv) + "\"";
  } else {
    return std::string();
  }
  if (tint != 0) {
    std::stringstream stream;
    stream << std::setprecision(16) << (static_cast<double>(tint) / 32767.0);
    x += " tint=\"" + stream.str() + "\"";
  }
  return x;
}

// BrtDXF: flags, reserved and the number of XFProps, then the XFProps (type, size and data)
inline std::string xlsb_dxf(const std::vector<uint8_t>& d) {
  std::map<unsigned, size_t> props;
  if (d.size() >= 6) {
    unsigned count = static_cast<unsigned>(d[4] | (d[5] << 8));
    size_t pos = 6;
    for (unsigned i = 0; i < count && pos + 4 <= d.size(); ++i) {
      unsigned type = static_cast<unsigned>(d[pos] | (d[pos + 1] << 8));
      size_t cb = static_cast<size_t>(d[pos + 2] | (d[pos + 3] << 8));
      if (cb < 4 || pos + cb > d.size()) break;
      props[type] = pos + 4;
      pos += cb;
    }
  }

  auto u8 = [&](unsigned type, unsigned &val) {
    auto it = props.find(type);
    if (it == props.end() || it->second >= d.size()) return false;
    val = d[it->second];
    return true;
  };
  auto u16 = [&](unsigned type, unsigned &val) {
    auto it = props.find(type);
    if (it == props.end() || it->second + 2 > d.size()) return false;
    val = static_cast<unsigned>(d[it->second] | (d[it->second + 1] << 8));
    return true;
  };

  unsigned v = 0;
  std::string font, numfmt, fill, border;

  if (u16(0x19, v)) font += v >= 600 ? "<b/>" : "<b val=\"0\"/>";
  if (u8(0x1C, v)) font += v ? "<i/>" : "<i val=\"0\"/>";
  if (u8(0x1D, v)) font += v ? "<strike/>" : "<strike val=\"0\"/>";
  if (u8(0x1E, v) && v) font += "<outline/>";
  if (u8(0x1F, v) && v) font += "<shadow/>";
  if (u8(0x20, v) && v) font += "<condense/>";
  if (u8(0x21, v) && v) font += "<extend/>";
  if (u16(0x1A, v)) {
    if (v == 0) font += "<u val=\"none\"/>";
    else if (v == 1) font += "<u/>";
    else if (v == 2) font += "<u val=\"double\"/>";
    else if (v == 0x21) font += "<u val=\"singleAccounting\"/>";
    else if (v == 0x22) font += "<u val=\"doubleAccounting\"/>";
  }
  if (u16(0x1B, v)) {
    if (v == 0) font += "<vertAlign val=\"baseline\"/>";
    else if (v == 1) font += "<vertAlign val=\"superscript\"/>";
    else if (v == 2) font += "<vertAlign val=\"subscript\"/>";
  }
  if (props.count(0x24) && props[0x24] + 4 <= d.size()) {
    size_t at = props[0x24];
    unsigned twips = static_cast<unsigned>(d[at] | (d[at + 1] << 8) | (d[at + 2] << 16));
    font += "<sz val=\"" + std::to_string(twips / 20) + (twips % 20 ? ".5" : "") + "\"/>";
  }
  if (props.count(0x05)) {
    std::string attr = xlsb_color_attr(d, props[0x05]);
    if (!attr.empty()) font += "<color" + attr + "/>";
  }
  if (props.count(0x18) && props[0x18] + 2 <= d.size()) {
    size_t at = props[0x18];
    size_t cch = static_cast<size_t>(d[at] | (d[at + 1] << 8));
    std::u16string name;
    for (size_t i = 0; i < cch && at + 4 + 2 * i <= d.size(); ++i)
      name.push_back(static_cast<char16_t>(d[at + 2 + 2 * i] | (d[at + 3 + 2 * i] << 8)));
    if (!name.empty()) font += "<name val=\"" + escape_xml(to_utf8(name)) + "\"/>";
  }

  if (props.count(0x26) && props[0x26] + 2 <= d.size()) {
    size_t at = props[0x26];
    size_t cch = static_cast<size_t>(d[at] | (d[at + 1] << 8));
    std::u16string code;
    for (size_t i = 0; i < cch && at + 4 + 2 * i <= d.size(); ++i)
      code.push_back(static_cast<char16_t>(d[at + 2 + 2 * i] | (d[at + 3 + 2 * i] << 8)));
    unsigned ifmt = 0;
    if (!u16(0x29, ifmt)) ifmt = 164;
    numfmt = "<numFmt numFmtId=\"" + std::to_string(ifmt) + "\" formatCode=\"" + escape_xml(to_utf8(code)) + "\"/>";
  }

  static const char* const patterns[19] = {"none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal",
                                           "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis",
                                           "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid",
                                           "lightTrellis", "gray125", "gray0625"};
  std::string pattern, colors;
  if (u8(0x00, v) && v < 19) pattern = std::string(" patternType=\"") + patterns[v] + "\"";
  if (props.count(0x01)) {
    std::string attr = xlsb_color_attr(d, props[0x01]);
    if (!attr.empty()) colors += "<fgColor" + attr + "/>";
  }
  if (props.count(0x02)) {
    std::string attr = xlsb_color_attr(d, props[0x02]);
    if (!attr.empty()) colors += "<bgColor" + attr + "/>";
  }
  if (!pattern.empty() || !colors.empty()) fill = "<fill><patternFill" + pattern + ">" + colors + "</patternFill></fill>";

  static const char* const styles[14] = {"", "thin", "medium", "dashed", "dotted", "thick", "double", "hair",
                                         "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot",
                                         "slantDashDot"};
  static const unsigned side_type[7] = {0x08, 0x09, 0x06, 0x07, 0x0A, 0x0B, 0x0C};
  static const char* const side_name[7] = {"left", "right", "top", "bottom", "diagonal", "vertical", "horizontal"};
  for (size_t k = 0; k < 7; ++k) {
    auto it = props.find(side_type[k]);
    if (it == props.end() || it->second + 10 > d.size()) continue;
    unsigned style = static_cast<unsigned>(d[it->second + 8] | (d[it->second + 9] << 8));
    border += std::string("<") + side_name[k];
    if (style == 0 || style >= 14) {
      border += "/>";
    } else {
      border += std::string(" style=\"") + styles[style] + "\"";
      std::string attr = xlsb_color_attr(d, it->second);
      border += attr.empty() ? "/>" : "><color" + attr + "/></" + side_name[k] + ">";
    }
  }
  std::string border_attr;
  if (u8(0x0D, v) && v) border_attr += " diagonalUp=\"1\"";
  if (u8(0x0E, v) && v) border_attr += " diagonalDown=\"1\"";
  if (!border.empty()) border = "<border" + border_attr + ">" + border + "</border>";

  std::string dxf = "<dxf>";
  if (!font.empty()) dxf += "<font>" + font + "</font>";
  dxf += numfmt + fill + border + "</dxf>";
  return dxf;
}

#endif
