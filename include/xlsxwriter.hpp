#pragma once
// C++17/C++23 RAII wrapper for libxlsxwriter 1.2.5: writes new Excel files (.xlsx). Cells take plain std types, text
// is UTF-8. Workbook::save() writes the file at once, and refuses when any earlier call on a Worksheet failed, until
// clearError(): no cell is missing from a file without the program knowing. Before that only insertImage() uses a
// temporary file. Errors carry the LXW_* codes (xlsx::errc) as std::error_code.

#include <xlsxwriter.h>

#include <cerrno>
#include <chrono>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <filesystem>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <system_error>
#include <type_traits>
#include <utility>
#include <vector>
#ifdef _WIN32
#include <share.h>
#endif

namespace xlsx {

// Everything up to openFile() is shared by the C++17 and C++23 variants below: one category object, so error codes
// compare equal in a program that mixes both standards.

// The values of enum lxw_error: e.code == xlsx::errc::sheetname_already_used.
enum class errc {
    memory_malloc_failed = LXW_ERROR_MEMORY_MALLOC_FAILED,
    creating_xlsx_file = LXW_ERROR_CREATING_XLSX_FILE, // here: the temporary file for it
    creating_tmpfile = LXW_ERROR_CREATING_TMPFILE,     // also: no room to write it
    reading_tmpfile = LXW_ERROR_READING_TMPFILE,
    zip_file_operation = LXW_ERROR_ZIP_FILE_OPERATION,
    zip_parameter_error = LXW_ERROR_ZIP_PARAMETER_ERROR,
    zip_bad_zip_file = LXW_ERROR_ZIP_BAD_ZIP_FILE,
    zip_internal_error = LXW_ERROR_ZIP_INTERNAL_ERROR,
    zip_file_add = LXW_ERROR_ZIP_FILE_ADD,
    zip_close = LXW_ERROR_ZIP_CLOSE,
    feature_not_supported = LXW_ERROR_FEATURE_NOT_SUPPORTED,
    null_parameter_ignored = LXW_ERROR_NULL_PARAMETER_IGNORED,
    parameter_validation = LXW_ERROR_PARAMETER_VALIDATION,
    parameter_is_empty = LXW_ERROR_PARAMETER_IS_EMPTY,
    datetime_validation = LXW_ERROR_DATETIME_VALIDATION,
    sheetname_length_exceeded = LXW_ERROR_SHEETNAME_LENGTH_EXCEEDED,
    invalid_sheetname_character = LXW_ERROR_INVALID_SHEETNAME_CHARACTER,
    sheetname_start_end_apostrophe = LXW_ERROR_SHEETNAME_START_END_APOSTROPHE,
    sheetname_already_used = LXW_ERROR_SHEETNAME_ALREADY_USED,
    string_length_32_exceeded = LXW_ERROR_32_STRING_LENGTH_EXCEEDED,
    string_length_128_exceeded = LXW_ERROR_128_STRING_LENGTH_EXCEEDED,
    string_length_255_exceeded = LXW_ERROR_255_STRING_LENGTH_EXCEEDED,
    max_string_length_exceeded = LXW_ERROR_MAX_STRING_LENGTH_EXCEEDED,
    shared_string_index_not_found = LXW_ERROR_SHARED_STRING_INDEX_NOT_FOUND,
    worksheet_index_out_of_range = LXW_ERROR_WORKSHEET_INDEX_OUT_OF_RANGE,
    worksheet_max_url_length_exceeded = LXW_ERROR_WORKSHEET_MAX_URL_LENGTH_EXCEEDED,
    worksheet_max_number_urls_exceeded = LXW_ERROR_WORKSHEET_MAX_NUMBER_URLS_EXCEEDED,
    image_dimensions = LXW_ERROR_IMAGE_DIMENSIONS,
};

} // namespace xlsx

template <>
struct std::is_error_code_enum<xlsx::errc> : std::true_type {};

namespace xlsx {

// name() "libxlsxwriter", message() is lxw_strerror().
inline const std::error_category& category() noexcept
{
    struct Category : std::error_category {
        const char* name() const noexcept override { return "libxlsxwriter"; }
        std::string message(int c) const override
        {
            return lxw_strerror(static_cast<lxw_error>(c < 0 || c > LXW_MAX_ERRNO ? LXW_MAX_ERRNO : c));
        }
    };
    static const Category c;
    return c;
}

inline std::error_code make_error_code(errc e) noexcept { return {static_cast<int>(e), category()}; }

struct Error {
    std::error_code code; // compare: e.code == xlsx::errc::sheetname_already_used
    std::string message;  // code.message() or a clearer text, after the cell it is about: "Sheet1!B3: ..."
};

using Bytes = std::vector<std::uint8_t>;

namespace detail_shared {

template <class T>
inline constexpr bool isText = std::is_convertible_v<const T&, std::string_view>;

// A bool counts as a number, a single character does not: 'a' would become 97.
template <class T>
inline constexpr bool isNumber = std::is_arithmetic_v<T> && !std::is_same_v<T, char> && !std::is_same_v<T, wchar_t> &&
#ifdef __cpp_char8_t
                                 !std::is_same_v<T, char8_t> &&
#endif
                                 !std::is_same_v<T, char16_t> && !std::is_same_v<T, char32_t>;

// The number of a row or a column. Not a character: 'B' would be column 66.
template <class T>
inline constexpr bool isIndex = std::is_integral_v<T> && isNumber<T> && !std::is_same_v<T, bool>;

// v, or max for everything that is not an index below max: a negative one becomes very large.
template <class T>
constexpr std::uint32_t index(T v, std::uint32_t max) noexcept
{
    return static_cast<std::uintmax_t>(v) < max ? static_cast<std::uint32_t>(v) : max;
}

// The letters at the start of `s` as a column index, LXW_COL_MAX or more when there is no such column. Takes them off `s`.
constexpr std::uint32_t takeColumn(std::string_view& s) noexcept
{
    std::uint32_t n = 0; // from 1, 0: no letters yet
    for (; !s.empty() && n <= LXW_COL_MAX; s.remove_prefix(1)) {
        const char c = s.front();
        if (c >= 'A' && c <= 'Z')
            n = n * 26 + static_cast<std::uint32_t>(c - 'A') + 1;
        else if (c >= 'a' && c <= 'z')
            n = n * 26 + static_cast<std::uint32_t>(c - 'a') + 1;
        else
            break;
    }
    return n - 1; // no letters: the largest number there is
}

// The two parts of "A1:C3"; for "A1" twice the same.
constexpr std::pair<std::string_view, std::string_view> split(std::string_view s) noexcept
{
    const std::size_t colon = s.find(':');
    return colon == s.npos ? std::pair(s, s) : std::pair(s.substr(0, colon), s.substr(colon + 1));
}

} // namespace detail_shared

// The address of a cell: "B3", or {row, column} counted from 0, as in C: {2, 1}. No such cell ("B0", {-1, 0}, "XFE1")
// is not an error here but in the call that gets it: worksheet_index_out_of_range.
class Cell {
public:
    template <class R, class C, std::enable_if_t<detail_shared::isIndex<R> && detail_shared::isIndex<C>, int> = 0>
    constexpr Cell(R row, C column) noexcept
        : row_(detail_shared::index(row, LXW_ROW_MAX)), column_(detail_shared::index(column, LXW_COL_MAX))
    {
    }
    template <class T, std::enable_if_t<detail_shared::isText<T>, int> = 0>
    constexpr Cell(const T& a1) noexcept : Cell(parse(a1))
    {
    }

    constexpr std::uint32_t row() const noexcept { return row_; }
    constexpr std::uint32_t column() const noexcept { return column_; }
    constexpr bool valid() const noexcept { return row_ < LXW_ROW_MAX && column_ < LXW_COL_MAX; }

private:
    static constexpr Cell parse(std::string_view s) noexcept
    {
        const std::uint32_t column = detail_shared::takeColumn(s);
        std::uint32_t row = 0; // from 1
        for (; !s.empty() && s.front() >= '0' && s.front() <= '9' && row <= LXW_ROW_MAX; s.remove_prefix(1))
            row = row * 10 + static_cast<std::uint32_t>(s.front() - '0');
        return Cell(s.empty() ? row - 1 : LXW_ROW_MAX, column); // row 0 becomes the largest number there is
    }

    std::uint32_t row_, column_;
};

// A rectangle of cells: "A1:C3" or {"A1", "C3"} or {{0, 0}, {2, 2}}, any two opposite corners.
class Range {
public:
    constexpr Range(Cell a, Cell b) noexcept
        : first_(a.row() < b.row() ? a.row() : b.row(), a.column() < b.column() ? a.column() : b.column()),
          last_(a.row() < b.row() ? b.row() : a.row(), a.column() < b.column() ? b.column() : a.column())
    {
    }
    template <class T, std::enable_if_t<detail_shared::isText<T>, int> = 0>
    constexpr Range(const T& a1) noexcept : Range(detail_shared::split(a1).first, detail_shared::split(a1).second)
    {
    }

    constexpr Cell first() const noexcept { return first_; }
    constexpr Cell last() const noexcept { return last_; }

private:
    Cell first_, last_;
};

// Columns next to each other: "B", "B:D", 1 (counted from 0, so B too) or {1, 3}.
class Columns {
public:
    template <class C, std::enable_if_t<detail_shared::isIndex<C>, int> = 0>
    constexpr Columns(C column) noexcept : Columns(column, column)
    {
    }
    template <class C, class D, std::enable_if_t<detail_shared::isIndex<C> && detail_shared::isIndex<D>, int> = 0>
    constexpr Columns(C first, D last) noexcept
        : range_(Cell(0, detail_shared::index(first, LXW_COL_MAX)), Cell(0, detail_shared::index(last, LXW_COL_MAX)))
    {
    }
    template <class T, std::enable_if_t<detail_shared::isText<T>, int> = 0>
    constexpr Columns(const T& letters) noexcept
        : Columns(parse(detail_shared::split(letters).first), parse(detail_shared::split(letters).second))
    {
    }

    constexpr std::uint32_t first() const noexcept { return range_.first().column(); }
    constexpr std::uint32_t last() const noexcept { return range_.last().column(); }

private:
    static constexpr std::uint32_t parse(std::string_view s) noexcept
    {
        const std::uint32_t column = detail_shared::takeColumn(s);
        return s.empty() ? column : LXW_COL_MAX;
    }

    Range range_;
};

enum class Align {
    General = LXW_ALIGN_NONE, // text to the left, numbers to the right
    Left = LXW_ALIGN_LEFT,
    Center = LXW_ALIGN_CENTER,
    Right = LXW_ALIGN_RIGHT,
    Fill = LXW_ALIGN_FILL,
    Justify = LXW_ALIGN_JUSTIFY,
    CenterAcross = LXW_ALIGN_CENTER_ACROSS,
    Distributed = LXW_ALIGN_DISTRIBUTED,
};

enum class VAlign {
    Bottom = LXW_ALIGN_VERTICAL_BOTTOM,
    Top = LXW_ALIGN_VERTICAL_TOP,
    Center = LXW_ALIGN_VERTICAL_CENTER,
    Justify = LXW_ALIGN_VERTICAL_JUSTIFY,
    Distributed = LXW_ALIGN_VERTICAL_DISTRIBUTED,
};

enum class Border {
    None = LXW_BORDER_NONE,
    Thin = LXW_BORDER_THIN,
    Medium = LXW_BORDER_MEDIUM,
    Dashed = LXW_BORDER_DASHED,
    Dotted = LXW_BORDER_DOTTED,
    Thick = LXW_BORDER_THICK,
    Double = LXW_BORDER_DOUBLE,
    Hair = LXW_BORDER_HAIR,
    MediumDashed = LXW_BORDER_MEDIUM_DASHED,
    DashDot = LXW_BORDER_DASH_DOT,
    MediumDashDot = LXW_BORDER_MEDIUM_DASH_DOT,
    DashDotDot = LXW_BORDER_DASH_DOT_DOT,
    MediumDashDotDot = LXW_BORDER_MEDIUM_DASH_DOT_DOT,
    SlantDashDot = LXW_BORDER_SLANT_DASH_DOT,
};

// What a format looks like: fill it in and give it to Workbook::addFormat().
struct Style {
    bool bold = false;
    bool italic = false;
    bool underline = false;
    bool strikeout = false;
    std::string fontName;                    // empty: Calibri
    double fontSize = 11;                    // 1 .. 409
    std::optional<std::uint32_t> fontColor;  // 0xRRGGBB, also black: 0
    std::optional<std::uint32_t> background; // 0xRRGGBB
    std::string numberFormat;                // as in Excel, in English: "#,##0.00", "yyyy-mm-dd"; at most 127 bytes
    Align align = Align::General;
    VAlign verticalAlign = VAlign::Bottom;
    bool wrap = false; // break long text into lines
    Border top = Border::None, bottom = Border::None, left = Border::None, right = Border::None;
    std::optional<std::uint32_t> borderColor; // 0xRRGGBB, of all four
};

namespace detail_shared {

// What a Workbook shares with its Worksheets and Formats, so that these can outlive it.
struct State {
    State() = default;
    State(const State&) = delete;
    State& operator=(const State&) = delete;
    ~State()
    {
        discard();
        std::free(const_cast<char*>(file));
    }
    void discard() noexcept
    {
        if (book)
            lxw_workbook_free(std::exchange(book, nullptr));
    }

    lxw_workbook* book = nullptr; // NULL once it is saved or gone
    const char* file = nullptr;   // the finished .xlsx: C allocates it when it closes the book
    std::size_t size = 0;
    std::optional<Error> error; // the first one of a call that gives no value
};

// The code point at s[i], and i moved behind it. ~0 for a byte that is not valid UTF-8.
inline std::uint32_t next(std::string_view s, std::size_t& i) noexcept
{
    const auto at = [s](std::size_t k) { return static_cast<std::uint32_t>(static_cast<unsigned char>(s[k])); };
    const std::uint32_t lead = at(i++);
    if (lead < 0x80)
        return lead;
    const std::size_t more = lead >= 0xF0 ? 3 : lead >= 0xE0 ? 2 : 1;
    if (lead < 0xC2 || lead > 0xF4 || s.size() - i < more)
        return ~0u;
    std::uint32_t c = lead & (0x3Fu >> more);
    for (std::size_t k = 0; k < more; ++k) {
        if ((at(i + k) & 0xC0) != 0x80)
            return ~0u;
        c = c << 6 | (at(i + k) & 0x3F);
    }
    if ((more == 2 && c < 0x800) || (more == 3 && c < 0x10000) || c > 0x10FFFF || (c >= 0xD800 && c <= 0xDFFF))
        return ~0u; // too long a form, too large or half of a UTF-16 pair
    i += more;
    return c;
}

// For comparing sheet names as Excel does, without regard to case. C does this for ASCII only.
// shortcut: Latin letters up to U+017F (so also Polish), Greek without accents and the Cyrillic of Slavic languages; all
// of Unicode when somebody needs it.
constexpr std::uint32_t lower(std::uint32_t c) noexcept
{
    if ((c >= 'A' && c <= 'Z') || (c >= 0xC0 && c <= 0xDE && c != 0xD7) || (c >= 0x391 && c <= 0x3A9) ||
        (c >= 0x410 && c <= 0x42F))
        return c + 32;
    if (c >= 0x400 && c <= 0x40F)
        return c + 80;
    if (c == 0x178) // the capital of U+00FF
        return 0xFF;
    if ((c >= 0x100 && c <= 0x137 && c != 0x130 && c != 0x131) || (c >= 0x14A && c <= 0x177) ||
        (c >= 0x48A && c <= 0x4BF))
        return c | 1; // pairs: the even one is the capital
    if ((c >= 0x139 && c <= 0x148) || (c >= 0x179 && c <= 0x17E))
        return c + (c & 1); // the odd one is
    return c;
}

inline bool sameName(std::string_view a, std::string_view b) noexcept
{
    std::size_t i = 0, k = 0;
    while (i < a.size() && k < b.size())
        if (lower(next(a, i)) != lower(next(b, k)))
            return false;
    return i == a.size() && k == b.size();
}

// The text of a cell for C, which writes a control character as _x0001_ but leaves the same letters in the text as they
// are: Excel would show "_x0041_" as "A". So the first _ of such letters becomes _x005F_.
inline std::string cellText(std::string_view text)
{
    std::string s(text);
    const auto hex = [&s](std::size_t i) {
        return (s[i] >= '0' && s[i] <= '9') || (s[i] >= 'A' && s[i] <= 'F') || (s[i] >= 'a' && s[i] <= 'f');
    };
    for (std::size_t i = 0; (i = s.find("_x", i)) != s.npos; ++i)
        if (s.size() - i >= 7 && hex(i + 2) && hex(i + 3) && hex(i + 4) && hex(i + 5) &&
            (s[i + 6] == '_' || static_cast<unsigned char>(s[i + 6]) < 0x20)) {
            s.insert(i, "_x005F");
            i += 6;
        }
    return s;
}

struct Close {
    void operator()(std::FILE* f) const noexcept { std::fclose(f); }
};
using File = std::unique_ptr<std::FILE, Close>;

// Null with errno on an error. The path is not converted to a narrow string on Windows, so any letters work.
inline File openFile(const std::filesystem::path& path)
{
    if (path.native().find(std::filesystem::path::value_type()) != std::filesystem::path::string_type::npos) {
        errno = EINVAL; // C would stop at the NUL and open another file
        return {};
    }
#ifdef _WIN32
    return File(_wfsopen(path.c_str(), L"wb", _SH_DENYWR));
#else
    return File(std::fopen(path.c_str(), "wb"));
#endif
}
inline std::error_code lastError() { return {errno ? errno : EIO, std::generic_category()}; }

} // namespace detail_shared
} // namespace xlsx

// C++23: std::expected and std::span. Older: the header-only tl::expected and span-lite (which
// itself uses std::span in C++20), fetched by CMake and installed next to this header.
// Each variant opens its own inline namespace, so a program mixing C++17 and C++23 targets gets
// distinct symbols instead of one inline function name with two different return types.
#if __has_include(<version>)
#include <version>
#endif
#if defined(__cpp_lib_expected) && __cpp_lib_expected >= 202202L
#include <expected>
#include <span>
namespace xlsx { inline namespace cxx23 {
using std::expected;
using std::span;
using std::unexpected;
#else
#include <nonstd/span.hpp>
#include <tl/expected.hpp>
namespace xlsx { inline namespace cxx17 {
using nonstd::span;
using tl::expected;
using tl::unexpected;
#endif

template <class T>
using Result = expected<T, Error>;

// What a call without a value gives: a Result<void> that may be ignored, because save() reports the error anyway.
// A type of its own, since expected itself is [[nodiscard]] in C++17 and in newer standard libraries.
struct Status : Result<void> {
    Status(Result<void> r) : Result<void>(std::move(r)) {}
    Status(unexpected<Error> e) : Result<void>(std::move(e)) {}
};

// The exception API for every function: throws std::system_error(code, message). what() ends with code.message(), so
// that text is taken off the end of message.
template <class T>
T orThrow(Result<T> r)
{
    if (!r) {
        const Error& e = r.error();
        const std::string text = e.code.message();
        if (e.message == text)
            throw std::system_error(e.code);
        if (const std::size_t n = e.message.size(), t = text.size() + 2;
            n > t && e.message.compare(n - t, t, ": " + text) == 0)
            throw std::system_error(e.code, e.message.substr(0, n - t));
        throw std::system_error(e.code, e.message);
    }
    if constexpr (!std::is_void_v<T>)
        return std::move(*r);
}

// The bytes of an image: a std::string, std::string_view or literal (without the NUL at its end), a std::vector,
// std::array or span of std::uint8_t. Does not own the bytes: like a std::string_view, it is for parameters.
class Input : public span<const std::uint8_t> {
    using Span = span<const std::uint8_t>;

public:
    Input() = default;

    template <class T, std::enable_if_t<std::is_convertible_v<const T&, Span>, int> = 0>
    Input(const T& data) : Span(data)
    {
    }

    // Classes only. Not a char*: in f(p, n) the size n would be taken for the next parameter. Say
    // std::string_view(p, n).
    template <class T, std::enable_if_t<std::is_class_v<T> && !std::is_convertible_v<const T&, Span> &&
                                            std::is_convertible_v<const T&, std::string_view>, int> = 0>
    Input(const T& text)
        : Span(reinterpret_cast<const std::uint8_t*>(std::string_view(text).data()), std::string_view(text).size())
    {
    }

    // A literal or a constant array: all of it, but for one NUL at its end. A NUL inside is data.
    template <std::size_t N>
    Input(const char (&text)[N]) : Input(std::string_view(text, text[N - 1] == '\0' ? N - 1 : N))
    {
    }

    // A buffer, not text: say how much of it is data, std::string_view(buf, n).
    template <std::size_t N>
    Input(char (&)[N]) = delete;

    // {pointer, size} and {first, last}, as for a span.
    template <class It, std::enable_if_t<std::is_constructible_v<Span, It, std::size_t>, int> = 0>
    Input(It first, std::size_t size) : Span(first, size)
    {
    }
    template <class It, class End,
              std::enable_if_t<!std::is_integral_v<End> && std::is_constructible_v<Span, It, End>, int> = 0>
    Input(It first, End last) : Span(first, last)
    {
    }
};

namespace detail {

using namespace detail_shared;

inline unexpected<Error> fail(std::error_code e) { return unexpected<Error>(Error{e, e.message()}); }
inline unexpected<Error> fail(std::error_code e, const char* why) { return unexpected<Error>(Error{e, why}); }
inline unexpected<Error> invalid(const char* why) { return fail(std::make_error_code(std::errc::invalid_argument), why); }
inline unexpected<Error> movedFrom() { return invalid("the object was moved from"); }

inline Result<void> fromC(lxw_error e)
{
    if (e != LXW_NO_ERROR)
        return fail(static_cast<errc>(e));
    return {};
}

// The length of text as Excel counts it, in UTF-16 units. What XML cannot hold is an error: C would write it, and Excel
// would call the whole file damaged. Control characters are allowed only in cells, where C has an escape for them.
inline Result<std::size_t> length(std::string_view text, bool control)
{
    std::size_t units = 0;
    for (std::size_t i = 0; i < text.size(); ++units) {
        const std::uint32_t c = next(text, i);
        if (c == 0)
            return invalid("the text has a NUL character: C would cut it there");
        if (c == ~0u)
            return fail(std::make_error_code(std::errc::illegal_byte_sequence), "the text is not valid UTF-8");
        if ((c < 0x20 && c != '\t' && c != '\n' && c != '\r' && !control) || c == 0xFFFE || c == 0xFFFF)
            return invalid("the text has a character that is not allowed there");
        units += c > 0xFFFF;
    }
    return units;
}

// The merged cell r1, c1 .. r2, c2 shows only its first cell: an error when another one has a value.
inline Result<void> checkMerged(lxw_worksheet* sheet, lxw_row_t r1, lxw_col_t c1, lxw_row_t r2, lxw_col_t c2)
{
    for (lxw_row_t r = r1; r <= r2; ++r)
        if (lxw_row* const row = lxw_worksheet_find_row(sheet, r))
            for (std::uint32_t c = c1; c <= c2; ++c) {
                const lxw_cell* const cell = lxw_worksheet_find_cell_in_row(row, static_cast<lxw_col_t>(c));
                if (cell && cell->type != BLANK_CELL && (r != r1 || c != c1)) {
                    char name[LXW_MAX_CELL_NAME_LENGTH];
                    lxw_rowcol_to_cell(name, r, static_cast<lxw_col_t>(c));
                    return unexpected<Error>(Error{make_error_code(errc::parameter_validation),
                                                   std::string("the merged cell hides the value of ") + name});
                }
            }
    return {};
}

} // namespace detail

// A Style registered in one workbook, for its cells, rows and columns. A cheap handle to copy, not to be changed; a move
// is a copy too. Format() is no format. A Format of another workbook is an error in the call that gets it.
class Format {
public:
    Format() = default;
    Format(const Format&) = default;
    Format& operator=(const Format&) = default;

    // For the C functions that are not wrapped. NULL when the workbook is saved or gone.
    lxw_format* handle() const noexcept { return state_ && state_->book ? format_ : nullptr; }

private:
    friend class Workbook;
    friend class Worksheet;
    Format(std::shared_ptr<detail::State> state, lxw_format* format) noexcept : state_(std::move(state)), format_(format)
    {
    }

    std::shared_ptr<detail::State> state_;
    lxw_format* format_ = nullptr;
};

// One sheet of a Workbook. A cheap handle to copy; it may outlive the workbook, every call is an error then.
// The result of a call may be ignored: Workbook::save() reports the first error and writes no file.
class Worksheet {
public:
    // A move is a copy too: a sheet that was moved from would lose what is written to it, and nobody would know.
    Worksheet(const Worksheet&) = default;
    Worksheet& operator=(const Worksheet&) = default;

    // Text in UTF-8, at most 32767 UTF-16 units, as Excel counts. "" leaves a cell empty, with the format.
    // Errors: max_string_length_exceeded, std::errc::illegal_byte_sequence (not UTF-8), std::errc::invalid_argument (a
    // NUL), and in every call with a cell worksheet_index_out_of_range.
    Status write(Cell cell, std::string_view text, const Format& format = {})
    {
        return run(cell, format, [&]() -> Result<void> {
            if (auto n = detail::length(text, true); !n)
                return unexpected<Error>(n.error());
            if (text.empty() && !format.format_ && written(cell)) // C would leave what was there before
                return detail::fromC(worksheet_write_blank(sheet_, row(cell), column(cell),
                                                           STAILQ_FIRST(state_->book->formats)));
            return detail::fromC(worksheet_write_string(sheet_, row(cell), column(cell),
                                                        detail::cellText(text).c_str(), format.format_));
        });
    }

    // A number or a bool. Excel has only doubles, so what a double cannot hold is an error (std::errc::invalid_argument):
    // integers of 2^53 and more (write them as text), infinity and NaN.
    template <class T, std::enable_if_t<detail::isNumber<T>, int> = 0>
    Status write(Cell cell, T value, const Format& format = {})
    {
        return run(cell, format, [&]() -> Result<void> {
            if constexpr (std::is_same_v<T, bool>) {
                return detail::fromC(worksheet_write_boolean(sheet_, row(cell), column(cell), value, format.format_));
            } else {
                const double number = static_cast<double>(value);
                if (!std::isfinite(number))
                    return detail::invalid("Excel has no infinity and no NaN");
                if constexpr (std::is_integral_v<T>)
                    if (!(std::abs(number) < 9007199254740992.0))
                        return detail::invalid("an integer of 2^53 or more can lose digits in Excel: write it as text");
                return detail::fromC(worksheet_write_number(sheet_, row(cell), column(cell), number, format.format_));
            }
        });
    }

    // A date with the time of day, 1900-01-01 .. 9999-12-31. Excel shows it as a number unless the format has a
    // numberFormat like "yyyy-mm-dd hh:mm", so the format has no default. Excel knows no time zones: a time of
    // system_clock is written in UTC, a C++20 std::chrono::local_time as it is.
    // Errors: datetime_validation.
    template <class Clock, class Duration>
    Status write(Cell cell, std::chrono::time_point<Clock, Duration> time, const Format& format)
    {
#if defined(__cpp_lib_chrono) && __cpp_lib_chrono >= 201907L
        static_assert(std::is_same_v<Clock, std::chrono::system_clock> || std::is_same_v<Clock, std::chrono::local_t>);
#else
        static_assert(std::is_same_v<Clock, std::chrono::system_clock>);
#endif
        return run(cell, format, [&]() -> Result<void> {
            const double seconds = std::chrono::duration<double>(time.time_since_epoch()).count();
            if (!(seconds >= -2208988800.0 && seconds < 253402300800.0))
                return detail::fail(errc::datetime_validation, "the date is not in 1900-01-01 .. 9999-12-31");
            const auto whole = std::chrono::floor<std::chrono::seconds>(time);
            const double rest = std::chrono::duration<double>(time - whole).count();
            const double date = lxw_unixtime_to_excel_date_with_epoch(
                static_cast<std::int64_t>(whole.time_since_epoch().count()), sheet_->use_1904_epoch);
            return detail::fromC(
                worksheet_write_number(sheet_, row(cell), column(cell), date + rest / 86400, format.format_));
        });
    }
#if defined(__cpp_lib_chrono) && __cpp_lib_chrono >= 201907L
    // C takes the 30th of February for the 1st of March; here it is datetime_validation.
    Status write(Cell cell, std::chrono::year_month_day date, const Format& format)
    {
        if (!date.ok())
            return run(cell, format, [] { return Result<void>(detail::fail(errc::datetime_validation)); });
        return write(cell, std::chrono::sys_days(date), format);
    }
#endif

    // "=SUM(A1:A3)", with or without the =, in English and with commas between arguments, whatever the language of
    // Excel is. Excel computes the value when it opens the file; `result` is for programs that do not.
    // Errors: parameter_is_empty, max_string_length_exceeded (over 8192 UTF-16 units with the =).
    Status writeFormula(Cell cell, std::string_view formula, const Format& format = {}, double result = 0)
    {
        return run(cell, format, [&]() -> Result<void> {
            if (!formula.empty() && formula.front() == '=')
                formula.remove_prefix(1);
            if (formula.empty())
                return detail::fail(errc::parameter_is_empty);
            const auto n = detail::length(formula, false);
            if (!n)
                return unexpected<Error>(n.error());
            if (*n > 8191)
                return detail::fail(errc::max_string_length_exceeded,
                                    "the formula is longer than Excel's limit of 8192 characters");
            if (!std::isfinite(result))
                return detail::invalid("Excel has no infinity and no NaN");
            // C takes one = off the front, and there may be a second one in the text.
            return detail::fromC(worksheet_write_formula_num(sheet_, row(cell), column(cell),
                                                             ("=" + std::string(formula)).c_str(), format.format_,
                                                             result));
        });
    }

    // A link that shows `text`, or the address when it is empty. "https://...", "mailto:...", a place in this workbook:
    // "internal:Sheet2!A1", or another file: "external:c:\\folder\\file.xlsx". No format: blue and underlined.
    // Errors: worksheet_max_url_length_exceeded (over 2079 bytes with %20 for a space and so on),
    // worksheet_max_number_urls_exceeded (over 65530 in the sheet), null_parameter_ignored (""), parameter_is_empty
    // ("internal:"), parameter_validation (an internal link with #) and those of write().
    Status writeLink(Cell cell, std::string_view url, std::string_view text = {}, const Format& format = {})
    {
        return run(cell, format, [&]() -> Result<void> {
            const auto starts = [url](std::string_view with) { return url.substr(0, with.size()) == with; };
            const bool internal = starts("internal:"), external = starts("external:");
            if (url.empty())
                return detail::fail(errc::null_parameter_ignored);
            if ((internal || external) && url.size() == 9)
                return detail::fail(errc::parameter_is_empty);
            if (internal && url.find('#') != url.npos)
                return detail::fail(errc::parameter_validation, "libxlsxwriter cannot link to a sheet with # in its name");
            if (auto n = detail::length(url, false); !n)
                return unexpected<Error>(n.error());
            if (auto n = detail::length(text, true); !n)
                return unexpected<Error>(n.error());
            // C counts characters, without the part after #, and then cuts what is over 2079 bytes.
            const std::string address(url);
            const std::unique_ptr<char, FreeC> escaped(lxw_escape_url_characters(address.c_str(), LXW_TRUE));
            if (!escaped)
                return detail::fail(errc::memory_malloc_failed);
            if (std::string_view(escaped.get()).size() > 2079)
                return detail::fail(errc::worksheet_max_url_length_exceeded);
            if (sheet_->hlink_count >= LXW_MAX_NUMBER_URLS) // C lets one more in
                return detail::fail(errc::worksheet_max_number_urls_exceeded);

            // C would write the text as well, but for an internal link also into an attribute, unchecked and cut, and
            // for an external one with every / turned into \. So C gets only the link here, by a switch it has for images.
            std::string shown(text.empty() ? url : text);
            if (text.empty() && (internal || external || starts("mailto:")))
                shown.erase(0, shown.find(':') + 1);
            if (text.empty() && external)
                for (char& c : shown)
                    if (c == '/')
                        c = '\\';
            if (auto r = detail::fromC(worksheet_write_string(sheet_, row(cell), column(cell),
                                                              detail::cellText(shown).c_str(),
                                                              format.format_ ? format.format_ : sheet_->default_url_format));
                !r)
                return r;
            sheet_->storing_embedded_image = LXW_TRUE;
            const lxw_error e = worksheet_write_url(sheet_, row(cell), column(cell), address.c_str(), nullptr);
            sheet_->storing_embedded_image = LXW_FALSE;
            return detail::fromC(e);
        });
    }

    // Joins the cells of the range into one, writes the value there as write() does, and gives the format to all.
    // Errors: parameter_validation (a single cell, over 65535 ranges, it overlaps an earlier one, so that Excel would call
    // the file damaged, or a cell other than the first has a value, which nobody would see) and those of write().
    template <class T>
    Status merge(Range range, const T& value, const Format& format)
    {
        const Cell a = range.first(), b = range.last();
        Status r = run(a, format, [&]() -> Result<void> {
            if (!b.valid())
                return detail::fail(errc::worksheet_index_out_of_range);
            if (a.row() == b.row() && a.column() == b.column())
                return detail::fail(errc::parameter_validation, "one cell cannot be merged");
            if (sheet_->merged_range_count == 0xFFFF) // one more, and C counts from 0 and writes none of them
                return detail::fail(errc::parameter_validation, "a sheet cannot have more than 65535 merged ranges");
            // shortcut: looks at all earlier ranges, 40000 of them take 2 s; an index when somebody merges more
            for (const lxw_merged_range* m = STAILQ_FIRST(sheet_->merged_ranges); m; m = STAILQ_NEXT(m, list_pointers))
                if (a.row() <= m->last_row && m->first_row <= b.row() && a.column() <= m->last_col &&
                    m->first_col <= b.column())
                    return detail::fail(errc::parameter_validation, "the range overlaps a merged range");
            return detail::checkMerged(sheet_, row(a), column(a), row(b), column(b));
        });
        if (r) // first, so that a value that is refused leaves no merged range behind
            r = write(a, value, format);
        if (!r)
            return r;
        return run(a, format, [&]() -> Result<void> {
            // Only the range: with a format C would write a blank over the value.
            if (auto m = detail::fromC(worksheet_merge_range(sheet_, row(a), column(a), row(b), column(b), "", nullptr)); !m)
                return m;
            for (std::uint32_t i = a.row(); format.format_ && i <= b.row(); ++i)
                for (std::uint32_t k = a.column(); k <= b.column(); ++k)
                    if (i != a.row() || k != a.column())
                        worksheet_write_blank(sheet_, i, static_cast<lxw_col_t>(k), format.format_);
            return {};
        });
    }

    // Without a format, for what write() takes without one: not for a date.
    template <class T>
    auto merge(Range range, const T& value) -> decltype(this->write(range.first(), value))
    {
        return merge(range, value, Format());
    }

    // Width in characters of the default font, 0 .. 255; 0 hides the columns. The format is for cells without their
    // own. Errors: worksheet_index_out_of_range, parameter_validation (the width).
    Status setColumnWidth(Columns columns, double width, const Format& format = {})
    {
        return run(Cell(0, columns.first()), format, [&]() -> Result<void> {
            if (columns.last() >= LXW_COL_MAX)
                return detail::fail(errc::worksheet_index_out_of_range);
            if (!(width >= 0 && width <= 255))
                return detail::fail(errc::parameter_validation, "the column width is not in 0..255");
            // One by one: for "A:F" and then "C" C writes both, and Excel calls a file with overlapping columns damaged.
            for (std::uint32_t c = columns.first(); c <= columns.last(); ++c)
                if (auto r = detail::fromC(worksheet_set_column(sheet_, static_cast<lxw_col_t>(c),
                                                                static_cast<lxw_col_t>(c), width, format.format_));
                    !r)
                    return r;
            return {};
        });
    }

    // Height in points, 0 .. 409.5; 0 hides the row. 15 is the default and says nothing about the height, as in C: Excel
    // then makes a row with wrapped text higher. Rows count from 0.
    // Errors: worksheet_index_out_of_range, parameter_validation (the height).
    template <class R, std::enable_if_t<detail::isIndex<R>, int> = 0>
    Status setRowHeight(R rowIndex, double height, const Format& format = {})
    {
        return run(Cell(rowIndex, 0), format, [&]() -> Result<void> {
            if (!(height >= 0 && height <= 409.5))
                return detail::fail(errc::parameter_validation, "the row height is not in 0..409.5");
            return detail::fromC(worksheet_set_row(sheet_, row(Cell(rowIndex, 0)), height, format.format_));
        });
    }

    // Keeps the rows above the cell and the columns to its left on the screen: "A2" for a header row, "A1" for none.
    Status freezePanes(Cell cell)
    {
        return run(cell, {}, [&]() -> Result<void> {
            if (cell.row() == 0 && cell.column() == 0)
                sheet_->panes.type = NO_PANES; // C would write a pane that splits nothing
            else
                worksheet_freeze_panes(sheet_, row(cell), column(cell));
            return {};
        });
    }

    // Drop-down filters in the first row of the range. One range in a sheet: the next call replaces it.
    Status autofilter(Range range)
    {
        return run(range.first(), {}, [&]() -> Result<void> {
            const Cell a = range.first(), b = range.last();
            return detail::fromC(worksheet_autofilter(sheet_, row(a), column(a), row(b), column(b)));
        });
    }

    // A PNG, JPEG, GIF or BMP file from memory, copied, with its top left corner in the cell. Scale 1 is the size that the
    // file gives with its DPI. Only the header is looked at, not the pixels.
    // Errors: image_dimensions (another format, no size, or over 225000 pixels on the sheet), null_parameter_ignored
    // (no data), creating_tmpfile, parameter_validation (the scale), std::errc::value_too_large (4 GB or more).
    Status insertImage(Cell cell, Input image, double scale = 1)
    {
        return run(cell, {}, [&]() -> Result<void> {
            if (!(scale > 0) || !std::isfinite(scale))
                return detail::fail(errc::parameter_validation, "the scale is not a number over 0");
            if (image.size() > 0xFFFFFFFF) // C would store only the rest of the division by 2^32
                return detail::fail(std::make_error_code(std::errc::value_too_large));
            lxw_image_options options{};
            options.x_scale = options.y_scale = scale;
            if (auto r = detail::fromC(worksheet_insert_image_buffer_opt(sheet_, row(cell), column(cell), image.data(),
                                                                         image.size(), &options));
                !r)
                return r;
            // C writes the size in 1/9525 of a pixel as an int, and only when it saves.
            lxw_object_properties* p = STAILQ_FIRST(sheet_->image_props);
            while (STAILQ_NEXT(p, list_pointers)) // the last one is the new one
                p = STAILQ_NEXT(p, list_pointers);
            const double width = p->width * scale * 96 / p->x_dpi, height = p->height * scale * 96 / p->y_dpi;
            if (width > 0 && width <= 225000 && height > 0 && height <= 225000)
                return {};
            // Out of the sheet, into another workbook that C frees together with it.
            STAILQ_REMOVE(sheet_->image_props, p, lxw_object_properties, list_pointers);
            if (lxw_workbook* const bin = workbook_new(nullptr)) {
                if (lxw_worksheet* const s = workbook_add_worksheet(bin, nullptr))
                    STAILQ_INSERT_TAIL(s->image_props, p, list_pointers);
                lxw_workbook_free(bin);
            }
            return detail::fail(errc::image_dimensions);
        });
    }

    // For the C functions that are not wrapped. NULL when the workbook is saved or gone.
    lxw_worksheet* handle() const noexcept { return state_->book ? sheet_ : nullptr; }

private:
    friend class Workbook;
    struct FreeC {
        void operator()(char* p) const noexcept { std::free(p); }
    };

    Worksheet(std::shared_ptr<detail::State> state, lxw_worksheet* sheet) noexcept
        : state_(std::move(state)), sheet_(sheet)
    {
    }

    static lxw_row_t row(Cell c) noexcept { return c.row(); }
    static lxw_col_t column(Cell c) noexcept { return static_cast<lxw_col_t>(c.column()); }

    bool written(Cell cell) const
    {
        return lxw_worksheet_find_cell_in_row(lxw_worksheet_find_row(sheet_, row(cell)), column(cell)) != nullptr;
    }

    // Checks what all calls have in common, then makes the call. An error gets the name of the cell and stays for save().
    template <class Call>
    Status run(Cell cell, const Format& format, Call call)
    {
        Result<void> r;
        if (!state_->book)
            r = detail::invalid("the workbook is already saved or gone");
        else if (!cell.valid())
            r = detail::fail(errc::worksheet_index_out_of_range, "no such cell: Excel has A1 to XFD1048576");
        else if (format.format_ && format.state_ != state_)
            r = detail::invalid("the format belongs to another workbook");
        else
            r = call();
        if (!r) {
            if (state_->book && cell.valid()) {
                char name[LXW_MAX_CELL_NAME_LENGTH];
                lxw_rowcol_to_cell(name, row(cell), column(cell));
                r.error().message = std::string(sheet_->name) + "!" + name + ": " + r.error().message;
            }
            if (!state_->error)
                state_->error = r.error();
        }
        return r;
    }

    std::shared_ptr<detail::State> state_;
    lxw_worksheet* sheet_;
};

// Owns a lxw_workbook; move-only. All of it is in memory, and without save() there is no file, so a program that fails
// halfway leaves none. One workbook with its sheets and formats must not be used from two threads
// at the same time.
class Workbook {
public:
    // Errors: std::errc::not_enough_memory.
    static Result<Workbook> create()
    {
        auto state = std::make_shared<detail::State>();
        lxw_workbook_options options{};
        options.output_buffer = &state->file;
        options.output_buffer_size = &state->size;
        state->book = workbook_new_opt(nullptr, &options);
        if (!state->book)
            return detail::fail(std::make_error_code(std::errc::not_enough_memory));
        return Workbook(std::move(state));
    }

    Workbook(Workbook&&) noexcept = default;
    Workbook& operator=(Workbook&& other) noexcept
    {
        if (this != &other) {
            if (state_)
                state_->discard();
            state_ = std::move(other.state_);
        }
        return *this;
    }
    ~Workbook()
    {
        if (state_)
            state_->discard(); // the Worksheets and Formats that are left get an error from now on
    }

    // Name: 1 to 31 UTF-16 units, without [ ] : * ? / \ and control characters, no apostrophe at either end, not used
    // yet. Letter case makes no difference there, for the alphabets of detail_shared::lower(); in others two names that
    // differ in case get by, and Excel calls the file damaged. An error here does not stop save(): no Worksheet, nothing
    // to write to. Errors: parameter_is_empty, sheetname_length_exceeded, invalid_sheetname_character,
    // sheetname_start_end_apostrophe, sheetname_already_used, std::errc::illegal_byte_sequence.
    Result<Worksheet> addWorksheet(std::string_view name)
    {
        if (auto r = open(); !r)
            return unexpected<Error>(r.error());
        if (auto n = detail::length(name, true); !n)
            return unexpected<Error>(n.error());
        for (const char c : name)
            if (static_cast<unsigned char>(c) < 0x20)
                return detail::fail(errc::invalid_sheetname_character);
        const std::string copy(name);
        lxw_workbook* const book = state_->book;
        if (auto r = detail::fromC(workbook_validate_sheet_name(book, copy.c_str())); !r)
            return unexpected<Error>(r.error());
        for (const lxw_sheet* s = STAILQ_FIRST(book->sheets); s; s = STAILQ_NEXT(s, list_pointers))
            if (detail::sameName(name, s->is_chartsheet ? s->u.chartsheet->name : s->u.worksheet->name))
                return detail::fail(errc::sheetname_already_used);
        lxw_worksheet* const sheet = workbook_add_worksheet(book, copy.c_str());
        if (!sheet)
            return detail::fail(std::make_error_code(std::errc::not_enough_memory));
        // Autofilters and print areas are formulas with the name in them. C leaves 2024, A1 and R1C1 without quotes,
        // where Excel writes '2024'!$A$1. A name that C did quote is right, also with an apostrophe inside.
        const std::size_t i = copy.find_first_not_of("RrCc");
        if (sheet->quoted_name[0] != '\'' && (copy[0] == '.' || Cell(copy).valid() || i == copy.npos ||
                                              (copy[i] >= '0' && copy[i] <= '9')))
            if (char* const quoted = lxw_strdup(("'" + copy + "'").c_str())) {
                std::free(const_cast<char*>(sheet->quoted_name));
                sheet->quoted_name = quoted;
            }
        return Worksheet(state_, sheet);
    }
    // "Sheet1", "Sheet2" and so on, by the number of the sheet, as in C.
    Result<Worksheet> addWorksheet()
    {
        if (auto r = open(); !r)
            return unexpected<Error>(r.error());
        return addWorksheet("Sheet" + std::to_string(state_->book->num_worksheets + 1));
    }

    // Errors: std::errc::invalid_argument (message says what), std::errc::illegal_byte_sequence. They do not stop save().
    Result<Format> addFormat(const Style& style)
    {
        if (auto r = open(); !r)
            return unexpected<Error>(r.error());
        if (!(style.fontSize >= LXW_MIN_FONT_SIZE && style.fontSize <= LXW_MAX_FONT_SIZE))
            return detail::invalid("the font size is not in 1..409"); // C would keep 11
        for (const std::string* s : {&style.fontName, &style.numberFormat}) {
            if (auto n = detail::length(*s, false); !n)
                return unexpected<Error>(n.error());
            if (s->size() >= LXW_FORMAT_FIELD_LEN) // C would cut it
                return detail::invalid("the font name or the number format is longer than 127 bytes");
        }
        for (const auto& c : {style.fontColor, style.background, style.borderColor})
            if (c && *c > 0xFFFFFF)
                return detail::invalid("a color is not 0xRRGGBB");

        lxw_format* const f = workbook_add_format(state_->book);
        if (!f)
            return detail::fail(std::make_error_code(std::errc::not_enough_memory));
        if (style.bold)
            format_set_bold(f);
        if (style.italic)
            format_set_italic(f);
        if (style.underline)
            format_set_underline(f, LXW_UNDERLINE_SINGLE);
        if (style.strikeout)
            format_set_font_strikeout(f);
        if (!style.fontName.empty())
            format_set_font_name(f, style.fontName.c_str());
        format_set_font_size(f, style.fontSize);
        const auto color = [](std::uint32_t c) { return c ? c : std::uint32_t{LXW_COLOR_BLACK}; }; // 0 is "none" in C
        if (style.fontColor)
            format_set_font_color(f, color(*style.fontColor));
        if (style.background)
            format_set_bg_color(f, color(*style.background));
        if (!style.numberFormat.empty())
            format_set_num_format(f, style.numberFormat.c_str());
        format_set_align(f, static_cast<std::uint8_t>(style.align));
        if (style.verticalAlign != VAlign::Bottom) // the default of Excel
            format_set_align(f, static_cast<std::uint8_t>(style.verticalAlign));
        if (style.wrap)
            format_set_text_wrap(f);
        format_set_top(f, static_cast<std::uint8_t>(style.top));
        format_set_bottom(f, static_cast<std::uint8_t>(style.bottom));
        format_set_left(f, static_cast<std::uint8_t>(style.left));
        format_set_right(f, static_cast<std::uint8_t>(style.right));
        if (style.borderColor)
            format_set_border_color(f, color(*style.borderColor));
        return Format(state_, f);
    }

    // Finishes the workbook and writes it to a file, over one that is there. The workbook takes no changes after that.
    // On Windows a std::filesystem::path takes a plain "..." in the code page of the system (MSVC), not in UTF-8 as the
    // rest here: for letters outside ASCII write L"..." or, in C++20, u8"...".
    // Errors, in this order:
    // - The first one of an earlier call on a Worksheet, unless clearError() was called.
    // - parameter_validation: a merged cell hides a value written under it later. The workbook stays open: write "" there,
    //   with the format of the merged cell, and save again.
    // - creating_tmpfile, creating_xlsx_file, zip_...: the temporary files of C. The workbook is lost.
    // - std::errc: the file cannot be written (no such folder, open in Excel...). The workbook stays finished in memory and
    //   save() may be called again, also with another path. A file that cannot be opened keeps what it had; when the disk
    //   gets full in the middle, it is left empty.
    [[nodiscard]] Result<void> save(const std::filesystem::path& path)
    {
        if (auto r = finish(); !r)
            return r;
        errno = 0;
        detail::File f = detail::openFile(path);
        if (!f)
            return detail::fail(detail::lastError());
        if (std::fwrite(state_->file, 1, state_->size, f.get()) == state_->size && std::fclose(f.release()) == 0)
            return {};
        const std::error_code e = detail::lastError();
        f.reset();
        std::error_code ignored;
        std::filesystem::resize_file(path, 0, ignored);
        return detail::fail(e);
    }

    // The same, to memory.
    [[nodiscard]] Result<Bytes> toBytes()
    {
        if (auto r = finish(); !r)
            return unexpected<Error>(r.error());
        return Bytes(state_->file, state_->file + state_->size);
    }

    // Forgets the error that would stop save(): for a program that has seen it and done something about it.
    void clearError() noexcept
    {
        if (state_)
            state_->error.reset();
    }

    // For the C functions that are not wrapped (do not close it). NULL when the workbook is saved or moved from.
    lxw_workbook* handle() const noexcept { return state_ ? state_->book : nullptr; }

private:
    explicit Workbook(std::shared_ptr<detail::State> state) noexcept : state_(std::move(state)) {}

    Result<void> open() const
    {
        if (!state_)
            return detail::movedFrom();
        if (!state_->book)
            return detail::invalid("the workbook is already saved");
        return {};
    }

    // Makes state_->file, once. C frees the book here, whatever the result is.
    Result<void> finish()
    {
        if (!state_)
            return detail::movedFrom();
        detail::State& s = *state_;
        if (s.error)
            return unexpected<Error>(
                Error{s.error->code, "nothing was saved after an earlier error: " + s.error->message});
        if (s.book) {
            // merge() has looked at what was there before, this finds what was written later.
            for (lxw_worksheet* w = STAILQ_FIRST(s.book->worksheets); w; w = STAILQ_NEXT(w, list_pointers))
                for (const lxw_merged_range* m = STAILQ_FIRST(w->merged_ranges); m; m = STAILQ_NEXT(m, list_pointers))
                    if (auto r = detail::checkMerged(w, m->first_row, m->first_col, m->last_row, m->last_col); !r)
                        return unexpected<Error>(Error{r.error().code, std::string(w->name) + ": " + r.error().message});
            const lxw_error e = workbook_close(std::exchange(s.book, nullptr));
            if (e != LXW_NO_ERROR) { // after some errors C gives a file all the same, with parts missing
                std::free(const_cast<char*>(std::exchange(s.file, nullptr)));
                return detail::fromC(e);
            }
        }
        if (!s.file)
            return detail::invalid("the workbook was lost in an earlier save()");
        return {};
    }

    std::shared_ptr<detail::State> state_;
};

}} // namespace xlsx::cxx23 or xlsx::cxx17
