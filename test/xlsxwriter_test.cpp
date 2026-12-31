#undef NDEBUG // keep asserts in Release builds
#include <xlsxwriter.hpp>

#include <algorithm>
#include <cassert>
#include <chrono>
#include <cfloat>
#include <climits>
#include <clocale>
#include <cmath>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <cstring>
#include <filesystem>
#include <fstream>
#include <functional>
#include <iterator>
#include <limits>
#include <random>
#include <stdexcept>
#include <string>
#include <string_view>
#include <system_error>
#include <thread>
#include <type_traits>
#include <utility>
#include <vector>
#ifdef _MSC_VER
#include <crtdbg.h>
#endif
#ifdef __linux__
#include <csignal>
#include <sys/resource.h>
#endif

// The same calls to the wrapper and to raw libxlsxwriter must give the same .xlsx, byte for byte (with the same time of
// creation), and the same LXW_* code for bad input.
// Deliberate differences (fixes), all of them asserted below:
//  1. Text that is not UTF-8, or has a NUL or a character XML does not allow: C returns OK and writes a file that Excel
//     calls damaged, or cuts the text at the NUL.
//  2. "_x0041_" in a cell: C writes it as it is, and Excel shows "A".
//  3. A column over 65535 wraps around in C (65537 is column B). Addresses like "XFE1" or "B0" give some other cell.
//  4. NaN and infinity: C writes them, or stops in an assert. Integers a double cannot hold are refused.
//  5. A date that does not exist (30 February): C takes a day in March. Dates out of range as a unix time: C writes them.
//  6. "" over a cell that has something: C leaves the old value.
//  7. A formula that is only "=" or is over 8192 characters: C writes it.
//  8. A link over 2079 bytes: C counts characters, not the part after #, and cuts the rest. The 65531st link: C takes it.
//  9. Merged ranges that overlap: C takes them. A value in another cell than the first: C loses or hides it. The 65536th: C counts from 0 again and writes none. A text too long for a merged cell: C ignores the error.
// 10. Columns are set one by one: C writes overlapping ranges.
// 11. Sheet names that differ only in the case of a letter outside ASCII, and names with control characters: C takes them.
// 12. Font names and number formats over 127 bytes: C cuts them. A font size out of range: C ignores it. Black: C takes
//     0 for "no color". A format of another workbook: C takes it.
// 13. Widths and heights out of Excel's range: C writes them. Freezing at A1: C writes a pane that splits nothing.
// 14. An error of any write stops save(): C's workbook_close() knows nothing about it.
// 15. A failed save() leaves no complete file and can be repeated; C has freed everything by then.
// 16. No room for the temporary files: C zips what is there and returns OK (fixed in CMakeLists.txt).
// 17. Images with a wrong length in the header: on Windows C never returns (fixed in CMakeLists.txt). Images too large
//     to place: the numbers overflow in C. A cell outside of the sheet: C takes it.
// 18. The text of an internal link: C puts it in an attribute too, without its escape for control characters and cut at
//     2079 bytes. In the text of an external link C turns / into \\. A link to a sheet with # in its name is cut there.
// 19. A sheet named 2024, A1 or R1C1 with an autofilter: C writes the name without quotes in a formula.
// 20. The digits of a number: C reads behind a table, so the last one depends on luck (fixed in CMakeLists.txt).

extern "C" void emyg_dtoa(double value, char* buffer); // how libxlsxwriter writes numbers, as we build it

namespace fs = std::filesystem;
using namespace std::chrono_literals;
using xlsx::Bytes;
using xlsx::errc;
using xlsx::Workbook;
using xlsx::Worksheet;

static int cases = 0, errors = 0;

static_assert(xlsx::Cell("A1").row() == 0 && xlsx::Cell("A1").column() == 0);
static_assert(xlsx::Cell("xfd1048576").row() == 1048575 && xlsx::Cell("XFD1048576").column() == 16383);
static_assert(xlsx::Range("C5:A2").first().row() == 1 && xlsx::Range("C5:A2").last().column() == 2);
static_assert(xlsx::Columns("D:B").first() == 1 && xlsx::Columns("D:B").last() == 3 && xlsx::Columns(2).last() == 2);
static_assert(!std::is_copy_constructible_v<Workbook> && std::is_nothrow_move_assignable_v<Workbook>);

// A pointer must not become a bool, nor a character a number.
template <class T, class = void>
constexpr bool canWrite = false;
template <class T>
constexpr bool canWrite<T, std::void_t<decltype(std::declval<Worksheet&>().write("A1", std::declval<T>()))>> = true;
static_assert(canWrite<const char*> && canWrite<std::string> && canWrite<const char (&)[4]> && canWrite<bool>);
static_assert(canWrite<int> && canWrite<unsigned long long> && canWrite<float> && canWrite<std::uint8_t>);
static_assert(!canWrite<char> && !canWrite<wchar_t> && !canWrite<int*> && !canWrite<const void*>);
static_assert(!canWrite<std::chrono::system_clock::time_point>); // a date needs a format
template <class T, class = void>
constexpr bool canMerge = false;
template <class T>
constexpr bool canMerge<T, std::void_t<decltype(std::declval<Worksheet&>().merge("A1:B1", std::declval<T>()))>> = true;
static_assert(canMerge<const char (&)[4]> && canMerge<int> && !canMerge<std::chrono::system_clock::time_point>);
// 'B' is not column 66.
static_assert(!std::is_constructible_v<xlsx::Columns, char> && !std::is_constructible_v<xlsx::Columns, int, char>);
static_assert(!std::is_constructible_v<xlsx::Cell, int, char> && !std::is_constructible_v<xlsx::Cell, bool, int>);
static_assert(std::is_constructible_v<xlsx::Cell, std::uint8_t, std::size_t> && std::is_constructible_v<xlsx::Columns, short>);

// --- Both sides ---------------------------------------------------------------------------------------------------

static void fixTime(lxw_workbook* b)
{
    lxw_doc_properties p{};
    p.created = 1'000'000'000;
    assert(workbook_set_properties(b, &p) == LXW_NO_ERROR);
}

static Bytes rawBook(const std::function<void(lxw_workbook*)>& fill)
{
    const char* data = nullptr;
    std::size_t size = 0;
    lxw_workbook_options o{};
    o.output_buffer = &data;
    o.output_buffer_size = &size;
    lxw_workbook* b = workbook_new_opt(nullptr, &o);
    fixTime(b);
    fill(b);
    assert(workbook_close(b) == LXW_NO_ERROR);
    const Bytes r(data, data + size);
    std::free(const_cast<char*>(data));
    return r;
}

static Workbook newBook()
{
    Workbook b = xlsx::orThrow(Workbook::create());
    fixTime(b.handle());
    return b;
}

static void sameBook(const std::function<void(lxw_workbook*)>& c, const std::function<void(Workbook&)>& cpp)
{
    Workbook b = newBook();
    cpp(b);
    const Bytes ours = xlsx::orThrow(b.toBytes());
    assert(ours.size() > 1000 && ours == rawBook(c));
    ++cases;
}

using RawCall = std::function<lxw_error(lxw_worksheet*)>;
using Call = std::function<xlsx::Status(Worksheet&)>;

// One call on one sheet: the same code; when it is OK also the same file.
static void sameCall(const RawCall& c, const Call& cpp)
{
    lxw_error code = LXW_NO_ERROR;
    const Bytes theirs = rawBook([&](lxw_workbook* b) { code = c(workbook_add_worksheet(b, nullptr)); });
    Workbook b = newBook();
    Worksheet s = xlsx::orThrow(b.addWorksheet());
    const auto r = cpp(s);
    ++cases;
    if (code == LXW_NO_ERROR) {
        assert(r && xlsx::orThrow(b.toBytes()) == theirs);
        return;
    }
    ++errors;
    assert(!r && r.error().code == static_cast<errc>(code) && r.error().code.message() == lxw_strerror(code));
    const auto saved = b.toBytes(); // the error is still there
    assert(!saved && saved.error().code == r.error().code);
}

// A fix: C says OK, the wrapper has an error.
template <class E>
static void onlyWeRefuse(const RawCall& c, const Call& cpp, E expected)
{
    rawBook([&](lxw_workbook* b) { assert(c(workbook_add_worksheet(b, nullptr)) == LXW_NO_ERROR); });
    Workbook b = newBook();
    Worksheet s = xlsx::orThrow(b.addWorksheet());
    const auto r = cpp(s);
    assert(!r && r.error().code == expected && !r.error().message.empty());
    const auto saved = b.toBytes();
    assert(!saved && saved.error().code == expected);
    b.clearError(); // and nothing of it is in the file
    assert(xlsx::orThrow(b.toBytes()) == rawBook([](lxw_workbook* w) { workbook_add_worksheet(w, nullptr); }));
    ++cases;
    ++errors;
}

template <class T>
static std::string repeat(const T& s, std::size_t n)
{
    std::string r;
    while (n--)
        r += s;
    return r;
}

// The header of a PNG file, which is all that libxlsxwriter reads. ppu: pixels per meter, 0 for no such chunk;
// down: the same for the height, 0 for no difference.
static std::string png(std::uint32_t width, std::uint32_t height, std::uint32_t ppu = 0, std::uint32_t down = 0)
{
    const auto number = [](std::uint32_t n) {
        return std::string{static_cast<char>(n >> 24), static_cast<char>(n >> 16), static_cast<char>(n >> 8), static_cast<char>(n)};
    };
    std::string s = "\x89PNG\r\n\x1A\n" + number(13) + "IHDR" + number(width) + number(height) + std::string(9, 'x');
    if (ppu)
        s += number(9) + "pHYs" + number(ppu) + number(down ? down : ppu) + std::string("\1xxxx", 5);
    return s + number(0) + "IENDxxxx";
}

// --- Cells --------------------------------------------------------------------------------------------------------

static void testText()
{
    const std::string emoji = "\xF0\x9F\x98\x80", polish = "Za\xC5\xBC\xC3\xB3\xC5\x82\xC4\x87 g\xC4\x99\xC5\x9Bl\xC4\x85";
    const std::string texts[] = {
        "", "a", "<b>&amp;\"'</b>", "a\nb\tc", " in front", "behind ", "=1+1", polish, emoji, "\xEF\xBB\xBF" "bom",
        "\x01\x02\x1F\x7F\r", "_x0041", "_x004G_", "x0041_", "_X0041_", "__", "_x", "]]>", "<!--", "1.5", "TRUE",
        std::string(32767, 'x'), std::string(32768, 'x'), repeat("\xC5\xBC", 32767), repeat("\xC5\xBC", 32768),
        repeat(emoji, 16383) + "x", repeat(emoji, 16384), std::string(100000, 'y'), std::string(32767, '&'),
        std::string(32767, '\x01'), "\xEF\xBF\xBD", "\xF4\x8F\xBF\xBD", "\xED\x9F\xBF", "\xEE\x80\x80", "\xE0\xA0\x80",
        "\xF0\x90\x80\x80", "\xC2\x80",
    };
    for (const std::string& t : texts) {
        sameCall([&](lxw_worksheet* s) { return worksheet_write_string(s, 1, 2, t.c_str(), nullptr); },
                 [&](Worksheet& s) { return s.write("C2", t); });
        sameBook(
            [&](lxw_workbook* b) {
                lxw_format* f = workbook_add_format(b);
                format_set_bold(f);
                if (worksheet_write_string(workbook_add_worksheet(b, nullptr), 0, 0, t.c_str(), f) != LXW_NO_ERROR)
                    ++errors;
            },
            [&](Workbook& b) {
                xlsx::Style style;
                style.bold = true;
                const auto f = xlsx::orThrow(b.addFormat(style));
                if (!xlsx::orThrow(b.addWorksheet()).write("A1", t, f))
                    b.clearError();
            });
    }

    // Fix 1
    for (const char* t : {"\x80", "\xFF", "a\xC5", "\xC0\x80", "\xC1\xBF", "\xE0\x80\x80", "\xE0\x9F\xBF", "\xE2\x82",
                          "\xED\xA0\x80", "\xED\xBF\xBF", "\xF0\x80\x80\x80", "\xF0\x8F\xBF\xBF", "\xF0\x9F\x98",
                          "\xF4\x90\x80\x80", "\xF5\x80\x80\x80", "\xC5x", "\xE2\x82x", "\xF0\x9F\x98x", "ok\xB3"}) {
        const auto bad = std::errc::illegal_byte_sequence;
        onlyWeRefuse([&](lxw_worksheet* s) { return worksheet_write_string(s, 0, 0, t, nullptr); },
                     [&](Worksheet& s) { return s.write("A1", t); }, bad);
        onlyWeRefuse([&](lxw_worksheet* s) { return worksheet_write_formula(s, 0, 0, t, nullptr); },
                     [&](Worksheet& s) { return s.writeFormula("A1", t); }, bad);
        onlyWeRefuse([&](lxw_worksheet* s) { return worksheet_write_url(s, 0, 0, t, nullptr); },
                     [&](Worksheet& s) { return s.writeLink("A1", t); }, bad);
        onlyWeRefuse([&](lxw_worksheet* s) { return worksheet_write_url_opt(s, 0, 0, "http://a", nullptr, t, nullptr); },
                     [&](Worksheet& s) { return s.writeLink("A1", "http://a", t); }, bad);
    }
    for (const std::string_view t : {std::string_view("\xEF\xBF\xBE"), std::string_view("\xEF\xBF\xBF"),
                                     std::string_view("a\0b", 3), std::string_view("a\0", 2)})
        onlyWeRefuse([&](lxw_worksheet* s) { return worksheet_write_string(s, 0, 0, std::string(t).c_str(), nullptr); },
                     [&](Worksheet& s) { return s.write("A1", t); }, std::errc::invalid_argument);

    // Fix 2: the same file as C makes of a text that already has the escape
    const std::pair<const char*, const char*> escapes[] = {
        {"_x0041_", "_x005F_x0041_"},
        {"a_xaBcD_b_x0000_", "a_x005F_xaBcD_b_x005F_x0000_"},
        {"_x0041_x0042_", "_x005F_x0041_x005F_x0042_"},
        {"_x005F_", "_x005F_x005F_"},
        {"__x0041__", "__x005F_x0041__"},
        {"_x0041\x01", "_x005F_x0041\x01"},
    };
    for (const auto& [text, escaped] : escapes)
        sameCall([e = escaped](lxw_worksheet* s) { return worksheet_write_string(s, 0, 0, e, nullptr); },
                 [t = text](Worksheet& s) { return s.write("A1", t); });

    // Fix 6
    Workbook b = newBook();
    Worksheet s = xlsx::orThrow(b.addWorksheet());
    assert(s.write("B2", "old") && s.write("B2", "") && s.write("C3", ""));
    const lxw_cell* cell = lxw_worksheet_find_cell_in_row(lxw_worksheet_find_row(s.handle(), 1), 1);
    assert(cell && cell->type == BLANK_CELL);
    assert(!lxw_worksheet_find_row(s.handle(), 2) && b.toBytes());
}

static void testAddresses()
{
    const struct {
        xlsx::Cell cell;
        lxw_row_t row;
        lxw_col_t col;
    } same[] = {
        {"A1", 0, 0},
        {"b3", 2, 1},
        {"Z9", 8, 25},
        {"AA10", 9, 26},
        {"XFD1048576", 1048575, 16383},
        {{1048575, 16383}, 1048575, 16383},
        {{std::size_t{4}, 5LL}, 4, 5},
        {std::string("ZZ100"), 99, 701},
        // one over
        {{1048576, 0}, 1048576, 0},
        {{0, 16384}, 0, 16384},
        {{UINT_MAX, 65535}, UINT_MAX, 65535},
    };
    for (const auto& a : same)
        sameCall([&](lxw_worksheet* s) { return worksheet_write_number(s, a.row, a.col, 1, nullptr); },
                 [&](Worksheet& s) { return s.write(a.cell, 1); });

    // Fix 3: what C makes of the same address
    const char* const bad[] = {"",    "A",      "1",    "A0",     "XFE1",     "AAAA1", "A1048577",      "A1 ", " A1",
                               "A-1", "A1:B2",  "1A",   "A1B",    "$A$1",     "A+1",   "A99999999999999", "A1.5", "@1",
                               "[1",  "`1",     "{1",   "ZZZZZZZZZZZZZZZZZ1", ("\xC5\x81" "1")};
    for (const char* a : bad)
        onlyWeRefuse(
            [&](lxw_worksheet* s) {
                const lxw_error e = worksheet_write_number(s, lxw_name_to_row(a), lxw_name_to_col(a), 1, nullptr);
                assert(e == LXW_NO_ERROR || e == LXW_ERROR_WORKSHEET_INDEX_OUT_OF_RANGE);
                return LXW_NO_ERROR;
            },
            [&](Worksheet& s) { return s.write(a, 1); }, errc::worksheet_index_out_of_range);
    onlyWeRefuse([](lxw_worksheet* s) { return worksheet_write_number(s, 0, static_cast<lxw_col_t>(65537), 1, nullptr); },
                 [](Worksheet& s) { return s.write({0, 65537}, 1); }, errc::worksheet_index_out_of_range);
    for (const xlsx::Cell c : {xlsx::Cell(-1, 0), xlsx::Cell(0, -1), xlsx::Cell(LLONG_MIN, 0), xlsx::Cell(0, ULLONG_MAX),
                               xlsx::Cell(1LL << 32, 0), xlsx::Cell(static_cast<signed char>(-1), 0)})
        assert(!c.valid());

    // Every kind of call looks at the address.
    Workbook b = newBook();
    Worksheet s = xlsx::orThrow(b.addWorksheet());
    const xlsx::Format f = xlsx::orThrow(b.addFormat({}));
    const auto refused = [&](const xlsx::Status& r) {
        assert(!r && r.error().code == errc::worksheet_index_out_of_range);
        assert(!b.toBytes() && b.handle()); // still open: nothing was finished
        b.clearError();
        ++cases;
        ++errors;
    };
    refused(s.write("XFE1", ""));
    refused(s.write("XFE1", "text"));
    refused(s.write("XFE1", true));
    refused(s.write("XFE1", std::chrono::system_clock::now(), f));
    refused(s.writeFormula("XFE1", "=1"));
    refused(s.writeLink("XFE1", "http://a"));
    refused(s.freezePanes("XFE1"));
    refused(s.insertImage("XFE1", png(1, 1)));
    for (const xlsx::Range r : {xlsx::Range("A1:XFE1"), xlsx::Range("XFE1:A1"), xlsx::Range("A1:A1048577"),
                                xlsx::Range("A1:B2:C3"), xlsx::Range("A1:"), xlsx::Range(":A1"), xlsx::Range(""),
                                xlsx::Range("A:B"), xlsx::Range({0, 0}, {-1, 0})}) {
        refused(s.merge(r, 1));
        refused(s.autofilter(r));
    }
    for (const xlsx::Columns c : {xlsx::Columns("XFE"), xlsx::Columns("A:XFE"), xlsx::Columns(-1), xlsx::Columns(16384),
                                  xlsx::Columns(0, 65536), xlsx::Columns(""), xlsx::Columns("A1"), xlsx::Columns("A:"),
                                  xlsx::Columns("A:B:C"), xlsx::Columns("1")})
        refused(s.setColumnWidth(c, 10));
    refused(s.setRowHeight(1048576, 10));
    refused(s.setRowHeight(-1, 10));
    refused(s.setRowHeight(1LL << 32, 10));
    // Not one of them left a trace.
    assert(b.toBytes().value() == rawBook([](lxw_workbook* w) { workbook_add_worksheet(w, nullptr); }));
}

static void testNumbers()
{
    const double inf = std::numeric_limits<double>::infinity(), nan = std::numeric_limits<double>::quiet_NaN();
    const auto same = [](auto v) {
        sameCall([v](lxw_worksheet* s) { return worksheet_write_number(s, 0, 0, static_cast<double>(v), nullptr); },
                 [v](Worksheet& s) { return s.write("A1", v); });
    };
    for (const double v : {0.0, -0.0, 1.5, -1.5, 0.1 + 0.2, 1e15, 1e16, 1e17, 1e100, DBL_MAX, -DBL_MAX, DBL_MIN, 5e-324,
                           1.0 / 3, 123456789.123456789, 9007199254740993.0})
        same(v);
    same(0);
    same(-1);
    same(INT_MIN);
    same(UINT_MAX);
    same(1.5f);
    same(2.5L);
    same(static_cast<std::uint8_t>(200));
    same(static_cast<short>(-3));
    same((1LL << 53) - 1);
    same(-(1LL << 53) + 1);
    for (const int v : {0, 1})
        sameCall([v](lxw_worksheet* s) { return worksheet_write_boolean(s, 0, 0, v, nullptr); },
                 [v](Worksheet& s) { return s.write("A1", v == 1); });

    // Fix 4. Raw C is not asked: in Debug it would stop in an assert when it writes the file.
    const auto refused = [](const Call& call) {
        Workbook b = newBook();
        Worksheet s = xlsx::orThrow(b.addWorksheet());
        const auto r = call(s);
        assert(!r && r.error().code == std::errc::invalid_argument && !b.toBytes());
        ++cases;
        ++errors;
    };
    for (const double v : {inf, -inf, nan}) {
        refused([v](Worksheet& s) { return s.write("A1", v); });
        refused([v](Worksheet& s) { return s.write("A1", static_cast<float>(v)); });
        refused([v](Worksheet& s) { return s.writeFormula("A1", "=1", {}, v); });
    }
    for (const long long v : {1LL << 53, (1LL << 53) + 1, -(1LL << 53), LLONG_MAX, LLONG_MIN})
        refused([v](Worksheet& s) { return s.write("A1", v); });
    refused([](Worksheet& s) { return s.write("A1", ULLONG_MAX); });

    // Fix 20: every number comes back the same, with no more digits than it needs.
    const auto digits = [](double v) {
        char text[32];
        emyg_dtoa(v, text);
        assert(std::strtod(text, nullptr) == v);
        return std::string(text);
    };
    assert(digits(0.1 + 0.2) == "0.30000000000000004" && digits(0.1) == "0.1" && digits(-1.5) == "-1.5");
    assert(digits(1.1 * 1.1) == "1.2100000000000002" && digits(1e22) == "1E+22" && digits(5e-324) == "5E-324");
    std::mt19937_64 random(1);
    for (int i = 0; i < 100000; ++i) {
        const std::uint64_t bits = random();
        double v;
        std::memcpy(&v, &bits, sizeof v);
        if (std::isfinite(v))
            digits(v);
        digits(static_cast<double>(bits % 100000000) / 100);
    }
    ++cases;

    // The decimal point does not depend on the language of the program.
    const auto book = [] {
        Workbook b = newBook();
        Worksheet s = xlsx::orThrow(b.addWorksheet());
        s.write("A1", 1234.5);
        s.setColumnWidth("A", 20.5);
        s.setRowHeight(0, 20.5);
        return xlsx::orThrow(b.toBytes());
    };
    const Bytes before = book();
    for (const char* name : {"pl-PL", "pl_PL.UTF-8", "de_DE.UTF-8", "Polish_Poland.1250"})
        if (std::setlocale(LC_ALL, name)) {
            assert(std::localeconv()->decimal_point == std::string_view(","));
            assert(book() == before);
            ++cases;
        }
    std::setlocale(LC_ALL, "C");
}

static void testDates()
{
    using namespace std::chrono;
    const auto book = [](const auto& write) {
        Workbook b = newBook();
        xlsx::Style style;
        style.numberFormat = "yyyy-mm-dd hh:mm:ss";
        const xlsx::Format f = xlsx::orThrow(b.addFormat(style));
        Worksheet s = xlsx::orThrow(b.addWorksheet());
        const auto r = write(s, f);
        ++cases;
        if (!r) {
            ++errors;
            assert(r.error().code == errc::datetime_validation && !b.toBytes());
            return Bytes();
        }
        return xlsx::orThrow(b.toBytes());
    };
    const auto rawDate = [](const auto& write) {
        return rawBook([&](lxw_workbook* b) {
            lxw_format* f = workbook_add_format(b);
            format_set_num_format(f, "yyyy-mm-dd hh:mm:ss");
            assert(write(workbook_add_worksheet(b, nullptr), f) == LXW_NO_ERROR);
        });
    };
    using Seconds = time_point<system_clock, seconds>;
    // 1900-01-01, 1900-02-28, 1900-03-01 (Excel has a 29 February 1900 between them), 1969, 1970, today, 9999-12-31
    for (const std::int64_t t : {-2208988800LL, -2203977600LL, -2203891200LL, -1LL, 0LL, 86399LL, 1798070400LL, 253402300799LL})
        assert(book([t](Worksheet& s, const auto& f) { return s.write("A1", Seconds(seconds(t)), f); }) ==
               rawDate([t](lxw_worksheet* s, lxw_format* f) { return worksheet_write_unixtime(s, 0, 0, t, f); }));
    for (const std::int64_t t : {-2208988801LL, 253402300800LL, LLONG_MIN, LLONG_MAX}) // fix 5
        assert(book([t](Worksheet& s, const auto& f) { return s.write("A1", Seconds(seconds(t)), f); }).empty());
    const time_point<system_clock, duration<double>> noDate(duration<double>(std::nan("")));
    assert(book([&](Worksheet& s, const auto& f) { return s.write("A1", noDate, f); }).empty());

    // Parts of a second, against C's own calendar: 2026-12-24 12:30:15.250
    const auto t = Seconds(seconds(1798115415)) + 250ms;
    assert(book([&](Worksheet& s, const auto& f) { return s.write("A1", t, f); }) ==
           rawDate([](lxw_worksheet* s, lxw_format* f) {
               lxw_datetime d{2026, 12, 24, 12, 30, 15.25};
               return worksheet_write_datetime(s, 0, 0, &d, f);
           }));
    // A workbook that counts from 1904, which only C can switch on
    sameBook(
        [](lxw_workbook* b) {
            workbook_use_1904_epoch(b);
            lxw_datetime d{2026, 12, 24, 12, 30, 15};
            worksheet_write_datetime(workbook_add_worksheet(b, nullptr), 0, 0, &d, nullptr);
        },
        [](Workbook& b) {
            workbook_use_1904_epoch(b.handle());
            assert(xlsx::orThrow(b.addWorksheet()).write("A1", Seconds(seconds(1798115415)), xlsx::Format()));
        });
#if defined(__cpp_lib_chrono) && __cpp_lib_chrono >= 201907L
    for (const auto& [y, m, d] : {std::tuple(1900, 1, 1), std::tuple(1900, 2, 28), std::tuple(1900, 3, 1),
                                  std::tuple(2024, 2, 29), std::tuple(2026, 12, 24), std::tuple(9999, 12, 31)}) {
        const year_month_day date{year(y), month(static_cast<unsigned>(m)), day(static_cast<unsigned>(d))};
        const Bytes theirs = rawDate([y = y, m = m, d = d](lxw_worksheet* s, lxw_format* f) {
            lxw_datetime c{y, m, d, 0, 0, 0};
            return worksheet_write_datetime(s, 0, 0, &c, f);
        });
        assert(book([&](Worksheet& s, const auto& f) { return s.write("A1", date, f); }) == theirs);
        assert(book([&](Worksheet& s, const auto& f) { return s.write("A1", local_days(date), f); }) == theirs);
    }
    // Fix 5
    rawDate([](lxw_worksheet* s, lxw_format* f) {
        lxw_datetime c{2026, 2, 30, 0, 0, 0};
        return worksheet_write_datetime(s, 0, 0, &c, f);
    });
    for (const year_month_day bad : {2026y / 2 / 30, 2026y / 13 / 1, 2026y / 0 / 1, 1899y / 12 / 31, 10000y / 1 / 1})
        assert(book([&](Worksheet& s, const auto& f) { return s.write("A1", bad, f); }).empty());
#endif
}

static void testFormulasAndLinks()
{
    for (const std::string& t : {std::string("=SUM(A1:A3)"), std::string("A1&\"<b>\""), std::string("==A1"), std::string(""),
                                 "=" + std::string(8191, '1'), std::string(8191, '1'), std::string("=A1\n+\tB1")})
        sameCall([&](lxw_worksheet* s) { return worksheet_write_formula(s, 0, 0, t.c_str(), nullptr); },
                 [&](Worksheet& s) { return s.writeFormula("A1", t); });
    sameCall([](lxw_worksheet* s) { return worksheet_write_formula_num(s, 0, 0, "=1/4", nullptr, 0.25); },
             [](Worksheet& s) { return s.writeFormula("A1", "=1/4", {}, 0.25); });
    // Fix 7
    onlyWeRefuse([](lxw_worksheet* s) { return worksheet_write_formula(s, 0, 0, "=", nullptr); },
                 [](Worksheet& s) { return s.writeFormula("A1", "="); }, errc::parameter_is_empty);
    const std::string longFormula(8192, '1');
    const std::string emojis = repeat("\xF0\x9F\x98\x80", 4095); // 8190 units
    for (const std::string& t : {longFormula, emojis + "12"})
        onlyWeRefuse([&](lxw_worksheet* s) { return worksheet_write_formula(s, 0, 0, t.c_str(), nullptr); },
                     [&](Worksheet& s) { return s.writeFormula("A1", t); }, errc::max_string_length_exceeded);
    sameCall([&](lxw_worksheet* s) { return worksheet_write_formula(s, 0, 0, (emojis + "1").c_str(), nullptr); },
             [&](Worksheet& s) { return s.writeFormula("A1", emojis + "1"); });

    const std::string base = "https://example.com/";
    for (const std::string& t :
         {std::string("https://example.com/a?b=1&c=<\">#frag"), std::string("mailto:a@example.com"),
          std::string("internal:Sheet1!A5"), std::string("internal:'a b'!A5"), std::string("external:c:\\temp\\a b.xlsx"),
          std::string("external:../x/y.xlsx#Sheet2!B2"), std::string("external:./x.xlsx"),
          std::string("external:\\\\host\\share\\x.xlsx"), std::string("http://a/%"), std::string("http://a/%zz %41"),
          std::string("http://a/%\xC5\xBC"), std::string("http://a/%4\xC5\xBC"), std::string("no scheme"),
          std::string("http://\xC5\xBC\xC3\xB3\xC5\x82w.pl/\xC4\x85"), std::string(""),
          base + std::string(2079 - base.size(), 'x'), base + std::string(2080 - base.size(), 'x')}) {
        sameCall([&](lxw_worksheet* s) { return worksheet_write_url(s, 3, 3, t.c_str(), nullptr); },
                 [&](Worksheet& s) { return s.writeLink("D4", t); });
        if (t.substr(0, 9) != "internal:") // see fix 18
            sameCall([&](lxw_worksheet* s) { return worksheet_write_url_opt(s, 3, 3, t.c_str(), nullptr, "<text>", nullptr); },
                     [&](Worksheet& s) { return s.writeLink("D4", t, "<text>"); });
    }
    sameCall([](lxw_worksheet* s) {
                 return worksheet_write_url_opt(s, 0, 0, "http://a", nullptr, std::string(32768, 'x').c_str(), nullptr);
             },
             [](Worksheet& s) { return s.writeLink("A1", "http://a", std::string(32768, 'x')); });
    // Fix 8: characters are not bytes, %20 is three of them, and the part after # counts
    for (const std::string& t : {base + repeat("\xC5\xBC", 1030), base + std::string(700, ' '), "http://a#" + std::string(2071, 'x'),
                                 "internal:" + std::string(2071, 'x')})
        if (t.find(' ') == t.npos)
            onlyWeRefuse([&](lxw_worksheet* s) { return worksheet_write_url(s, 0, 0, t.c_str(), nullptr); },
                         [&](Worksheet& s) { return s.writeLink("A1", t); }, errc::worksheet_max_url_length_exceeded);
        else
            sameCall([&](lxw_worksheet* s) { return worksheet_write_url(s, 0, 0, t.c_str(), nullptr); },
                     [&](Worksheet& s) { return s.writeLink("A1", t); });
    for (const char* t : {"internal:", "external:"})
        onlyWeRefuse([&](lxw_worksheet* s) { return worksheet_write_url(s, 0, 0, t, nullptr); },
                     [&](Worksheet& s) { return s.writeLink("A1", t); }, errc::parameter_is_empty);
    for (const char* t : {"http://a\x01", "http://a\x1F/"})
        onlyWeRefuse([&](lxw_worksheet* s) { return worksheet_write_url(s, 0, 0, t, nullptr); },
                     [&](Worksheet& s) { return s.writeLink("A1", t); }, std::errc::invalid_argument);
    onlyWeRefuse([](lxw_worksheet* s) { return worksheet_write_formula(s, 0, 0, "=\"\x01\"", nullptr); },
                 [](Worksheet& s) { return s.writeFormula("A1", "=\"\x01\""); }, std::errc::invalid_argument);

    onlyWeRefuse([](lxw_worksheet* s) { return worksheet_write_url(s, 0, 0, "internal:'C#'!A1", nullptr); },
                 [](Worksheet& s) { return s.writeLink("A1", "internal:'C#'!A1"); }, errc::parameter_validation);

    // Fix 18: the text of the cell is whole, and the attributes of the link have only the address.
    const auto link = [](const char* url, const std::string& text, const std::string& inCell, const std::string& location) {
        Workbook b = newBook();
        Worksheet s = xlsx::orThrow(b.addWorksheet());
        assert(s.writeLink("B3", url, text));
        const lxw_cell* const cell = lxw_worksheet_find_cell_in_row(lxw_worksheet_find_row(s.handle(), 2), 1);
        const lxw_cell* const l = lxw_worksheet_find_cell_in_row(s.handle()->hyperlinks->cached_row, 1);
        assert(cell->type == STRING_CELL && cell->sst_string == inCell && cell->format == s.handle()->default_url_format);
        assert(l->u.string == location && (!l->user_data1 || l->user_data1 == location) && !l->user_data2);
        assert(!s.handle()->storing_embedded_image && b.toBytes());
        ++cases;
    };
    for (const std::string& t : {std::string("a\x01" "b"), repeat("\xC5\x82", 1040), std::string(3000, 'x'), std::string("1/2")}) {
        link("internal:Sheet1!A1", t, t, "Sheet1!A1");
        link("external:a.xlsx", t, t, "a.xlsx");
        link("https://example.com/", t, t, "https://example.com/");
    }
    // A refused link leaves the cell as it was.
    for (const char* bad : {"", "internal:", "http://\xFF"})
        sameBook([](lxw_workbook* b) { worksheet_write_string(workbook_add_worksheet(b, nullptr), 0, 0, "x", nullptr); },
                 [bad](Workbook& b) {
                     Worksheet s = xlsx::orThrow(b.addWorksheet());
                     assert(s.write("A1", "x") && !s.writeLink("A1", bad));
                     b.clearError();
                 });
    link("https://example.com/_x0041_", "", "https://example.com/_x005F_x0041_", "https://example.com/_x0041_");

    Workbook b = newBook();
    Worksheet s = xlsx::orThrow(b.addWorksheet());
    for (int i = 0; i < 65530; ++i)
        assert(s.writeLink({i, 0}, "http://a"));
    const auto r = s.writeLink("B1", "http://a");
    assert(!r && r.error().code == errc::worksheet_max_number_urls_exceeded);
    assert(worksheet_write_url(s.handle(), 0, 1, "http://a", nullptr) == LXW_NO_ERROR); // the 65531st
    assert(worksheet_write_url(s.handle(), 0, 2, "http://a", nullptr) == LXW_ERROR_WORKSHEET_MAX_NUMBER_URLS_EXCEEDED);
    ++cases;
    ++errors;
}

// --- The look -----------------------------------------------------------------------------------------------------

static void testFormats()
{
    using xlsx::Align;
    using xlsx::Border;
    using xlsx::VAlign;
    struct Look {
        xlsx::Style style;
        std::function<void(lxw_format*)> c;
    };
    std::vector<Look> looks;
    const auto add = [&](const auto& set, std::function<void(lxw_format*)> c) {
        xlsx::Style s;
        set(s);
        looks.push_back({s, std::move(c)});
    };
    using S = xlsx::Style;
    add([](S&) {}, [](lxw_format*) {});
    add([](S& s) { s.bold = true; }, format_set_bold);
    add([](S& s) { s.italic = true; }, format_set_italic);
    add([](S& s) { s.underline = true; }, [](lxw_format* f) { format_set_underline(f, LXW_UNDERLINE_SINGLE); });
    add([](S& s) { s.strikeout = true; }, format_set_font_strikeout);
    add([](S& s) { s.wrap = true; }, format_set_text_wrap);
    add([](S& s) { s.fontName = "Arial"; }, [](lxw_format* f) { format_set_font_name(f, "Arial"); });
    for (const double size : {1.0, 10.5, 409.0})
        add([=](S& s) { s.fontSize = size; }, [=](lxw_format* f) { format_set_font_size(f, size); });
    for (const std::uint32_t color : {0x000001u, 0xFF0000u, 0xFFFFFFu}) {
        add([=](S& s) { s.fontColor = color; }, [=](lxw_format* f) { format_set_font_color(f, color); });
        add([=](S& s) { s.background = color; }, [=](lxw_format* f) { format_set_bg_color(f, color); });
        add([=](S& s) { s.left = Border::Thick, s.borderColor = color; }, [=](lxw_format* f) {
            format_set_left(f, LXW_BORDER_THICK);
            format_set_border_color(f, color);
        });
    }
    // Black (fix 12)
    add([](S& s) { s.fontColor = 0; }, [](lxw_format* f) { format_set_font_color(f, LXW_COLOR_BLACK); });
    add([](S& s) { s.background = 0; }, [](lxw_format* f) { format_set_bg_color(f, LXW_COLOR_BLACK); });
    for (const std::string& n : {std::string("0.00"), std::string("#,##0.00 \"z\xC5\x82\""), std::string("yyyy-mm-dd"),
                                 std::string("[Red]<&>"), std::string(127, '0')})
        add([=](S& s) { s.numberFormat = n; }, [=](lxw_format* f) { format_set_num_format(f, n.c_str()); });
    const std::pair<Align, int> aligns[] = {
        {Align::Left, LXW_ALIGN_LEFT},       {Align::Center, LXW_ALIGN_CENTER},   {Align::Right, LXW_ALIGN_RIGHT},
        {Align::Fill, LXW_ALIGN_FILL},       {Align::Justify, LXW_ALIGN_JUSTIFY}, {Align::CenterAcross, LXW_ALIGN_CENTER_ACROSS},
        {Align::Distributed, LXW_ALIGN_DISTRIBUTED}};
    for (const auto& [a, c] : aligns)
        add([a = a](S& s) { s.align = a; }, [c = c](lxw_format* f) { format_set_align(f, static_cast<std::uint8_t>(c)); });
    const std::pair<VAlign, int> valigns[] = {{VAlign::Top, LXW_ALIGN_VERTICAL_TOP},
                                              {VAlign::Center, LXW_ALIGN_VERTICAL_CENTER},
                                              {VAlign::Justify, LXW_ALIGN_VERTICAL_JUSTIFY},
                                              {VAlign::Distributed, LXW_ALIGN_VERTICAL_DISTRIBUTED}};
    for (const auto& [a, c] : valigns)
        add([a = a](S& s) { s.verticalAlign = a; },
            [c = c](lxw_format* f) { format_set_align(f, static_cast<std::uint8_t>(c)); });
    for (int i = 0; i <= LXW_BORDER_SLANT_DASH_DOT; ++i) {
        const auto b = static_cast<Border>(i);
        const auto c = static_cast<std::uint8_t>(i);
        add([=](S& s) { s.top = b; }, [=](lxw_format* f) { format_set_top(f, c); });
        add([=](S& s) { s.bottom = b; }, [=](lxw_format* f) { format_set_bottom(f, c); });
        add([=](S& s) { s.left = b; }, [=](lxw_format* f) { format_set_left(f, c); });
        add([=](S& s) { s.right = b; }, [=](lxw_format* f) { format_set_right(f, c); });
    }

    // Each one alone, and all in one book on cells, a row and a column.
    for (const Look& l : looks)
        sameBook(
            [&](lxw_workbook* b) {
                lxw_format* f = workbook_add_format(b);
                l.c(f);
                worksheet_write_number(workbook_add_worksheet(b, nullptr), 0, 0, 1, f);
            },
            [&](Workbook& b) {
                const auto f = xlsx::orThrow(b.addFormat(l.style));
                assert(xlsx::orThrow(b.addWorksheet()).write("A1", 1, f));
            });
    sameBook(
        [&](lxw_workbook* b) {
            lxw_worksheet* s = workbook_add_worksheet(b, nullptr);
            lxw_col_t i = 0;
            for (const Look& l : looks) {
                lxw_format* f = workbook_add_format(b);
                l.c(f);
                worksheet_write_boolean(s, i, 0, 1, f);
                worksheet_write_blank(s, i, 1, f);
                worksheet_write_formula(s, i, 2, "=1", f);
                worksheet_write_url(s, i, 3, "http://a", f);
                worksheet_set_row(s, i, 20, f);
                worksheet_set_column(s, i, i, 12.5, f);
                ++i;
            }
        },
        [&](Workbook& b) {
            Worksheet s = xlsx::orThrow(b.addWorksheet());
            int i = 0;
            for (const Look& l : looks) {
                const auto f = xlsx::orThrow(b.addFormat(l.style));
                s.write({i, 0}, true, f);
                s.write({i, 1}, "", f);
                s.writeFormula({i, 2}, "=1", f);
                s.writeLink({i, 3}, "http://a", {}, f);
                s.setRowHeight(i, 20, f);
                s.setColumnWidth(i, 12.5, f);
                ++i;
            }
        });

    // Fix 12
    Workbook b = newBook(), other = newBook();
    const auto refused = [&](const auto& set, auto code) {
        S style;
        set(style);
        const auto f = b.addFormat(style);
        assert(!f && f.error().code == code);
        ++cases;
        ++errors;
    };
    const auto invalid = std::errc::invalid_argument;
    for (const double size : {0.0, 0.99, 409.01, -1.0, std::nan(""), HUGE_VAL})
        refused([=](S& s) { s.fontSize = size; }, invalid);
    for (const std::uint32_t c : {0x1000000u, 0xFF000000u, UINT_MAX}) {
        refused([=](S& s) { s.fontColor = c; }, invalid);
        refused([=](S& s) { s.background = c; }, invalid);
        refused([=](S& s) { s.borderColor = c; }, invalid);
    }
    for (std::string S::*text : {&S::fontName, &S::numberFormat}) {
        refused([=](S& s) { s.*text = std::string(128, '0'); }, invalid);
        refused([=](S& s) { s.*text = "a\x01"; }, invalid);
        refused([=](S& s) { s.*text = std::string("a\0", 2); }, invalid);
        refused([=](S& s) { s.*text = "\xFF"; }, std::errc::illegal_byte_sequence);
    }
    Worksheet s = xlsx::orThrow(b.addWorksheet());
    const auto r = s.write("A1", 1, xlsx::orThrow(other.addFormat({})));
    assert(!r && r.error().code == invalid);
}

static void testSheetLayout()
{
    const auto width = [](double w) {
        sameCall([w](lxw_worksheet* s) { return worksheet_set_column(s, 1, 1, w, nullptr); },
                 [w](Worksheet& s) { return s.setColumnWidth("B", w); });
        sameCall([w](lxw_worksheet* s) { return worksheet_set_row(s, 1, w, nullptr); },
                 [w](Worksheet& s) { return s.setRowHeight(1, w); });
    };
    for (const double w : {0.0, 0.5, 1.0, 8.43, 15.0, 100.25, 255.0})
        width(w);
    sameCall([](lxw_worksheet* s) { return worksheet_set_row(s, 1048575, 409.5, nullptr); },
             [](Worksheet& s) { return s.setRowHeight(1048575, 409.5); });
    // Fix 13
    for (const double w : {-0.1, 255.1, std::nan(""), HUGE_VAL})
        onlyWeRefuse([](lxw_worksheet*) { return LXW_NO_ERROR; }, [w](Worksheet& s) { return s.setColumnWidth(0, w); },
                     errc::parameter_validation);
    for (const double h : {-0.1, 409.6, std::nan(""), HUGE_VAL})
        onlyWeRefuse([](lxw_worksheet*) { return LXW_NO_ERROR; }, [h](Worksheet& s) { return s.setRowHeight(0, h); },
                     errc::parameter_validation);
    // Fix 10: "A:F", then "C": six columns, none twice
    sameCall(
        [](lxw_worksheet* s) {
            for (lxw_col_t c = 0; c < 6; ++c)
                worksheet_set_column(s, c, c, c == 2 ? 30 : 10, nullptr);
            return LXW_NO_ERROR;
        },
        [](Worksheet& s) {
            assert(s.setColumnWidth("F:A", 10));
            return s.setColumnWidth("C", 30);
        });

    for (const xlsx::Cell c : {xlsx::Cell("A2"), xlsx::Cell("B1"), xlsx::Cell("C4"), xlsx::Cell("XFD1048576")})
        sameCall(
            [c](lxw_worksheet* s) {
                worksheet_freeze_panes(s, c.row(), static_cast<lxw_col_t>(c.column()));
                return LXW_NO_ERROR;
            },
            [c](Worksheet& s) { return s.freezePanes(c); });
    sameCall([](lxw_worksheet*) { return LXW_NO_ERROR; },
             [](Worksheet& s) {
                 assert(s.freezePanes("B2"));
                 return s.freezePanes("A1");
             });

    sameCall([](lxw_worksheet* s) { return worksheet_autofilter(s, 0, 0, 10, 3); },
             [](Worksheet& s) { return s.autofilter("A1:D11"); });
    sameCall([](lxw_worksheet* s) { return worksheet_autofilter(s, 10, 3, 0, 0); },
             [](Worksheet& s) { return s.autofilter({"D11", "A1"}); });

    const auto merge = [](lxw_row_t r1, lxw_col_t c1, lxw_row_t r2, lxw_col_t c2) {
        sameCall([=](lxw_worksheet* s) { return worksheet_merge_range(s, r1, c1, r2, c2, "text", nullptr); },
                 [=](Worksheet& s) { return s.merge({{r1, c1}, {r2, c2}}, "text"); });
    };
    merge(0, 0, 0, 1);
    merge(5, 5, 2, 2);
    merge(1048574, 16382, 1048575, 16383);
    merge(3, 3, 3, 3); // one cell
    sameBook(
        [](lxw_workbook* b) {
            lxw_format* f = workbook_add_format(b);
            format_set_align(f, LXW_ALIGN_CENTER);
            lxw_worksheet* s = workbook_add_worksheet(b, nullptr);
            worksheet_merge_range(s, 0, 0, 1, 2, "title", f);
            worksheet_merge_range(s, 2, 0, 3, 2, "", f);
            worksheet_write_number(s, 2, 0, 7, f);
        },
        [](Workbook& b) {
            xlsx::Style style;
            style.align = xlsx::Align::Center;
            const auto f = xlsx::orThrow(b.addFormat(style));
            Worksheet s = xlsx::orThrow(b.addWorksheet());
            s.merge("A1:C2", "title", f);
            s.merge("A3:C4", 7, f);
        });
    // Fix 9
    for (const char* second : {"C3:D4", "D4:E5", "A1:C3", "B1:C3", "C1:C3", "E3:F4", "E5:F6", "C5:C6", "A4:Z4", "D1:D9", "A1:Z9"}) {
        Workbook b = newBook();
        Worksheet s = xlsx::orThrow(b.addWorksheet());
        assert(s.merge("C3:E5", 1)); // each of the others shares only an edge or a corner, or goes through it
        const auto r = s.merge(second, 1);
        assert(!r && r.error().code == errc::parameter_validation && !b.toBytes());
        ++cases;
        ++errors;
    }
    {
        Workbook b = newBook();
        Worksheet s = xlsx::orThrow(b.addWorksheet());
        for (const char* next : {"C3:E5", "C1:E2", "C6:E7", "A3:B5", "F3:G5", "A1:B2", "F6:G7"})
            assert(s.merge(next, 1));
        // A refused value leaves no range behind.
        assert(!s.merge("A9:B9", "\xFF") && !s.merge("A9:B9", std::string(32768, 'x')) && s.merge("A9:B9", "ok"));
        // C counts them in 16 bits.
        s.handle()->merged_range_count = 65534;
        assert(s.merge("A10:B10", 1));
        const auto r = s.merge("A11:B11", 1);
        assert(!r && r.error().code == errc::parameter_validation && s.handle()->merged_range_count == 65535);
    }
    sameBook([](lxw_workbook* b) { workbook_add_worksheet(b, nullptr); }, // a refused range: no value either
             [](Workbook& b) {
                 Worksheet s = xlsx::orThrow(b.addWorksheet());
                 assert(!s.merge("A1", 1) && !s.merge("B2:B2", "x"));
                 b.clearError();
             });
    // Values under a merged cell: before merge() and after it, with a format and without
    for (const bool withFormat : {false, true})
        for (const char* other : {"C1", "A2", "B2", "C2"}) {
            Workbook b = newBook();
            Worksheet s = xlsx::orThrow(b.addWorksheet());
            const xlsx::Format f = withFormat ? xlsx::orThrow(b.addFormat({})) : xlsx::Format();
            assert(s.write("A1", "old") && s.write(other, 1000) && s.write("D1", 1) && s.write("A3", 1));
            const auto r = s.merge("A1:C2", "title", f);
            assert(!r && r.error().code == errc::parameter_validation);
            assert(r.error().message == "Sheet1!A1: the merged cell hides the value of " + std::string(other));
            b.clearError();
            assert(s.write(other, "") && s.merge("A1:C2", "title", f)); // the first cell and those around do not count
            assert(s.write(other, true));                               // too late for merge() to see
            for (int i = 0; i < 2; ++i) {
                const auto saved = b.toBytes();
                assert(!saved && saved.error().code == errc::parameter_validation && b.handle());
                assert(saved.error().message == "Sheet1: the merged cell hides the value of " + std::string(other));
            }
            assert(s.write(other, "") && s.write("A1", "new title", f) && b.toBytes());
            cases += 2;
            errors += 2;
        }
    // Repaired with "" and the format, the file is the same as if nothing had happened.
    const auto border = [](Workbook& b, bool mistake) {
        xlsx::Style style;
        style.right = xlsx::Border::Thin;
        const xlsx::Format f = xlsx::orThrow(b.addFormat(style));
        Worksheet s = xlsx::orThrow(b.addWorksheet());
        assert(s.merge("A1:C1", 1, f));
        if (mistake)
            assert(s.write("C1", 5) && !b.toBytes() && s.write("C1", "", f));
        return xlsx::orThrow(b.toBytes());
    };
    Workbook clean = newBook(), repaired = newBook();
    assert(border(clean, false) == border(repaired, true));
    const std::string tooLong(32768, 'x');
    rawBook([&](lxw_workbook* b) {
        assert(worksheet_merge_range(workbook_add_worksheet(b, nullptr), 0, 0, 0, 1, tooLong.c_str(), nullptr) == LXW_NO_ERROR);
    });
    Workbook b = newBook();
    const auto r = xlsx::orThrow(b.addWorksheet()).merge("A1:B1", tooLong);
    assert(!r && r.error().code == errc::max_string_length_exceeded && !b.toBytes());
}

static void testImages()
{
    using std::string_literals::operator""s;
    const std::string jpeg = "\xFF\xD8\xFF\xE0\0\x10JFIF\0\1\1\1\0\x60\0\x60\0\0\xFF\xC0\0\x0B\x08\0\x20\0\x30\1\1\x11\0\xFF\xDA"s;
    const std::string gif = "GIF89a\x20\0\x10\0\0\0\0"s, bmp = "BM" + std::string(16, 'x') + "\x20\0\0\0\x10\0\0\0"s;
    const std::string images[] = {
        png(10, 20), png(1, 1), png(5000, 5000), png(100, 100, 3937), png(225000, 1), png(1, 225000), png(3, 3, 1), png(90, 90, 3937, 5000), jpeg, gif, bmp,
        // errors
        "", "x", "\x89PNG", png(0, 5), "BMxx", "GIF8", "GIF87a", "text, not an image", "\xFF\xD8", jpeg.substr(0, 25),
        png(10, 20).substr(0, 18),
    };
    for (const std::string& i : images) {
        const auto* const data = reinterpret_cast<const unsigned char*>(i.data());
        sameCall([&](lxw_worksheet* s) { return worksheet_insert_image_buffer(s, 2, 1, data, i.size()); },
                 [&](Worksheet& s) { return s.insertImage("B3", i); });
        lxw_image_options o{};
        o.x_scale = o.y_scale = 0.5;
        sameCall([&](lxw_worksheet* s) { return worksheet_insert_image_buffer_opt(s, 2, 1, data, i.size(), &o); },
                 [&](Worksheet& s) { return s.insertImage("B3", i, 0.5); });
    }
    // Two sheets, the same image twice, and column widths under it
    const std::string a = png(300, 100), c = png(30, 10);
    const auto bytes = [](const std::string& i) { return reinterpret_cast<const unsigned char*>(i.data()); };
    sameBook(
        [&](lxw_workbook* b) {
            lxw_worksheet* s = workbook_add_worksheet(b, nullptr);
            worksheet_set_column(s, 1, 1, 30, nullptr);
            worksheet_set_row(s, 1, 40, nullptr);
            worksheet_insert_image_buffer(s, 0, 0, bytes(a), a.size());
            worksheet_insert_image_buffer(s, 5, 5, bytes(c), c.size());
            worksheet_insert_image_buffer(workbook_add_worksheet(b, nullptr), 0, 0, bytes(a), a.size());
        },
        [&](Workbook& b) {
            Worksheet s = xlsx::orThrow(b.addWorksheet());
            s.setColumnWidth("B", 30);
            s.setRowHeight(1, 40);
            s.insertImage("A1", a);
            s.insertImage("F6", Bytes(c.begin(), c.end())); // C keeps a copy
            xlsx::orThrow(b.addWorksheet()).insertImage("A1", a);
        });

    // Fix 17: a header that sends C back to where it was. The same answer from both, instead of none.
    for (const std::string& i : {"\x89PNG\r\n\x1A\n\xFF\xFF\xFF\xF4" "abcd"s, "\x89PNG\r\n\x1A\n\0\0\0\0IHDR\0\0\0\1\0\0\0\1xxxx"s,
                                 "\xFF\xD8\xFF\xC0\0\2\x08\0\1\0\1xxxxxx"s, "\xFF\xD8\xFF\xE1\0\0xxxxxxxx"s})
        sameCall([&](lxw_worksheet* s) { return worksheet_insert_image_buffer(s, 0, 0, bytes(i), i.size()); },
                 [&](Worksheet& s) { return s.insertImage("A1", i); });
    Workbook b = newBook();
    Worksheet s = xlsx::orThrow(b.addWorksheet());
    const auto refused = [&](const xlsx::Status& r, errc code) {
        assert(!r && r.error().code == code && !b.toBytes());
        b.clearError();
        ++cases;
        ++errors;
    };
    assert(s.insertImage("A1", a));
    refused(s.insertImage("A1", png(225001, 1)), errc::image_dimensions);
    refused(s.insertImage("A1", png(1, 225001)), errc::image_dimensions);
    refused(s.insertImage("A1", png(1, UINT_MAX)), errc::image_dimensions);
    refused(s.insertImage("A1", png(1, 0)), errc::image_dimensions);
    refused(s.insertImage("A1", png(100, 1, 1)), errc::image_dimensions); // 100 pixels, 100 meters
    refused(s.insertImage("A1", png(1, 100, 1)), errc::image_dimensions);
    refused(s.insertImage("A1", png(100, 100, 3937, 1)), errc::image_dimensions); // each side has its own DPI
    refused(s.insertImage("A1", png(100, 100, 1, 3937)), errc::image_dimensions);
    refused(s.insertImage("A1", png(10, 10), 1e6), errc::image_dimensions);
    for (const double scale : {0.0, -1.0, std::nan(""), HUGE_VAL})
        refused(s.insertImage("A1", png(10, 10), scale), errc::parameter_validation);
    assert(xlsx::orThrow(b.toBytes()) == rawBook([&](lxw_workbook* w) {
               worksheet_insert_image_buffer(workbook_add_worksheet(w, nullptr), 0, 0, bytes(a), a.size());
           }));
}

static void testSheetNames()
{
    const std::string emoji = "\xF0\x9F\x98\x80";
    const std::string names[] = {
        "Dane", "a b", "it's", "<&\">", "Za\xC5\xBC\xC3\xB3\xC5\x82\xC4\x87", emoji, std::string(31, 'x'), repeat("\xC5\xBC", 31),
        repeat(emoji, 15) + "x", "History", "=1", "Sheet1", " ", "Raport", "XFE1", "A1048577", "a.b", "a_1", "2024's data",
        // fix 19
        "A1", "xfd1048576", "Rok2024", "1", "2024", "2024.12", ".a", "R", "c", "RC", "R1C1", "r1", "C5", "R2D2",
        // errors
        "", std::string(32, 'x'), repeat("\xC5\xBC", 32), repeat(emoji, 16), "[", "a]", "a:b", "*", "why?", "a/b", "a\\b",
        "'a", "a'", "'", std::string(1000, '['),
    };
    const std::string* const firstQuoted = std::find(std::begin(names), std::end(names), "A1");
    for (const std::string& n : names) {
        const bool quoted = &n >= firstQuoted && &n < firstQuoted + 14;
        lxw_error code = LXW_NO_ERROR;
        const auto fill = [&](lxw_workbook* b) {
            code = workbook_validate_sheet_name(b, n.c_str());
            lxw_worksheet* s = workbook_add_worksheet(b, n.c_str());
            assert((s == nullptr) == (code != LXW_NO_ERROR));
            if (s && quoted) {
                assert(s->quoted_name == n);
                std::free(const_cast<char*>(s->quoted_name));
                s->quoted_name = lxw_strdup(("'" + n + "'").c_str());
            }
            if (s)
                worksheet_autofilter(s, 0, 0, 1, 1); // puts the name in a formula too
        };
        const Bytes theirs = rawBook(fill);
        Workbook b = newBook();
        auto s = b.addWorksheet(n);
        ++cases;
        if (code == LXW_NO_ERROR) {
            assert(s && s->autofilter("A1:B2"));
        } else {
            assert(!s && s.error().code == static_cast<errc>(code) && s.error().message == lxw_strerror(code));
            ++errors;
        }
        assert(xlsx::orThrow(b.toBytes()) == theirs); // the error is not kept: the caller has no sheet to go on with
    }

    // Names that are used already. C compares only ASCII letters without regard to case (fix 11).
    const std::pair<const char*, const char*> pairs[] = {
        {"Dane", "Dane"}, {"Dane", "dANE"},
        {"\xC5\x81\xC3\xB3" "d\xC5\xBA", "\xC5\x82\xC3\x93" "D\xC5\xB9"},                         // Łódź, łÓDŹ
        {"\xC4\x84\xC4\x86\xC4\x98\xC5\x83\xC5\x9A\xC5\xBB", "\xC4\x85\xC4\x87\xC4\x99\xC5\x84\xC5\x9B\xC5\xBC"}, // ĄĆĘŃŚŻ
        {"\xC3\x84\xC3\x96\xC3\x9C", "\xC3\xA4\xC3\xB6\xC3\xBC"},                                 // ÄÖÜ
        {"\xD0\x96\xD0\x81", "\xD0\xB6\xD1\x91"},                                                 // ЖЁ
        {"\xD2\x90", "\xD2\x91"},                                                                 // Ґ
        {"\xCE\x91\xCE\xA9", "\xCE\xB1\xCF\x89"},                                                 // ΑΩ
        {"\xC5\xB8", "\xC3\xBF"},                                                                 // Ÿ
        {"\xC5\x87", "\xC5\x88"},                                                                 // Ň
    };
    for (const auto& [first, second] : pairs) {
        Workbook b = newBook();
        assert(b.addWorksheet(first) && b.addWorksheet("other"));
        const auto r = b.addWorksheet(second);
        assert(!r && r.error().code == errc::sheetname_already_used);
        rawBook([&, f = first, s = second](lxw_workbook* w) {
            workbook_add_worksheet(w, f);
            assert((workbook_add_worksheet(w, s) != nullptr) == (static_cast<unsigned char>(f[0]) >= 0x80));
        });
        ++cases;
        ++errors;
    }
    // Different names stay different.
    Workbook b = newBook();
    for (const char* n : {"o", "\xC3\xB3", "\xC3\x97", "\xC3\xB7", "\xC4\xB0", "\xC4\xB1", "i", "\xC5\x80", "\xC5\x81", "\xC5\xBE",
                          "\xC5\xBF", "s", "\xC5\x88", "\xC5\x89", "\xC5\x8A", "\xC5\xB8", "\xC5\xB9", "oo"})
        assert(b.addWorksheet(n));

    // By number, as in C, also when that name is taken.
    assert(b.addWorksheet("Sheet20"));
    const auto taken = b.addWorksheet();
    assert(!taken && taken.error().code == errc::sheetname_already_used);

    for (const std::string_view n : {std::string_view("a\tb"), std::string_view("a\n"), std::string_view("\x01"),
                                     std::string_view("a\r")}) {
        const auto r = b.addWorksheet(n);
        assert(!r && r.error().code == errc::invalid_sheetname_character);
    }
    assert(b.addWorksheet("\xFF").error().code == std::errc::illegal_byte_sequence);
    assert(b.addWorksheet(std::string_view("a\0b", 3)).error().code == std::errc::invalid_argument);
    assert(b.addWorksheet("\xEF\xBF\xBF").error().code == std::errc::invalid_argument);
}

// --- Life and death -----------------------------------------------------------------------------------------------

struct TempFolder {
    fs::path path;
    TempFolder()
    {
        std::random_device random;
        do
            path = fs::temp_directory_path() / ("xlsxwriter_test_" + std::to_string(random()));
        while (!fs::create_directory(path));
    }
    ~TempFolder()
    {
        std::error_code ignored;
        fs::remove_all(path, ignored);
    }
    std::size_t files() const { return static_cast<std::size_t>(std::distance(fs::directory_iterator(path), {})); }
};

static Bytes readFile(const fs::path& p)
{
    std::ifstream f(p, std::ios::binary);
    assert(f);
    return Bytes(std::istreambuf_iterator<char>(f), {});
}

static void testSave()
{
    const TempFolder folder;
    const Bytes expected = rawBook([](lxw_workbook* b) {
        worksheet_write_string(workbook_add_worksheet(b, "Dane"), 0, 0, "x", nullptr);
    });
    const auto book = [] {
        Workbook b = newBook();
        assert(xlsx::orThrow(b.addWorksheet("Dane")).write("A1", "x"));
        return b;
    };

    // The same file as C writes by itself, and the same as in memory.
    const fs::path raw = folder.path / "raw.xlsx";
    lxw_workbook* c = workbook_new(raw.string().c_str());
    fixTime(c);
    worksheet_write_string(workbook_add_worksheet(c, "Dane"), 0, 0, "x", nullptr);
    assert(workbook_close(c) == LXW_NO_ERROR && readFile(raw) == expected);

    // Letters outside the code page of the system
    const fs::path file = folder.path / fs::path(u"za\u017C\u00F3\u0142\u0107 \u65E5\u672C \u0416.xlsx");
    Workbook b = book();
    assert(b.save(file) && readFile(file) == expected);
    assert(b.save(file) && b.save(raw) && b.toBytes().value() == expected && b.toBytes().value() == expected);
    { // over a longer file
        std::ofstream(raw, std::ios::binary) << std::string(100000, 'x');
        assert(b.save(raw) && readFile(raw) == expected);
    }

    // No such folder: an error, no file and no folder. Then another path (fix 15).
    const fs::path nowhere = folder.path / "nowhere" / "a.xlsx";
    Workbook d = book();
    for (int i = 0; i < 2; ++i) {
        const auto r = d.save(nowhere);
        assert(!r && r.error().code == std::errc::no_such_file_or_directory && !fs::exists(nowhere.parent_path()));
    }
    const std::string rawNowhere = nowhere.string();
    lxw_workbook* e = workbook_new(rawNowhere.c_str());
    assert(workbook_close(e) == LXW_ERROR_CREATING_XLSX_FILE); // and everything is gone
    assert(!d.save(folder.path) && !d.save(fs::path()));
    fs::path::string_type cut = (folder.path / "cut").native();
    cut += fs::path::value_type();
    cut += fs::path("b.xlsx").native();
    assert(!d.save(fs::path(cut)) && !fs::exists(folder.path / "cut"));
    const fs::path second = folder.path / "second.xlsx";
    assert(d.save(second) && readFile(second) == expected);

    // Nothing reaches the disk without save(): not when a program fails halfway, not after an ignored error (fix 14).
    const std::size_t files = folder.files();
    const fs::path never = folder.path / "never.xlsx";
    try {
        Workbook f = book();
        throw std::runtime_error("halfway");
        // f.save(never);
    } catch (const std::runtime_error&) {
    }
    Workbook g = newBook();
    Worksheet s = xlsx::orThrow(g.addWorksheet("Dane"));
    s.write("B3", std::string(40000, 'x'));
    s.write("XFE1", 1);
    s.write("A1", "x");
    for (const fs::path& p : {never, file}) {
        const auto r = g.save(p);
        assert(!r && r.error().code == errc::max_string_length_exceeded); // the first one
        assert(r.error().message.find("Dane!B3: ") != std::string::npos);
    }
    assert(!fs::exists(never) && readFile(file) == expected && folder.files() == files);
    try {
        xlsx::orThrow(g.save(never));
        assert(false);
    } catch (const std::system_error& x) {
        const std::string what = x.what(), text = lxw_strerror(LXW_ERROR_MAX_STRING_LENGTH_EXCEEDED);
        assert(x.code() == errc::max_string_length_exceeded && what.find(text) == what.rfind(text)); // said once
        assert(what.find("Dane!B3") != std::string::npos);
    }
    g.clearError(); // seen and accepted: the rest is saved, and then a new error does not disturb what is finished...
    const Bytes rest = rawBook([](lxw_workbook* w) {
        lxw_worksheet* sheet = workbook_add_worksheet(w, "Dane");
        assert(worksheet_write_string(sheet, 2, 1, std::string(40000, 'x').c_str(), nullptr) != LXW_NO_ERROR);
        worksheet_write_string(sheet, 0, 0, "x", nullptr);
    });
    assert(g.save(never) && readFile(never) == rest);
    assert(!s.write("A1", 1) && !g.save(never)); // ...but a write that came too late must not go unnoticed
    g.clearError();
    assert(g.save(never) && readFile(never) == rest);
    cases += 12;
    errors += 8;
}

static void testAfterTheEnd()
{
    const auto dead = [](Worksheet& s, const xlsx::Format& f, Workbook* b) {
        const auto refused = [](const auto& r) {
            assert(!r && r.error().code == std::errc::invalid_argument);
            ++cases;
            ++errors;
        };
        refused(s.write("A1", 1));
        refused(s.write("A1", "x", f));
        refused(s.write("A1", true));
        refused(s.write("A1", std::chrono::system_clock::now(), f));
        refused(s.writeFormula("A1", "=1"));
        refused(s.writeLink("A1", "http://a"));
        refused(s.merge("A1:B2", 1));
        refused(s.setColumnWidth("A", 1));
        refused(s.setRowHeight(0, 1));
        refused(s.freezePanes("A2"));
        refused(s.autofilter("A1:B2"));
        refused(s.insertImage("A1", png(1, 1)));
        assert(!s.handle() && !f.handle());
        if (b) {
            refused(b->addWorksheet());
            refused(b->addWorksheet("x"));
            refused(b->addFormat({}));
            assert(!b->handle());
        }
    };
    Workbook b = newBook();
    Worksheet s = xlsx::orThrow(b.addWorksheet());
    xlsx::Format f = xlsx::orThrow(b.addFormat({}));
    assert(b.handle() && s.handle() && f.handle() && s.write("A1", "x", f));

    // Handles follow the workbook when it moves.
    Workbook moved = std::move(b);
    assert(!b.save("x") && !b.toBytes() && !b.addWorksheet() && !b.addWorksheet("x") && !b.addFormat({}) && !b.handle());
    b.clearError();
    assert(s.write("A2", "x", f) && moved.toBytes());
    dead(s, f, &moved);

    // They may outlive it, also when it was never saved or another one takes its place.
    std::vector<std::pair<Worksheet, xlsx::Format>> left;
    {
        Workbook w = newBook();
        left.emplace_back(xlsx::orThrow(w.addWorksheet()), xlsx::orThrow(w.addFormat({})));
        w = newBook();
        assert(w.toBytes());
        dead(left[0].first, left[0].second, nullptr);
        Workbook v = newBook();
        left.emplace_back(xlsx::orThrow(v.addWorksheet()), xlsx::orThrow(v.addFormat({})));
        assert(left[1].first.write("A1", 1));
        Workbook& same = v;
        v = std::move(same); // nothing happens
        assert(v.handle());
    }
    dead(left[1].first, left[1].second, nullptr);
    { // a move of a Format or a Worksheet is a copy: the old one does not turn into one without a workbook
        Workbook w = newBook(), other = newBook();
        xlsx::Format from = xlsx::orThrow(other.addFormat({}));
        const xlsx::Format to = std::move(from);
        const auto r = xlsx::orThrow(w.addWorksheet()).write("A1", 1, from);
        assert(!r && r.error().code == std::errc::invalid_argument && from.handle() == to.handle());
    }
    {
        Workbook w = newBook();
        Worksheet from = xlsx::orThrow(w.addWorksheet());
        Worksheet to = std::move(from);
        assert(to.write("A1", 1) && from.write("A2", 1) && !from.write("A3", "\xFF") && !w.toBytes());
    }
    Worksheet gone = std::move(left[1].first);
    dead(left[1].first, left[1].second, nullptr);

    // A workbook without sheets gets one, as in C.
    sameBook([](lxw_workbook*) {}, [](Workbook&) {});
}

// A book that fills several temporary files.
static Bytes bigBook(int seed)
{
    Workbook b = newBook();
    for (int n = 0; n < 2; ++n) {
        Worksheet s = xlsx::orThrow(b.addWorksheet());
        for (int r = 0; r < 3000; ++r)
            for (int c = 0; c < 5; ++c)
                s.write({r, c}, r * 0.37 + c + seed);
        s.write("A1", "text " + std::to_string(seed));
    }
    return xlsx::orThrow(b.toBytes());
}

static void testThreads()
{
    const Bytes one = bigBook(1), two = bigBook(2);
    assert(one != two);
    std::vector<std::thread> threads;
    for (int i = 0; i < 4; ++i)
        threads.emplace_back([&, i] { assert(bigBook(i % 2 + 1) == (i % 2 ? two : one)); });
    for (std::thread& t : threads)
        t.join();
    cases += 4;
}

#ifdef __linux__
// Fix 16, with a limit on the size of any file this process writes.
static void testFullDisk()
{
    std::signal(SIGXFSZ, SIG_IGN);
    rlimit old{};
    assert(getrlimit(RLIMIT_FSIZE, &old) == 0);
    const auto limit = [&](rlim_t bytes) {
        const rlimit l{bytes, old.rlim_max};
        assert(setrlimit(RLIMIT_FSIZE, &l) == 0);
    };
    const TempFolder folder;
    const fs::path file = folder.path / "a.xlsx";
    int failed = 0;
    const std::size_t size = bigBook(1).size();
    for (const rlim_t bytes : {rlim_t{0}, rlim_t{4096}, rlim_t{100000}, static_cast<rlim_t>(size - 1), rlim_t{1} << 30}) {
        limit(bytes);
        Workbook b = newBook();
        Worksheet s = xlsx::orThrow(b.addWorksheet());
        for (int r = 0; r < 20000; ++r)
            s.write({r, 0}, r * 0.37);
        const auto r = b.save(file);
        limit(old.rlim_cur);
        ++cases;
        if (r)
            continue;
        ++failed;
        assert(r.error().code == errc::creating_tmpfile || r.error().code == errc::creating_xlsx_file ||
               r.error().code == errc::zip_file_operation || r.error().code == errc::zip_file_add);
        assert(!fs::exists(file) && !b.save(file) && !b.toBytes());
        b.clearError();
        assert(!b.save(file) && !b.toBytes()); // lost, not empty
    }
    assert(failed >= 3 && fs::exists(file));

    // The file itself: left empty, not cut; the workbook is still there.
    Workbook b = newBook();
    const Bytes expected = xlsx::orThrow(b.toBytes());
    limit(1000);
    const auto r = b.save(file);
    limit(old.rlim_cur);
    assert(!r && r.error().code == std::errc::file_too_large && fs::file_size(file) == 0);
    assert(b.save(file) && readFile(file) == expected);
    if (fs::exists("/dev/full")) {
        const auto full = b.save("/dev/full");
        assert(!full && full.error().code == std::errc::no_space_on_device && fs::exists("/dev/full"));
    }
    errors += failed + 2;
}
#endif

int main()
{
#ifdef _MSC_VER // a failed assert prints and exits instead of opening a dialog
    _set_error_mode(_OUT_TO_STDERR);
    _set_abort_behavior(0, _WRITE_ABORT_MSG | _CALL_REPORTFAULT);
    _CrtSetReportMode(_CRT_ASSERT, _CRTDBG_MODE_FILE);
    _CrtSetReportFile(_CRT_ASSERT, _CRTDBG_FILE_STDERR);
    _CrtSetReportMode(_CRT_ERROR, _CRTDBG_MODE_FILE);
    _CrtSetReportFile(_CRT_ERROR, _CRTDBG_FILE_STDERR);
#endif
    testText();
    testAddresses();
    testNumbers();
    testDates();
    testFormulasAndLinks();
    testFormats();
    testSheetLayout();
    testImages();
    testSheetNames();
    testSave();
    testAfterTheEnd();
    testThreads();
#ifdef __linux__
    testFullDisk();
#endif
    std::printf("%d cases, %d of them errors\n", cases, errors);
}
