<p align="center">
  <img width="700" src="docs/logo.svg" alt="libxlsxwriter-cpp: excel files for modern C++">
</p>

<p align="center">
  <img src="https://img.shields.io/badge/C%2B%2B-17%20%7C%2023-059669?style=flat-square" alt="C++17 and C++23">
  <img src="https://img.shields.io/badge/libxlsxwriter-1.2.5-4ade80?style=flat-square" alt="libxlsxwriter 1.2.5">
  <img src="https://img.shields.io/badge/wrapper-one%20header-0ea5e9?style=flat-square" alt="the wrapper is one header">
  <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-3fb950?style=flat-square" alt="MIT license"></a>
</p>

<p align="center">
  <a href="#-quick-start">Quick start</a> ·
  <a href="#-api">API</a> ·
  <a href="#-errors">Errors</a> ·
  <a href="#-differences-from-the-c-api">Differences from C</a>
</p>

<h1></h1>

<img align="right" width="50%" src="docs/typed.svg" alt="The same job: 22 lines in C, 8 with libxlsxwriter-cpp">

**The libxlsxwriter you know, without the pain of C.**

A small C++17/C++23 wrapper for [libxlsxwriter](https://github.com/jmcnamara/libxlsxwriter) 1.2.5, the C library that writes new Excel files (.xlsx).

- **Easy:** cells from `std::string`, numbers and `std::chrono`, addresses like `"B3"`.
- **Safe:** no pointers to watch, and a file appears only when every cell is good.
- **Clear:** errors are values (`std::expected`) with the address of the cell, or exceptions with `xlsx::orThrow`.
- **Small:** one header, C++17 or C++23.
- **Tested:** over 700 cases compared with the C library, byte by byte.

<br clear="right">

## 🚀 Quick start

### Step 1. Add it to your project

<details>
<summary><b>As a subfolder</b></summary>
<br>

```cmake
add_subdirectory(libxlsxwriter-cpp)
target_link_libraries(my_app PRIVATE libxlsxwriter_cpp::libxlsxwriter_cpp)
```

</details>

<details>
<summary><b>As an installed package</b></summary>
<br>

First `cmake --install build --prefix <folder>`, then:

```cmake
find_package(libxlsxwriter_cpp CONFIG REQUIRED) # with -DCMAKE_PREFIX_PATH=<folder>
target_link_libraries(my_app PRIVATE libxlsxwriter_cpp::libxlsxwriter_cpp)
```

The install puts the libxlsxwriter headers and the two C++17 headers in the subfolder `libxlsxwriter_cpp`, and names the C library (libxlsxwriter together with zlib) `libxlsxwriter_cpp_c`, so it does not overwrite system files.

</details>

### Step 2. Use it

```cpp
#include <xlsxwriter.hpp>
#include <cstdio>

int main()
{
    auto book = xlsx::Workbook::create().value();
    auto sheet = book.addWorksheet("Shopping").value();

    sheet.write("A1", "Bread");
    sheet.write("B1", 5.49);
    sheet.write("A2", "Butter");
    sheet.write("B2", 8);
    sheet.writeFormula("B3", "=SUM(B1:B2)");

    if (auto r = book.save("shopping.xlsx"); !r) { // also the first error from the lines above
        std::fprintf(stderr, "%s\n", r.error().message.c_str());
        return 1;
    }
}
```

With a look, dates and addresses counted from zero, here with exceptions (`xlsx::orThrow` throws `std::system_error`):

```cpp
xlsx::Style style;
style.bold = true;
style.background = 0xDDEBF7; // 0xRRGGBB
style.bottom = xlsx::Border::Thin;
const xlsx::Format head = xlsx::orThrow(book.addFormat(style));
style = {};
style.numberFormat = "yyyy-mm-dd";
const xlsx::Format date = xlsx::orThrow(book.addFormat(style));

sheet.merge("A1:C1", "Report", head);
for (std::size_t i = 0; i < rows.size(); ++i) {
    sheet.write({i + 1, 0}, rows[i].name);       // {row, column} from 0: here A2, A3...
    sheet.write({i + 1, 1}, rows[i].when, date); // std::chrono::system_clock::time_point
    sheet.write({i + 1, 2}, rows[i].amount);
}
sheet.setColumnWidth("A:C", 20);
sheet.freezePanes("A2");
sheet.insertImage("E2", logo); // the content of a PNG, JPEG, GIF or BMP file
xlsx::orThrow(book.save(path));
```

## 📖 API

| Call | What it does |
|---|---|
| `xlsx::Workbook::create()` | A new workbook, all in memory. |
| `Workbook::addWorksheet()`, `addWorksheet(name)` | A new sheet: `Sheet1`, `Sheet2`... or with the given name. Returns an `xlsx::Worksheet`. |
| `Workbook::addFormat(style)` | Registers the look `xlsx::Style` and returns an `xlsx::Format` to use in this workbook. |
| `Workbook::save(path)` | Ends the workbook and writes the file. `path` is a `std::filesystem::path`. Letters outside ASCII work on Windows too, but there (MSVC) a normal literal is read in the code page of the system and not in UTF-8: write `L"masło.xlsx"`, or `u8"masło.xlsx"` in C++20. |
| `Workbook::toBytes()` | The same to memory (`xlsx::Bytes`). |
| `Workbook::clearError()` | Forgets an error that would stop `save()`. |
| `Worksheet::write(cell, value, format = {})` | Text in UTF-8, a number or a `bool`. `""` clears the cell. |
| `Worksheet::write(cell, time, format)` | A date with a time: a `time_point` of `system_clock` (written in UTC), in C++20 also `local_time` and `year_month_day`. The format is required, because without a `numberFormat` Excel shows a number. |
| `Worksheet::writeFormula(cell, formula, format = {}, result = 0)` | A formula in English and with commas, whatever the language of Excel. Excel calculates it itself; `result` is for programs that do not. |
| `Worksheet::writeLink(cell, url, text = {}, format = {})` | A link: `https://...`, `mailto:...`, `internal:Sheet!A1`, `external:c:\file.xlsx`. |
| `Worksheet::merge(range, value, format = {})` | Joins cells and writes a value like `write`; a date also needs a format. A value in a cell of the range other than the first is an error, because nobody would see it. |
| `Worksheet::setColumnWidth(columns, width, format = {})`, `setRowHeight(row, height, format = {})` | The width in characters (0–255), the height in points (0–409.5); 0 hides. A next call replaces both the size and the format. The height 15 is the default and is not written, as in C: Excel then makes a row with wrapped text higher. |
| `Worksheet::freezePanes(cell)` | Keeps the rows above the cell and the columns to the left of it on the screen: `"A2"` is a header row, `"A1"` nothing. |
| `Worksheet::autofilter(range)` | Filters in the first row of the range. |
| `Worksheet::insertImage(cell, image, scale = 1)` | A PNG, JPEG, GIF or BMP image from memory. |
| `xlsx::Cell`, `xlsx::Range`, `xlsx::Columns` | Addresses: `"B3"` or `{2, 1}`; `"A1:C3"` or `{{0, 0}, {2, 2}}`; `"B"`, `"B:D"`, `1` or `{1, 3}`. Numbers are from 0. |
| `xlsx::Style` | Bold, italic, underline, strikethrough, font, colors, number format, alignment, wrapping, borders. |
| `handle()` | The raw `lxw_workbook*`, `lxw_worksheet*`, `lxw_format*` for the other C functions; `NULL` after saving. |
| `xlsx::Result<T>`, `xlsx::Status` | `xlsx::expected<T, xlsx::Error>`; `Status` is a `Result<void>` that you may ignore. |
| `xlsx::expected`, `xlsx::span` | `std::expected` and `std::span` when the standard library has them (C++23, C++20); in C++17 `tl::expected` and `nonstd::span` (span-lite) with almost the same interface. |
| `xlsx::orThrow(result)` | Returns the value or throws `std::system_error` with the same code. |

## 💾 When the file appears

- **Only in `save()`.** Before that there is no file (except a temporary one in `insertImage`). A program that stops in the middle or throws an exception does not leave a file that looks complete. The destructor without `save()` just drops the workbook.
- **You cannot miss an error of writing to a cell.** You can check the result of `write` and the others at once or ignore it: `save()` then gives the first of these errors, with the address of the cell (`Shopping!B3: ...`), and writes nothing. When your program has handled an error itself, it calls `clearError()`. A failed `addWorksheet` and `addFormat` do not stop `save()`: your program then does not get a sheet or a format, so it must check this at once.
- **You can repeat a failed `save()`**, also with another path: the workbook stays ready in memory. This happens often, because a file that is open in Excel is locked.
- **An old file** with the same name stays untouched if it cannot be opened for writing. When the disk gets full while writing, an empty file (0 bytes) stays, never a cut one.
- **After `save()` and `toBytes()`** you can no longer change the workbook. Later calls are the error `invalid_argument`, and do not read freed memory. A `Worksheet` and a `Format` that outlived their `Workbook` work the same way.

## 🚨 Errors

`result.error()` is `xlsx::Error { std::error_code code; std::string message; }`. The `LXW_*` codes from C have the category `"libxlsxwriter"` and names in `xlsx::errc`: `e.code == xlsx::errc::sheetname_already_used`.

| Code | When |
|---|---|
| `xlsx::errc::worksheet_index_out_of_range` | there is no such cell, row or column (Excel has A1–XFD1048576); also a text that is not an address |
| `xlsx::errc::max_string_length_exceeded` | a text over 32767 characters or a formula over 8192. UTF-16 units count, as in Excel: an emoji is 2 |
| `xlsx::errc::parameter_validation` | joining one cell, or a range that overlaps another one or hides a value; a width, height or scale out of range; an `internal:` link with the character `#` |
| `xlsx::errc::parameter_is_empty`, `null_parameter_ignored` | an empty formula, link, sheet name or image |
| `xlsx::errc::datetime_validation` | a date that does not exist or is outside 1900-01-01 – 9999-12-31 |
| `xlsx::errc::worksheet_max_url_length_exceeded`, `worksheet_max_number_urls_exceeded` | a link over 2079 bytes; over 65530 links in a sheet |
| `xlsx::errc::sheetname_length_exceeded`, `invalid_sheetname_character`, `sheetname_start_end_apostrophe`, `sheetname_already_used` | the name of a sheet: over 31 characters, a character `[ ] : * ? / \` or a control character, an apostrophe at the start or end, a repeated name (upper and lower case do not count, but not in every alphabet: see Limits) |
| `xlsx::errc::image_dimensions` | this is not an image in a known format, it has no size, or it is too big |
| `xlsx::errc::creating_tmpfile`, `creating_xlsx_file`, `zip_...` | temporary files during `save()`, e.g. no space. The workbook is then lost |
| `std::errc::illegal_byte_sequence` | the text is not in UTF-8 |
| `std::errc::invalid_argument` | a NUL character or another one that is not allowed, infinity and NaN, an integer from 2^53, a wrong `Style`, a format from another workbook, a workbook already saved or moved |
| `std::errc::no_such_file_or_directory`, `permission_denied` and others from `errno` | writing the file in `save()` |

## 🔍 Differences from the C API

The test does the same with the wrapper and with raw libxlsxwriter and compares the result: the file byte by byte or the error code. These are over 700 cases, and about half end with an error. The differences below are there on purpose. They are fixes:

<details>
<summary><b>Show all 20 differences</b></summary>
<br>

1. **A text that is not UTF-8, has a NUL or a character that XML does not know** is an error. C writes a file that Excel calls damaged, or cuts the text at the NUL. Control characters in cells are allowed, as in C.
2. **`"_x0041_"` in a cell** stays this text. C writes it directly, and Excel shows `A`. Each such part counts as 6 more characters in the limit of 32767.
3. **Addresses.** In C column 65537 wraps around to B, and `CELL("XFE1")`, `CELL("B0")` and `CELL("b3")` point to other cells. Here this is an error, and `"b3"` is B3.
4. **NaN and infinity** are an error. C writes them to the file. Integers that do not fit in a `double` too.
5. **A date that does not exist** (30 February) is an error. C writes a day in March.
6. **`""` in a written cell** clears it. C leaves the old value.
7. **`"="` alone and a formula over 8192 characters** are an error. C writes them.
8. **A link over 2079 bytes** is an error. C counts characters, without the part after `#`, and then silently cuts. It also lets through one link over the limit of 65530.
9. **Joined ranges that overlap** are an error. C writes them, and silently loses a too long text in `merge`. A value in a hidden cell is also an error: in `merge` when it is already there, and in `save()` when it came later. C deletes it or leaves it invisible. At the 65536th range in a sheet the counter of C wraps around and it writes none; here this is an error.
10. **Columns are set one by one.** After `"A:F"` and then `"C"`, C writes two ranges that overlap.
11. **The sheet names** `Łódź` and `łódź` are the same name, as in Excel. C compares without upper and lower case only in ASCII.
12. **`Style`:** a too long name of a font or a number format is an error (C cuts after 127 bytes), a size outside 1–409 too (C ignores it). Black is `0`; in C `0` means "no color".
13. **Widths, heights and a scale outside the range of Excel** are an error. C writes them.
14. **An error of any write stops `save()`.** In C it is easy to miss, and `workbook_close` knows nothing about it.
15. **You can repeat a failed save.** `workbook_close` always frees everything.
16. **No space for temporary files** is an error. C packs what did fit and returns OK. This is one of three changes in the C code that `CMakeLists.txt` makes during the build.
17. **An image with a wrong length in the header** is an error. On Windows C goes into an endless loop on it (the second change in C). An image that would have a side over 225000 pixels in the sheet too: in C a counter overflows.
18. **The text of a link** goes to the cell as it is. C also writes the text of an `internal:` link to an attribute, where a control character or a cut in the middle of a letter breaks the file, and in the text of an `external:` link it changes `/` to `\`. A link to a sheet with `#` in the name is an error, because C cuts the address at this character.
19. **A sheet with the name `2024` or `A1` with a filter.** C writes such a name to a formula without the apostrophes that Excel requires.
20. **Digits of numbers.** `0.1 + 0.2` is `0.30000000000000004` in the file. The code that comes with C reads past the end of an array, and the last digit comes out random, and C compiled in the default way writes only 16 digits (the third change in C).

Besides this: nothing is printed (C writes warnings to stderr), and fractions have a point also when the program sets a Polish locale (C compiled in the default way would write `1,5` and break the file).

</details>

## 🔧 For developers

<details>
<summary><b>Build and test</b></summary>
<br>

You need CMake 3.24 or newer and a compiler with C++17 or newer. With FetchContent, CMake downloads libxlsxwriter (git, the release tag from the first `GIT_TAG` in `CMakeLists.txt`) and zlib 1.4, and builds one static library from them. You do not need a system zlib or libxlsxwriter. It also downloads two headers that replace missing types in C++17: [tl::expected](https://github.com/TartanLlama/expected) v1.3.1 and [span-lite](https://github.com/martinmoene/span-lite) v0.11.0. C++23 does not use them.

```powershell
cmake -S . -B build -G "Visual Studio 17 2022" -A x64
```

```powershell
cmake --build build --config Release
```

```powershell
ctest --test-dir build -C Release --output-on-failure
```

</details>

<details>
<summary><b>CI</b></summary>
<br>

- **CI** (`.github/workflows/ci.yml`) builds the project and runs the tests on every push to `main` and every PR: GCC and Clang on Ubuntu, MSVC on Windows, in Debug and Release (C++23), GCC in C++17, and GCC with ASan and UBSan (leaks, double free, access outside a buffer, undefined behavior). After the tests it installs the package and builds `test/consumer` with `find_package`, like another project would.
- **Upstream** (`.github/workflows/upstream.yml`) checks every Monday if there is a newer libxlsxwriter release tag. If yes, it updates the first `GIT_TAG`, builds, runs the tests and opens an issue `Upstream <tag>: tests passed/failed` with the result and a ready change for `CMakeLists.txt` (one issue for each release). You can also start it by hand (Actions → Upstream → Run workflow). It watches and updates the zlib tag in the same way.

</details>

## 🚧 Limits

- Only writing new files: libxlsxwriter does not read or change existing ones.
- Not supported: charts, conditional formatting, data validation, VBA macros, text with several formats in a cell, comments, headers and footers, tables, document properties, array formulas and printing. For these there is `handle()`: `worksheet_set_landscape(sheet.handle())`. `save()` does not see errors of such calls.
- The whole workbook and the ready file are in memory. There is no `constant_memory` mode. On Windows a file can have up to 2 GB.
- It compares sheet names without upper and lower case for Latin up to U+017F (so also Polish), the Cyrillic of Slavic languages and Greek without accents. In other alphabets, e.g. `Ș` and `ș`, two names pass, and Excel calls the file damaged.
- Writing to a cell with a link changes the text, and the link stays, as in C.
- `merge` checks all earlier ranges, so with tens of thousands it slows down (40 thousand take about 2 s).
- New Excel functions (e.g. `XLOOKUP`) need the prefix `_xlfn.` in a formula, as in C.
- During `save()` and `insertImage` C creates temporary files in `TMP`/`TEMP` (Windows) or `TMPDIR` and `/tmp`. When this is not possible there, also because the path has letters outside the Windows code page, it uses the current folder. It also calls `srand()`, so it changes the `rand()` sequence of the program.
- You can make separate workbooks in many threads at the same time. One workbook with its sheets and formats only in one.
- When there is no memory, the wrapper throws `std::bad_alloc`, but libxlsxwriter itself does not check this everywhere and can end the program.

## 📄 License

libxlsxwriter uses the BSD-2-Clause license (file `License.txt` in its source) and contains code of others: `queue.h` and `tree.h` from FreeBSD (BSD), minizip (the zlib license), tmpfileplus (Mozilla Public License 2.0), md5 (public domain) and emyg_dtoa (MIT). zlib uses the zlib license. All of it is linked statically here and allows use in closed programs. Distribute the BSD and MIT notices with your program, and for tmpfileplus say where to get its source (it is not changed). The wrapper itself uses the MIT license (file `LICENSE`). The two C++17 headers installed with the package have their own licenses: tl::expected CC0, span-lite Boost Software License 1.0.

---

🤖 AI model used: Claude Opus 5.6 eXtra
