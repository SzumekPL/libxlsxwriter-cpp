#ifdef _WIN32
#include <windows.h> // without NOMINMAX on purpose: its macros (min, max, RGB) must not break xlsxwriter.hpp
#endif
#include <xlsxwriter.hpp>

int main()
{
    auto book = xlsx::Workbook::create();
    if (!book)
        return 1;
    auto sheet = book->addWorksheet("Dane");
    if (!sheet)
        return 1;
    sheet->write("A1", "text");
    sheet->write({1, 0}, 1.5);
    const auto file = book->toBytes();
    return file && file->size() > 1000 && (*file)[0] == 'P' ? 0 : 1;
}
