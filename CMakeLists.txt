cmake_minimum_required(VERSION 3.24)
project(libxlsxwriter_cpp LANGUAGES C CXX)

include(FetchContent)
include(GNUInstallDirs)
FetchContent_Declare(libxlsxwriter
    GIT_REPOSITORY https://github.com/jmcnamara/libxlsxwriter.git
    GIT_TAG        v1.2.5 # .github/upstream-check.sh reads and bumps this line
    GIT_SHALLOW    TRUE
    SOURCE_SUBDIR  none # only downloads: its CMake changes global flags and wants a system zlib
)
FetchContent_Declare(zlib
    GIT_REPOSITORY https://github.com/madler/zlib.git
    GIT_TAG        v1.3.2 # the tag of zlib-cpp
    GIT_SHALLOW    TRUE
    SOURCE_SUBDIR  none
)
FetchContent_MakeAvailable(libxlsxwriter zlib)

set(CMAKE_POSITION_INDEPENDENT_CODE ON) # as libxlsxwriter's own CMake does: for a program's shared library
# Static library only: no tests. EXCLUDE_FROM_ALL also drops the install rules.
set(ZLIB_BUILD_SHARED OFF)
set(ZLIB_BUILD_TESTING OFF)
set(ZLIB_INSTALL OFF)
if(NOT TARGET zlibstatic) # zlib-cpp in the same project adds the same one
    add_subdirectory(${zlib_SOURCE_DIR} ${zlib_BINARY_DIR} EXCLUDE_FROM_ALL)
endif()

# The same files as in libxlsxwriter's own CMake, and zlib, as one library of our own.
set(c ${libxlsxwriter_SOURCE_DIR})
file(GLOB sources ${c}/src/*.c)
list(APPEND sources ${c}/third_party/minizip/ioapi.c ${c}/third_party/minizip/zip.c ${c}/third_party/md5/md5.c
    ${c}/third_party/tmpfileplus/tmpfileplus.c ${c}/third_party/dtoa/emyg_dtoa.c)
if(MSVC)
    list(APPEND sources ${c}/third_party/minizip/iowin32.c)
endif()

# Fixes a bug of C in a copy of the file. Stops when a new release has other code there: look if it is still needed.
function(fix_source file old new)
    file(READ ${c}/${file} text)
    string(REPLACE "${old}" "${new}" fixed "${text}")
    if("${fixed}" STREQUAL "${text}")
        message(FATAL_ERROR "${file}: the code to fix was not found")
    endif()
    file(WRITE ${CMAKE_CURRENT_BINARY_DIR}/fixed/${file} "${fixed}")
    list(REMOVE_ITEM sources ${c}/${file})
    set(sources ${sources} ${CMAKE_CURRENT_BINARY_DIR}/fixed/${file} PARENT_SCOPE)
endfunction()
# A full disk while a part of the file is prepared in a temporary file: C zips what is there and reports success.
fix_source(src/packager.c "    fflush(file);
    return *buffer ?" "    if (fflush(file) || ferror(file))
        return LXW_ERROR_CREATING_TMPFILE;
    return *buffer ?")
# An image whose header gives a wrong length: where long has 32 bits, C jumps back in the file, and may do so for ever.
fix_source(src/worksheet.c "fseek(stream, offset, SEEK_CUR)" "offset > 0x7FFFFFFF ? -1 : fseek(stream, offset, SEEK_CUR)")
# Writing a number like 0.1 + 0.2 reads behind the end of this table, and what is there changes the last digit.
set(powers "1, 10, 100, 1000, 10000, 100000, 1000000, 10000000, 100000000, 1000000000")
fix_source(third_party/dtoa/emyg_dtoa.c "uint32_t kPow10[] = { ${powers} }" "uint64_t kPow10[] = { ${powers},
        10000000000ULL, 100000000000ULL, 1000000000000ULL, 10000000000000ULL, 100000000000000ULL, 1000000000000000ULL,
        10000000000000000ULL, 100000000000000000ULL, 1000000000000000000ULL, 10000000000000000000ULL }")

add_library(libxlsxwriter_cpp_c STATIC ${sources} $<TARGET_OBJECTS:zlibstatic>)
set_target_properties(libxlsxwriter_cpp_c PROPERTIES LINKER_LANGUAGE C)
target_include_directories(libxlsxwriter_cpp_c
    PUBLIC $<BUILD_INTERFACE:${c}/include> $<INSTALL_INTERFACE:${CMAKE_INSTALL_INCLUDEDIR}/libxlsxwriter_cpp>
    PRIVATE ${c}/src ${c}/third_party/dtoa ${zlib_BINARY_DIR} ${zlib_SOURCE_DIR} cmake/quiet)
target_compile_definitions(libxlsxwriter_cpp_c PRIVATE NOCRYPT NOUNCRYPT _CRT_SECURE_NO_WARNINGS
    USE_DTOA_LIBRARY # else a program with a Polish locale writes 1,5 for 1.5, and 0.1 + 0.2 loses its last digit
    USE_R_LANG # its switch for printing somewhere else than on stderr: cmake/quiet/R.h
    $<$<STREQUAL:${CMAKE_C_BYTE_ORDER},BIG_ENDIAN>:LXW_BIG_ENDIAN>)
# C gives plain chars to isxdigit() and tolower(), which is undefined for letters outside ASCII when char is signed.
target_compile_options(libxlsxwriter_cpp_c PRIVATE $<IF:$<C_COMPILER_ID:MSVC>,/J;/utf-8,-funsigned-char>)

# C++17 stand-ins for std::expected and std::span (header-only; the header picks std:: when it can).
# SOURCE_SUBDIR points nowhere on purpose: we only need their headers, not their CMake projects.
FetchContent_Declare(tl_expected
    GIT_REPOSITORY https://github.com/TartanLlama/expected.git
    GIT_TAG        v1.3.1
    GIT_SHALLOW    TRUE
    SOURCE_SUBDIR  none)
FetchContent_Declare(span_lite
    GIT_REPOSITORY https://github.com/martinmoene/span-lite.git
    GIT_TAG        v0.11.0
    GIT_SHALLOW    TRUE
    SOURCE_SUBDIR  none)
FetchContent_MakeAvailable(tl_expected span_lite)

add_library(libxlsxwriter_cpp INTERFACE)
add_library(libxlsxwriter_cpp::libxlsxwriter_cpp ALIAS libxlsxwriter_cpp) # same name as after find_package
target_include_directories(libxlsxwriter_cpp INTERFACE
    $<BUILD_INTERFACE:${CMAKE_CURRENT_SOURCE_DIR}/include>
    $<BUILD_INTERFACE:${tl_expected_SOURCE_DIR}/include>
    $<BUILD_INTERFACE:${span_lite_SOURCE_DIR}/include>
    # libxlsxwriter_cpp/ first: our xlsxwriter.h and stand-ins win over other copies in the same prefix
    $<INSTALL_INTERFACE:${CMAKE_INSTALL_INCLUDEDIR}/libxlsxwriter_cpp>
    $<INSTALL_INTERFACE:${CMAKE_INSTALL_INCLUDEDIR}>)
target_link_libraries(libxlsxwriter_cpp INTERFACE libxlsxwriter_cpp_c)
target_compile_features(libxlsxwriter_cpp INTERFACE cxx_std_17)

# cmake --install, then find_package(libxlsxwriter_cpp CONFIG) + libxlsxwriter_cpp::libxlsxwriter_cpp.
install(FILES include/xlsxwriter.hpp DESTINATION ${CMAKE_INSTALL_INCLUDEDIR})
# libxlsxwriter's headers and the stand-ins in a subdirectory, so they never overwrite another package's copy of the
# same files (a system libxlsxwriter installs xlsxwriter.h too).
install(FILES ${c}/include/xlsxwriter.h DESTINATION ${CMAKE_INSTALL_INCLUDEDIR}/libxlsxwriter_cpp)
install(DIRECTORY ${c}/include/xlsxwriter DESTINATION ${CMAKE_INSTALL_INCLUDEDIR}/libxlsxwriter_cpp)
install(FILES ${tl_expected_SOURCE_DIR}/include/tl/expected.hpp DESTINATION ${CMAKE_INSTALL_INCLUDEDIR}/libxlsxwriter_cpp/tl)
install(FILES ${span_lite_SOURCE_DIR}/include/nonstd/span.hpp DESTINATION ${CMAKE_INSTALL_INCLUDEDIR}/libxlsxwriter_cpp/nonstd)
install(TARGETS libxlsxwriter_cpp libxlsxwriter_cpp_c EXPORT libxlsxwriter_cpp-targets)
install(EXPORT libxlsxwriter_cpp-targets NAMESPACE libxlsxwriter_cpp:: DESTINATION ${CMAKE_INSTALL_LIBDIR}/cmake/libxlsxwriter_cpp)
install(FILES cmake/libxlsxwriter_cpp-config.cmake DESTINATION ${CMAKE_INSTALL_LIBDIR}/cmake/libxlsxwriter_cpp)

enable_testing()
add_executable(xlsxwriter_test test/xlsxwriter_test.cpp)
target_link_libraries(xlsxwriter_test PRIVATE libxlsxwriter_cpp)
add_test(NAME xlsxwriter_test COMMAND xlsxwriter_test)
# What libxlsxwriter prints on stderr.
set_tests_properties(xlsxwriter_test PROPERTIES FAIL_REGULAR_EXPRESSION "\\[(WARNING|ERROR)\\]")
