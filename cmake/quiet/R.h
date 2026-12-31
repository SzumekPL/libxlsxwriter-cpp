/* libxlsxwriter prints its warnings and errors on stderr, or, with USE_R_LANG, by REprintf() from the R.h of the
 * R language. This R.h prints nothing: the same errors come back as codes. */
#define REprintf(...) ((void) 0)
