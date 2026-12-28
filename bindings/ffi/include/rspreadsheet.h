/*
 * RSpreadsheet C-ABI Headless FFI Header
 * Licensed under MIT OR Apache-2.0
 */

#ifndef RSPREADSHEET_FFI_H
#define RSPREADSHEET_FFI_H

#include <stddef.h>
#include <stdint.h>

#ifdef __cplusplus
extern "C" {
#endif

/** Opaque handle to a headless RSpreadsheet workbook session. */
typedef struct RsWorkbook RsWorkbook;

/* Lifecycle & I/O */
RsWorkbook* rs_workbook_new(const char* locale);
RsWorkbook* rs_workbook_open_xlsx(
    const uint8_t* bytes,
    size_t len,
    const char* locale,
    int32_t recalculate);
RsWorkbook* rs_workbook_open_bytes(
    const uint8_t* bytes,
    size_t len,
    const char* locale,
    int32_t recalculate);
RsWorkbook* rs_workbook_open_file(
    const char* path,
    const char* locale,
    int32_t recalculate);
int32_t rs_workbook_save_xlsx(
    const RsWorkbook* wb,
    uint8_t** out_ptr,
    size_t* out_len);
int32_t rs_workbook_save_xlsx_file(const RsWorkbook* wb, const char* path);
int32_t rs_workbook_save_csv(
    const RsWorkbook* wb,
    size_t sheet_index,
    uint8_t delimiter,
    int32_t utf8_bom,
    uint8_t** out_ptr,
    size_t* out_len);

/* Cell mutation & reading */
int32_t rs_workbook_set_value(
    RsWorkbook* wb,
    const char* address,
    const char* value);
int32_t rs_workbook_set_number(
    RsWorkbook* wb,
    const char* address,
    double value);
int32_t rs_workbook_set_text(
    RsWorkbook* wb,
    const char* address,
    const char* text);
int32_t rs_workbook_set_bool(
    RsWorkbook* wb,
    const char* address,
    int32_t value);
int32_t rs_workbook_clear_cell(RsWorkbook* wb, const char* address);
int32_t rs_workbook_set_formula(
    RsWorkbook* wb,
    const char* address,
    const char* formula);
char* rs_workbook_get_formatted(const RsWorkbook* wb, const char* address);
char* rs_workbook_get_value_json(const RsWorkbook* wb, const char* address);
char* rs_workbook_get_formula(const RsWorkbook* wb, const char* address);

/* Recalculation, locale, sheets, styling & diagnostics */
int32_t rs_workbook_recalculate(RsWorkbook* wb);
int32_t rs_workbook_set_pause_recalc(RsWorkbook* wb, int32_t paused);
int32_t rs_workbook_set_locale(RsWorkbook* wb, const char* locale);
char* rs_workbook_sheet_names_json(const RsWorkbook* wb);
int32_t rs_workbook_add_sheet(RsWorkbook* wb, const char* name);
int32_t rs_workbook_rename_sheet(
    RsWorkbook* wb,
    size_t sheet_index,
    const char* new_name);
int32_t rs_workbook_delete_sheet(RsWorkbook* wb, size_t sheet_index);
int32_t rs_workbook_set_range_style_json(
    RsWorkbook* wb,
    const char* range,
    const char* style_json);
int32_t rs_workbook_set_range_border(
    RsWorkbook* wb,
    const char* range,
    const char* area,
    const char* line_style,
    const char* color_hex);
char* rs_workbook_errors_json(const RsWorkbook* wb);
char* rs_workbook_save_warnings_json(const RsWorkbook* wb);
char* rs_workbook_summary_json(const RsWorkbook* wb);

/* Error inspection & memory management */
/**
 * Borrowed error message valid until the next FFI call on `wb` or the current thread.
 * Do NOT pass the returned pointer to `rs_string_free`.
 */
const char* rs_workbook_last_error(const RsWorkbook* wb);
void rs_string_free(char* ptr);
void rs_bytes_free(uint8_t* ptr, size_t len);
void rs_workbook_free(RsWorkbook* wb);

#ifdef __cplusplus
}
#endif

#endif /* RSPREADSHEET_FFI_H */
