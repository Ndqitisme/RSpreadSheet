using System.Runtime.InteropServices;

namespace RSpreadsheet.Headless;

internal static class NativeMethods
{
    private const string Lib = "rspreadsheet_ffi";

    static NativeMethods()
    {
        NativeLibraryLoader.EnsureRegistered();
    }

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_new(
        [MarshalAs(UnmanagedType.LPUTF8Str)] string? locale);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_open_xlsx(
        byte[] bytes,
        nuint len,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string? locale,
        int recalculate);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_open_bytes(
        byte[] bytes,
        nuint len,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string? locale,
        int recalculate);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_open_file(
        [MarshalAs(UnmanagedType.LPUTF8Str)] string path,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string? locale,
        int recalculate);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_save_xlsx(
        WorkbookSafeHandle wb,
        out IntPtr outPtr,
        out nuint outLen);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_save_xlsx_file(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string path);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_save_csv(
        WorkbookSafeHandle wb,
        nuint sheetIndex,
        byte delimiter,
        int utf8Bom,
        out IntPtr outPtr,
        out nuint outLen);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_set_value(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string address,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string value);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_set_number(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string address,
        double value);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_set_text(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string address,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string text);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_set_bool(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string address,
        int value);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_clear_cell(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string address);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_set_formula(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string address,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string formula);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_get_formatted(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string address);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_get_value_json(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string address);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_get_formula(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string address);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_recalculate(WorkbookSafeHandle wb);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_set_pause_recalc(WorkbookSafeHandle wb, int paused);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_set_locale(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string locale);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_sheet_names_json(WorkbookSafeHandle wb);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_add_sheet(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string name);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_rename_sheet(
        WorkbookSafeHandle wb,
        nuint sheetIndex,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string newName);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_delete_sheet(
        WorkbookSafeHandle wb,
        nuint sheetIndex);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_set_range_style_json(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string range,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string styleJson);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern int rs_workbook_set_range_border(
        WorkbookSafeHandle wb,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string range,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string area,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string lineStyle,
        [MarshalAs(UnmanagedType.LPUTF8Str)] string? colorHex);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_errors_json(WorkbookSafeHandle wb);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_save_warnings_json(WorkbookSafeHandle wb);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_summary_json(WorkbookSafeHandle wb);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_last_error(IntPtr wb);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern IntPtr rs_workbook_last_error(WorkbookSafeHandle wb);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern void rs_string_free(IntPtr ptr);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern void rs_bytes_free(IntPtr ptr, nuint len);

    [DllImport(Lib, CallingConvention = CallingConvention.Cdecl, ExactSpelling = true)]
    internal static extern void rs_workbook_free(IntPtr wb);
}
