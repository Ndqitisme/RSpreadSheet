using System.Runtime.InteropServices;
using System.Text.Json;

namespace RSpreadsheet.Headless;

/// <summary>
/// Headless .NET spreadsheet workbook powered by RSpreadsheet's native Rust engine via P/Invoke.
/// </summary>
public sealed class HeadlessWorkbook : IDisposable
{
    private readonly WorkbookSafeHandle _handle;
    private bool _disposed;

    private HeadlessWorkbook(WorkbookSafeHandle handle)
    {
        _handle = handle;
    }

    /// <summary>Creates a blank workbook with a single <c>Sheet1</c> worksheet.</summary>
    public static HeadlessWorkbook Create(string locale = "vi-VN")
    {
        ValidateNoNullChar(locale, nameof(locale));
        IntPtr ptr = NativeMethods.rs_workbook_new(locale);
        if (ptr == IntPtr.Zero)
        {
            throw new SpreadsheetException(ReadThreadError());
        }
        return new HeadlessWorkbook(new WorkbookSafeHandle(ptr));
    }

    /// <summary>Opens an <c>.xlsx</c>, <c>.xls</c>, or <c>.csv</c> file from disk.</summary>
    public static HeadlessWorkbook Open(string filePath, string locale = "vi-VN", bool recalculate = false)
    {
        ArgumentException.ThrowIfNullOrEmpty(filePath);
        ValidateNoNullChar(filePath, nameof(filePath));
        ValidateNoNullChar(locale, nameof(locale));
        IntPtr ptr = NativeMethods.rs_workbook_open_file(filePath, locale, recalculate ? 1 : 0);
        if (ptr == IntPtr.Zero)
        {
            throw new SpreadsheetException(ReadThreadError());
        }
        return new HeadlessWorkbook(new WorkbookSafeHandle(ptr));
    }

    /// <summary>Opens a strict OpenXML <c>.xlsx</c> / <c>.xlsm</c> payload from memory.</summary>
    public static HeadlessWorkbook FromXlsxBytes(
        ReadOnlySpan<byte> bytes,
        string locale = "vi-VN",
        bool recalculate = false) => OpenMemoryBytes(bytes, locale, recalculate, strictXlsx: true);

    /// <summary>Auto-detects format (<c>.xlsx</c>, <c>.xls</c>, or <c>.csv</c>) and opens a workbook from memory.</summary>
    public static HeadlessWorkbook FromBytes(
        ReadOnlySpan<byte> bytes,
        string locale = "vi-VN",
        bool recalculate = false) => OpenMemoryBytes(bytes, locale, recalculate, strictXlsx: false);

    private static HeadlessWorkbook OpenMemoryBytes(
        ReadOnlySpan<byte> bytes,
        string locale,
        bool recalculate,
        bool strictXlsx)
    {
        ValidateNoNullChar(locale, nameof(locale));
        if (bytes.IsEmpty)
        {
            throw new SpreadsheetException("Input byte buffer is empty.");
        }
        byte[] buffer = bytes.ToArray();
        IntPtr ptr = strictXlsx
            ? NativeMethods.rs_workbook_open_xlsx(buffer, (nuint)buffer.Length, locale, recalculate ? 1 : 0)
            : NativeMethods.rs_workbook_open_bytes(buffer, (nuint)buffer.Length, locale, recalculate ? 1 : 0);
        if (ptr == IntPtr.Zero)
        {
            throw new SpreadsheetException(ReadThreadError());
        }
        return new HeadlessWorkbook(new WorkbookSafeHandle(ptr));
    }

    /// <summary>Gets worksheet names in tab order.</summary>
    public IReadOnlyList<string> SheetNames
    {
        get
        {
            string json = TakeRequiredString(NativeMethods.rs_workbook_sheet_names_json(RequireHandle()));
            return JsonSerializer.Deserialize<List<string>>(json) ?? [];
        }
    }

    /// <summary>Adds a worksheet and returns its zero-based index.</summary>
    public int AddSheet(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ValidateNoNullChar(name, nameof(name));
        return CheckReturnCode(NativeMethods.rs_workbook_add_sheet(RequireHandle(), name));
    }

    /// <summary>Renames the worksheet at zero-based <paramref name="sheetIndex"/>.</summary>
    public void RenameSheet(int sheetIndex, string newName)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(sheetIndex);
        ArgumentException.ThrowIfNullOrEmpty(newName);
        ValidateNoNullChar(newName, nameof(newName));
        CheckReturnCode(NativeMethods.rs_workbook_rename_sheet(RequireHandle(), (nuint)sheetIndex, newName));
    }

    /// <summary>Deletes the worksheet at zero-based <paramref name="sheetIndex"/>.</summary>
    public void DeleteSheet(int sheetIndex)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(sheetIndex);
        CheckReturnCode(NativeMethods.rs_workbook_delete_sheet(RequireHandle(), (nuint)sheetIndex));
    }

    /// <summary>Switches the active display and input-parsing locale.</summary>
    public void SetLocale(string locale)
    {
        ArgumentException.ThrowIfNullOrEmpty(locale);
        ValidateNoNullChar(locale, nameof(locale));
        CheckReturnCode(NativeMethods.rs_workbook_set_locale(RequireHandle(), locale));
    }

    /// <summary>Applies locale-aware user input text (number, date, percent, formula, or text).</summary>
    public void SetInput(string address, string rawInput)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ArgumentNullException.ThrowIfNull(rawInput);
        ValidateNoNullChar(address, nameof(address));
        ValidateNoNullChar(rawInput, nameof(rawInput));
        CheckReturnCode(NativeMethods.rs_workbook_set_value(RequireHandle(), address, rawInput));
    }

    /// <summary>Sets an explicit IEEE 754 number at A1 <paramref name="address"/>.</summary>
    public void SetNumber(string address, double value)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ValidateNoNullChar(address, nameof(address));
        CheckReturnCode(NativeMethods.rs_workbook_set_number(RequireHandle(), address, value));
    }

    /// <summary>Sets an explicit literal text string at A1 <paramref name="address"/>.</summary>
    public void SetText(string address, string text)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ArgumentNullException.ThrowIfNull(text);
        ValidateNoNullChar(address, nameof(address));
        ValidateNoNullChar(text, nameof(text));
        CheckReturnCode(NativeMethods.rs_workbook_set_text(RequireHandle(), address, text));
    }

    /// <summary>Sets an explicit boolean value at A1 <paramref name="address"/>.</summary>
    public void SetBool(string address, bool value)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ValidateNoNullChar(address, nameof(address));
        CheckReturnCode(NativeMethods.rs_workbook_set_bool(RequireHandle(), address, value ? 1 : 0));
    }

    /// <summary>Clears the value and formula of A1 <paramref name="address"/> while preserving style.</summary>
    public void ClearCell(string address)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ValidateNoNullChar(address, nameof(address));
        CheckReturnCode(NativeMethods.rs_workbook_clear_cell(RequireHandle(), address));
    }

    /// <summary>Installs and evaluates a formula at A1 <paramref name="address"/>.</summary>
    public void SetFormula(string address, string formula)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ArgumentException.ThrowIfNullOrEmpty(formula);
        ValidateNoNullChar(address, nameof(address));
        ValidateNoNullChar(formula, nameof(formula));
        CheckReturnCode(NativeMethods.rs_workbook_set_formula(RequireHandle(), address, formula));
    }

    /// <summary>Reads the typed cell value at A1 <paramref name="address"/>.</summary>
    public CellValue GetValue(string address)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ValidateNoNullChar(address, nameof(address));
        string json = TakeRequiredString(NativeMethods.rs_workbook_get_value_json(RequireHandle(), address));
        return CellValue.ParseJson(json);
    }

    /// <summary>Reads the locale-formatted display string at A1 <paramref name="address"/>.</summary>
    public string GetFormatted(string address)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ValidateNoNullChar(address, nameof(address));
        return TakeRequiredString(NativeMethods.rs_workbook_get_formatted(RequireHandle(), address));
    }

    /// <summary>Reads the formula string bound to A1 <paramref name="address"/>, or <c>null</c>.</summary>
    public string? GetFormula(string address)
    {
        ArgumentException.ThrowIfNullOrEmpty(address);
        ValidateNoNullChar(address, nameof(address));
        WorkbookSafeHandle handle = RequireHandle();
        IntPtr ptr = NativeMethods.rs_workbook_get_formula(handle, address);
        if (ptr == IntPtr.Zero)
        {
            IntPtr errPtr = NativeMethods.rs_workbook_last_error(handle);
            if (errPtr != IntPtr.Zero)
            {
                throw new SpreadsheetException(Marshal.PtrToStringUTF8(errPtr) ?? "Failed to read formula.");
            }
            return null;
        }
        return TakeOwnedString(ptr);
    }

    /// <summary>Forces recalculation of all formulas and returns the count of evaluated formulas.</summary>
    public int Recalculate() => CheckReturnCode(NativeMethods.rs_workbook_recalculate(RequireHandle()));

    /// <summary>Pauses automatic recalculation during bulk mutations.</summary>
    public void PauseRecalc() => CheckReturnCode(NativeMethods.rs_workbook_set_pause_recalc(RequireHandle(), 1));

    /// <summary>Resumes automatic recalculation and evaluates all pending dirty formulas.</summary>
    public int ResumeRecalc() => CheckReturnCode(NativeMethods.rs_workbook_set_pause_recalc(RequireHandle(), 0));

    /// <summary>Runs <paramref name="action"/> with recalculation paused and evaluates once on exit.</summary>
    public int WithPausedRecalc(Action<HeadlessWorkbook> action)
    {
        ArgumentNullException.ThrowIfNull(action);
        PauseRecalc();
        bool succeeded = false;
        try
        {
            action(this);
            succeeded = true;
        }
        finally
        {
            if (!succeeded && !_disposed)
            {
                _ = NativeMethods.rs_workbook_set_pause_recalc(_handle, 0);
            }
        }
        return ResumeRecalc();
    }

    /// <summary>Applies a <see cref="StylePatch"/> across A1 <paramref name="rangeAddress"/>.</summary>
    public void SetRangeStyle(string rangeAddress, StylePatch style)
    {
        ArgumentException.ThrowIfNullOrEmpty(rangeAddress);
        ArgumentNullException.ThrowIfNull(style);
        ValidateNoNullChar(rangeAddress, nameof(rangeAddress));
        string json = JsonSerializer.Serialize(style);
        ValidateNoNullChar(json, nameof(style));
        CheckReturnCode(NativeMethods.rs_workbook_set_range_style_json(RequireHandle(), rangeAddress, json));
    }

    /// <summary>Applies a 10-mode border placement across A1 <paramref name="rangeAddress"/>.</summary>
    public void SetRangeBorder(
        string rangeAddress,
        BorderArea area,
        BorderLineStyle lineStyle = BorderLineStyle.Thin,
        string? colorHex = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(rangeAddress);
        ValidateNoNullChar(rangeAddress, nameof(rangeAddress));
        if (colorHex is not null)
        {
            ValidateNoNullChar(colorHex, nameof(colorHex));
        }
        string areaName = area switch
        {
            BorderArea.All => "all",
            BorderArea.Inner => "inner",
            BorderArea.Outer => "outer",
            BorderArea.Top => "top",
            BorderArea.Right => "right",
            BorderArea.Bottom => "bottom",
            BorderArea.Left => "left",
            BorderArea.CenterH => "centerH",
            BorderArea.CenterV => "centerV",
            BorderArea.None => "none",
            _ => throw new ArgumentOutOfRangeException(nameof(area)),
        };
        string styleName = lineStyle.ToString().ToLowerInvariant();
        CheckReturnCode(
            NativeMethods.rs_workbook_set_range_border(RequireHandle(), rangeAddress, areaName, styleName, colorHex));
    }

    /// <summary>Serializes the workbook to OpenXML <c>.xlsx</c> bytes.</summary>
    public byte[] ToXlsxBytes()
    {
        CheckReturnCode(NativeMethods.rs_workbook_save_xlsx(RequireHandle(), out IntPtr ptr, out nuint len));
        return TakeOwnedBytes(ptr, len);
    }

    /// <summary>Saves the workbook to an <c>.xlsx</c> file on disk.</summary>
    public void SaveXlsx(string filePath)
    {
        ArgumentException.ThrowIfNullOrEmpty(filePath);
        ValidateNoNullChar(filePath, nameof(filePath));
        CheckReturnCode(NativeMethods.rs_workbook_save_xlsx_file(RequireHandle(), filePath));
    }

    /// <summary>Exports worksheet <paramref name="sheetIndex"/> to RFC 4180 CSV/TSV bytes.</summary>
    public byte[] ToCsvBytes(int sheetIndex = 0, byte delimiter = (byte)',', bool utf8Bom = false)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(sheetIndex);
        CheckReturnCode(
            NativeMethods.rs_workbook_save_csv(
                RequireHandle(),
                (nuint)sheetIndex,
                delimiter,
                utf8Bom ? 1 : 0,
                out IntPtr ptr,
                out nuint len));
        return TakeOwnedBytes(ptr, len);
    }

    /// <summary>Returns all cells currently evaluating to Excel error values.</summary>
    public IReadOnlyList<CellErrorInfo> FindErrors()
    {
        string json = TakeRequiredString(NativeMethods.rs_workbook_errors_json(RequireHandle()));
        return JsonSerializer.Deserialize<List<CellErrorInfo>>(json) ?? [];
    }

    /// <summary>Returns save-warning diagnostics for the workbook.</summary>
    public SaveWarnings GetSaveWarnings()
    {
        string json = TakeRequiredString(NativeMethods.rs_workbook_save_warnings_json(RequireHandle()));
        return JsonSerializer.Deserialize<SaveWarnings>(json)
            ?? throw new SpreadsheetException("Failed to deserialize save warnings JSON.");
    }

    /// <summary>Returns the full workbook diagnostics summary as JSON.</summary>
    public string GetSummaryJson() =>
        TakeRequiredString(NativeMethods.rs_workbook_summary_json(RequireHandle()));

    /// <summary>Releases the native Rust workbook handle deterministically.</summary>
    public void Dispose()
    {
        if (!_disposed)
        {
            _disposed = true;
            _handle.Dispose();
        }
    }

    private static void ValidateNoNullChar(string value, string paramName)
    {
        if (value.Contains('\0'))
        {
            throw new ArgumentException("Embedded NUL character is not permitted.", paramName);
        }
    }

    private WorkbookSafeHandle RequireHandle()
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        return _handle;
    }

    private int CheckReturnCode(int code)
    {
        if (code < 0)
        {
            throw new SpreadsheetException(ReadHandleError(_handle));
        }
        return code;
    }

    private string TakeRequiredString(IntPtr ptr)
    {
        if (ptr == IntPtr.Zero)
        {
            throw new SpreadsheetException(ReadHandleError(_handle));
        }
        return TakeOwnedString(ptr);
    }

    private static string TakeOwnedString(IntPtr ptr)
    {
        try
        {
            return Marshal.PtrToStringUTF8(ptr) ?? string.Empty;
        }
        finally
        {
            NativeMethods.rs_string_free(ptr);
        }
    }

    private static byte[] TakeOwnedBytes(IntPtr ptr, nuint len)
    {
        if (ptr == IntPtr.Zero || len == 0)
        {
            return [];
        }
        try
        {
            int count = checked((int)len);
            byte[] copy = new byte[count];
            Marshal.Copy(ptr, copy, 0, count);
            return copy;
        }
        finally
        {
            NativeMethods.rs_bytes_free(ptr, len);
        }
    }

    private static string ReadThreadError()
    {
        IntPtr ptr = NativeMethods.rs_workbook_last_error(IntPtr.Zero);
        return ptr == IntPtr.Zero
            ? "Native rspreadsheet_ffi call failed."
            : Marshal.PtrToStringUTF8(ptr) ?? "Native rspreadsheet_ffi call failed.";
    }

    private static string ReadHandleError(WorkbookSafeHandle handle)
    {
        IntPtr ptr = NativeMethods.rs_workbook_last_error(handle);
        return ptr == IntPtr.Zero
            ? ReadThreadError()
            : Marshal.PtrToStringUTF8(ptr) ?? "Native rspreadsheet_ffi call failed.";
    }
}
