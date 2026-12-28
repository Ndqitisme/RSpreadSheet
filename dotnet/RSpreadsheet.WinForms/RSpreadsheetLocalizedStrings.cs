namespace RSpreadsheet.WinForms;

/// <summary>
/// Culture-aware UI strings for native WinForms dialogs and fallback error notices
/// (<c>vi-VN</c>, <c>en-US</c>, <c>zh-CN</c>).
/// </summary>
internal static class RSpreadsheetLocalizedStrings
{
    private enum UiLocale
    {
        Vi,
        En,
        Zh,
    }

    private static UiLocale ResolveLocale(string? culture)
    {
        if (string.IsNullOrWhiteSpace(culture))
        {
            return UiLocale.Vi;
        }

        string lower = culture.Trim().ToLowerInvariant();
        if (lower.StartsWith("zh", StringComparison.Ordinal))
        {
            return UiLocale.Zh;
        }

        if (lower.StartsWith("en", StringComparison.Ordinal))
        {
            return UiLocale.En;
        }

        return UiLocale.Vi;
    }

    internal static string GetSaveFileDialogFilter(string? culture, string format)
    {
        bool isCsv = string.Equals(format, "csv", StringComparison.OrdinalIgnoreCase);
        return ResolveLocale(culture) switch
        {
            UiLocale.Zh => isCsv
                ? "CSV 文件 (*.csv)|*.csv|所有文件 (*.*)|*.*"
                : "Excel 工作簿 (*.xlsx)|*.xlsx|所有文件 (*.*)|*.*",
            UiLocale.En => isCsv
                ? "CSV File (*.csv)|*.csv|All Files (*.*)|*.*"
                : "Excel Workbook (*.xlsx)|*.xlsx|All Files (*.*)|*.*",
            _ => isCsv
                ? "Tệp CSV (*.csv)|*.csv|Tất cả tệp (*.*)|*.*"
                : "Bảng tính Excel (*.xlsx)|*.xlsx|Tất cả tệp (*.*)|*.*",
        };
    }

    internal static string GetSaveFileDialogTitle(string? culture, bool saveAs) =>
        ResolveLocale(culture) switch
        {
            UiLocale.Zh => saveAs ? "另存为" : "保存工作簿",
            UiLocale.En => saveAs ? "Save As" : "Save Workbook",
            _ => saveAs ? "Lưu thành..." : "Lưu bảng tính",
        };

    internal static string GetUnexpectedErrorMessage(string? culture) =>
        ResolveLocale(culture) switch
        {
            UiLocale.Zh => "发生了意外的表格错误。",
            UiLocale.En => "An unexpected spreadsheet error occurred.",
            _ => "Đã xảy ra lỗi bảng tính không mong muốn.",
        };
}
