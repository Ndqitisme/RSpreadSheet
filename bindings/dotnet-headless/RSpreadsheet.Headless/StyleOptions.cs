using System.Text.Json.Serialization;

namespace RSpreadsheet.Headless;

/// <summary>Exception thrown when an RSpreadsheet native headless operation fails.</summary>
public sealed class SpreadsheetException : Exception
{
    public SpreadsheetException(string message)
        : base(message)
    {
    }
}

/// <summary>Ten range-border placement modes matching Excel and RSpreadsheet's Rust facade.</summary>
public enum BorderArea
{
    All,
    Inner,
    Outer,
    Top,
    Right,
    Bottom,
    Left,
    CenterH,
    CenterV,
    None,
}

/// <summary>Border line thickness and dash patterns supported by OpenXML and RSpreadsheet.</summary>
public enum BorderLineStyle
{
    None,
    Thin,
    Medium,
    Thick,
    Dashed,
    Dotted,
    Double,
    Hair,
}

/// <summary>Partial cell style update serialized to <c>rs_workbook_set_range_style_json</c>.</summary>
public sealed class StylePatch
{
    [JsonPropertyName("fontFamily")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? FontFamily { get; set; }

    [JsonPropertyName("fontSizePt")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public float? FontSizePt { get; set; }

    [JsonPropertyName("bold")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public bool? Bold { get; set; }

    [JsonPropertyName("italic")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public bool? Italic { get; set; }

    [JsonPropertyName("underline")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public bool? Underline { get; set; }

    [JsonPropertyName("strike")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public bool? Strike { get; set; }

    [JsonPropertyName("fgColor")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? FgColor { get; set; }

    [JsonPropertyName("bgColor")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? BgColor { get; set; }

    [JsonPropertyName("hAlign")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? HAlign { get; set; }

    [JsonPropertyName("vAlign")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? VAlign { get; set; }

    [JsonPropertyName("wrapText")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public bool? WrapText { get; set; }

    [JsonPropertyName("indent")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public byte? Indent { get; set; }

    [JsonPropertyName("numberFormat")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? NumberFormat { get; set; }

    [JsonPropertyName("numberFormatPreset")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public string? NumberFormatPreset { get; set; }

    [JsonPropertyName("checkbox")]
    [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
    public bool? Checkbox { get; set; }
}

/// <summary>Location and Excel error code of a failing cell returned by <see cref="HeadlessWorkbook.FindErrors"/>.</summary>
public sealed record CellErrorInfo(
    [property: JsonPropertyName("sheet_index")] int SheetIndex,
    [property: JsonPropertyName("sheet_name")] string SheetName,
    [property: JsonPropertyName("row")] uint Row,
    [property: JsonPropertyName("col")] uint Col,
    [property: JsonPropertyName("address")] string Address,
    [property: JsonPropertyName("error_code")] string ErrorCode);

/// <summary>Save warning diagnostics returned by <see cref="HeadlessWorkbook.GetSaveWarnings"/>.</summary>
public sealed record SaveWarnings(
    [property: JsonPropertyName("control_count")] uint ControlCount,
    [property: JsonPropertyName("control_sheets")] IReadOnlyList<string> ControlSheets,
    [property: JsonPropertyName("ole_object_count")] uint OleObjectCount,
    [property: JsonPropertyName("ole_object_sheets")] IReadOnlyList<string> OleObjectSheets,
    [property: JsonPropertyName("unshifted_formula_count")] uint UnshiftedFormulaCount,
    [property: JsonPropertyName("unshifted_formula_sheets")] IReadOnlyList<string> UnshiftedFormulaSheets,
    [property: JsonPropertyName("stale_external_formula_count")] int StaleExternalFormulaCount)
{
    public bool HasWarnings =>
        ControlCount > 0 || OleObjectCount > 0 || UnshiftedFormulaCount > 0 || StaleExternalFormulaCount > 0;
}
