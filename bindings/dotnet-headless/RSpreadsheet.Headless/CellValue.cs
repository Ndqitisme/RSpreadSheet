using System.Text.Json;

namespace RSpreadsheet.Headless;

/// <summary>Discriminant of a typed spreadsheet cell value.</summary>
public enum CellValueKind
{
    Empty = 0,
    Number = 1,
    Text = 2,
    Bool = 3,
    Error = 4,
}

/// <summary>Immutable typed cell value returned by <see cref="HeadlessWorkbook.GetValue"/>.</summary>
public readonly record struct CellValue
{
    public static CellValue Empty => default;

    public CellValueKind Kind { get; init; }
    public double? NumberValue { get; init; }
    public string? TextValue { get; init; }
    public bool? BoolValue { get; init; }
    public string? ErrorCode { get; init; }

    public static CellValue FromNumber(double value) =>
        new() { Kind = CellValueKind.Number, NumberValue = value };

    public static CellValue FromText(string value) =>
        new() { Kind = CellValueKind.Text, TextValue = value };

    public static CellValue FromBool(bool value) =>
        new() { Kind = CellValueKind.Bool, BoolValue = value };

    public static CellValue FromError(string code) =>
        new() { Kind = CellValueKind.Error, ErrorCode = code };

    internal static CellValue ParseJson(string json)
    {
        using JsonDocument doc = JsonDocument.Parse(json);
        JsonElement root = doc.RootElement;
        string? kind = root.GetProperty("type").GetString();
        return kind switch
        {
            "Empty" => Empty,
            "Number" => FromNumber(root.GetProperty("value").GetDouble()),
            "Text" => FromText(root.GetProperty("value").GetString() ?? string.Empty),
            "Bool" => FromBool(root.GetProperty("value").GetBoolean()),
            "Error" => FromError(root.GetProperty("value").GetString() ?? "#VALUE!"),
            _ => throw new SpreadsheetException($"Unexpected cell value JSON type: {kind}"),
        };
    }
}
