using System.ComponentModel;
using System.Text.Json.Serialization;

namespace RSpreadsheet.WinForms;

/// <summary>
/// Visual theme preference for <see cref="RSpreadsheetControl"/>.
/// </summary>
public enum RSpreadsheetTheme
{
    /// <summary>Warm Stone Light theme (<c>#FAF8F5</c> / <c>#FFFFFF</c>).</summary>
    Light = 0,

    /// <summary>Warm Stone Dark theme (<c>#221F1C</c> / <c>#2B2724</c>) with WCAG <c>CellInkMap</c>.</summary>
    Dark = 1,

    /// <summary>Follows the operating system color scheme preference.</summary>
    Auto = 2,
}

/// <summary>
/// Grid display layout mode matching <c>&lt;r-spreadsheet mode="..."&gt;</c>.
/// </summary>
public enum RSpreadsheetDisplayMode
{
    /// <summary>Classic spreadsheet grid mode (centered A/B/C headers, 28px header height).</summary>
    Sheet = 0,

    /// <summary>Structured table display mode (left-aligned headers, 32px header height).</summary>
    Table = 1,

    /// <summary>Viewer-only read-only mode (hides toolbar and formula bar; keeps selection, Copy, Find, Zoom, and sheet tabs).</summary>
    Viewer = 2,
}

/// <summary>
/// Paper size supported by the RSpreadsheet vector pagination and PDF print engine.
/// </summary>
public enum RSpreadsheetPaperSize
{
    /// <summary>ISO A4 (210 mm × 297 mm).</summary>
    A4 = 0,

    /// <summary>US Letter (215.9 mm × 279.4 mm).</summary>
    Letter = 1,

    /// <summary>ISO A3 (297 mm × 420 mm).</summary>
    A3 = 2,

    /// <summary>US Legal (215.9 mm × 355.6 mm).</summary>
    Legal = 3,
}

/// <summary>
/// Page orientation for printing and PDF export.
/// </summary>
public enum RSpreadsheetPrintOrientation
{
    /// <summary>Vertical portrait orientation.</summary>
    Portrait = 0,

    /// <summary>Horizontal landscape orientation.</summary>
    Landscape = 1,
}

/// <summary>
/// Scaling mode applied by the whole-cell pagination engine.
/// </summary>
public enum RSpreadsheetPrintFitMode
{
    /// <summary>Uses explicit <see cref="RSpreadsheetPrintOptions.ScaleFactor"/>.</summary>
    Actual = 0,

    /// <summary>Fits all columns onto a single page width without slicing cells.</summary>
    FitColumns = 1,

    /// <summary>Fits the entire active worksheet onto one page.</summary>
    FitSheet = 2,
}

/// <summary>
/// Authentication mechanism for LAN/WebSocket collaboration sessions.
/// </summary>
public enum RSpreadsheetCollabAuthKind
{
    /// <summary>No authentication token.</summary>
    None = 0,

    /// <summary>6-digit LAN session PIN.</summary>
    Pin = 1,

    /// <summary>Bearer token authentication.</summary>
    Bearer = 2,

    /// <summary>Custom token authentication.</summary>
    Custom = 3,
}

/// <summary>
/// Connection lifecycle state of a collaboration session.
/// </summary>
public enum RSpreadsheetCollabState
{
    /// <summary>Not connected to any collaboration server.</summary>
    Disconnected = 0,

    /// <summary>Establishing WebSocket connection and RSWS handshake.</summary>
    Connecting = 1,

    /// <summary>Connected and synchronizing deltas/presence.</summary>
    Connected = 2,

    /// <summary>Connection dropped; retrying with exponential backoff.</summary>
    Reconnecting = 3,

    /// <summary>Session encountered an error.</summary>
    Error = 4,
}

/// <summary>
/// Options controlling vector PDF export and printing. Defaults to Light paper
/// (<see cref="ForceLightTheme"/> = <c>true</c>) regardless of UI Dark Mode.
/// </summary>
public sealed class RSpreadsheetPrintOptions
{
    /// <summary>Minimum allowed scale factor (10%).</summary>
    public const double MinScaleFactor = 0.1;

    /// <summary>Maximum allowed scale factor (400%).</summary>
    public const double MaxScaleFactor = 4.0;

    /// <summary>Gets or sets the target paper size. Default: <see cref="RSpreadsheetPaperSize.A4"/>.</summary>
    public RSpreadsheetPaperSize PaperSize { get; set; } = RSpreadsheetPaperSize.A4;

    /// <summary>Gets or sets the page orientation. Default: <see cref="RSpreadsheetPrintOrientation.Portrait"/>.</summary>
    public RSpreadsheetPrintOrientation Orientation { get; set; } = RSpreadsheetPrintOrientation.Portrait;

    /// <summary>Gets or sets how content fits onto pages. Default: <see cref="RSpreadsheetPrintFitMode.Actual"/>.</summary>
    public RSpreadsheetPrintFitMode FitMode { get; set; } = RSpreadsheetPrintFitMode.Actual;

    /// <summary>
    /// Gets or sets the uniform scale factor when <see cref="FitMode"/> is <see cref="RSpreadsheetPrintFitMode.Actual"/>.
    /// Must be in <c>(0, 4.0]</c> (specifically <c>[0.1, 4.0]</c>). Default: <c>1.0</c>.
    /// </summary>
    public double ScaleFactor { get; set; } = 1.0;

    /// <summary>Gets or sets the top page margin in millimeters (must be &gt;= 0). Default: <c>12.7</c>.</summary>
    public double MarginTopMm { get; set; } = 12.7;

    /// <summary>Gets or sets the right page margin in millimeters (must be &gt;= 0). Default: <c>12.7</c>.</summary>
    public double MarginRightMm { get; set; } = 12.7;

    /// <summary>Gets or sets the bottom page margin in millimeters (must be &gt;= 0). Default: <c>12.7</c>.</summary>
    public double MarginBottomMm { get; set; } = 12.7;

    /// <summary>Gets or sets the left page margin in millimeters (must be &gt;= 0). Default: <c>12.7</c>.</summary>
    public double MarginLeftMm { get; set; } = 12.7;

    /// <summary>Gets or sets the header margin in millimeters (must be &gt;= 0). Default: <c>8.0</c>.</summary>
    public double MarginHeaderMm { get; set; } = 8.0;

    /// <summary>Gets or sets the footer margin in millimeters (must be &gt;= 0). Default: <c>8.0</c>.</summary>
    public double MarginFooterMm { get; set; } = 8.0;

    /// <summary>Gets or sets the number of top rows repeated on each printed page (&gt;= 0).</summary>
    public int RepeatHeaderRows { get; set; }

    /// <summary>Gets or sets the number of left columns repeated on each printed page (&gt;= 0).</summary>
    public int RepeatHeaderCols { get; set; }

    /// <summary>Gets or sets whether cell gridlines are rendered in the printed output. Default: <c>true</c>.</summary>
    public bool ShowGridlines { get; set; } = true;

    /// <summary>Gets or sets whether column/row headings (A, B, C / 1, 2, 3) are rendered. Default: <c>false</c>.</summary>
    public bool ShowHeadings { get; set; }

    /// <summary>Gets or sets whether cell background fills are printed. Default: <c>true</c>.</summary>
    public bool ShouldPrintBackgrounds { get; set; } = true;

    /// <summary>
    /// Gets or sets whether Dark Mode is bypassed to always print on clean white paper (<c>#FFFFFF</c>).
    /// Default: <c>true</c>.
    /// </summary>
    public bool ForceLightTheme { get; set; } = true;

    /// <summary>Gets or sets an optional header template supporting tokens (<c>&amp;P</c>, <c>&amp;N</c>, <c>&amp;D</c>, <c>&amp;F</c>, <c>&amp;A</c>).</summary>
    public string? HeaderTemplate { get; set; }

    /// <summary>Gets or sets an optional footer template supporting tokens (<c>&amp;P</c>, <c>&amp;N</c>, <c>&amp;D</c>, <c>&amp;F</c>, <c>&amp;A</c>).</summary>
    public string? FooterTemplate { get; set; }

    /// <summary>Gets or sets an optional workbook title displayed in print headers.</summary>
    public string? WorkbookTitle { get; set; }

    /// <summary>
    /// Internal Portrait paper width override in millimeters (populated from the worksheet's own
    /// <c>PageSetup</c>, including <c>CustomMm</c>, when <c>PrintToPdfAsync</c> is called with <c>options == null</c>).
    /// </summary>
    internal double? CustomBaseWidthMm { get; set; }

    /// <summary>
    /// Internal Portrait paper height override in millimeters (populated from the worksheet's own
    /// <c>PageSetup</c>, including <c>CustomMm</c>, when <c>PrintToPdfAsync</c> is called with <c>options == null</c>).
    /// </summary>
    internal double? CustomBaseHeightMm { get; set; }

    /// <summary>
    /// Validates all numeric bounds and throws <see cref="ArgumentOutOfRangeException"/> when invalid.
    /// </summary>
    public void Validate()
    {
        if (double.IsNaN(ScaleFactor) || double.IsInfinity(ScaleFactor) || ScaleFactor <= 0.0 || ScaleFactor < MinScaleFactor || ScaleFactor > MaxScaleFactor)
        {
            throw new ArgumentOutOfRangeException(
                nameof(ScaleFactor),
                ScaleFactor,
                $"ScaleFactor must be a finite number between {MinScaleFactor} and {MaxScaleFactor}.");
        }

        ValidateMargin(MarginTopMm, nameof(MarginTopMm));
        ValidateMargin(MarginRightMm, nameof(MarginRightMm));
        ValidateMargin(MarginBottomMm, nameof(MarginBottomMm));
        ValidateMargin(MarginLeftMm, nameof(MarginLeftMm));
        ValidateMargin(MarginHeaderMm, nameof(MarginHeaderMm));
        ValidateMargin(MarginFooterMm, nameof(MarginFooterMm));

        if (RepeatHeaderRows < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(RepeatHeaderRows), RepeatHeaderRows, "RepeatHeaderRows must be >= 0.");
        }

        if (RepeatHeaderCols < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(RepeatHeaderCols), RepeatHeaderCols, "RepeatHeaderCols must be >= 0.");
        }

        (double pageWidthMm, double pageHeightMm) = ResolvePaperSizeMm();
        if (MarginLeftMm + MarginRightMm >= pageWidthMm)
        {
            throw new ArgumentOutOfRangeException(
                nameof(MarginLeftMm),
                $"Horizontal margins ({MarginLeftMm + MarginRightMm} mm) must be smaller than page width ({pageWidthMm} mm).");
        }

        if (MarginTopMm + MarginBottomMm >= pageHeightMm)
        {
            throw new ArgumentOutOfRangeException(
                nameof(MarginTopMm),
                $"Vertical margins ({MarginTopMm + MarginBottomMm} mm) must be smaller than page height ({pageHeightMm} mm).");
        }
    }

    internal (double BaseWidthMm, double BaseHeightMm) ResolveBasePaperSizeMm()
    {
        if (CustomBaseWidthMm is double cw && cw >= 25.0 &&
            CustomBaseHeightMm is double ch && ch >= 25.0)
        {
            return (cw, ch);
        }

        return PaperSize switch
        {
            RSpreadsheetPaperSize.Letter => (215.9, 279.4),
            RSpreadsheetPaperSize.A3 => (297.0, 420.0),
            RSpreadsheetPaperSize.Legal => (215.9, 355.6),
            _ => (210.0, 297.0),
        };
    }

    /// <summary>
    /// Resolves effective paper dimensions in millimeters accounting for <see cref="Orientation"/>.
    /// </summary>
    public (double WidthMm, double HeightMm) ResolvePaperSizeMm()
    {
        (double w, double h) = ResolveBasePaperSizeMm();
        return Orientation == RSpreadsheetPrintOrientation.Landscape ? (h, w) : (w, h);
    }

    private static void ValidateMargin(double marginMm, string paramName)
    {
        if (double.IsNaN(marginMm) || double.IsInfinity(marginMm) || marginMm < 0.0)
        {
            throw new ArgumentOutOfRangeException(paramName, marginMm, $"{paramName} must be a finite value >= 0.");
        }
    }
}

/// <summary>
/// Options for connecting <see cref="RSpreadsheetControl"/> to a local-first LAN/WebSocket collaboration room.
/// </summary>
public sealed class RSpreadsheetCollabOptions
{
    /// <summary>Gets or sets the WebSocket endpoint URL (e.g. <c>ws://192.168.1.10:8080/ws</c>).</summary>
    public string EndpointUrl { get; set; } = string.Empty;

    /// <summary>Gets or sets the collaboration room identifier.</summary>
    public string RoomId { get; set; } = string.Empty;

    /// <summary>Gets or sets the local user display name shown on remote peer cursors.</summary>
    public string DisplayName { get; set; } = Environment.UserName;

    /// <summary>Gets or sets the authentication mode. Default: <see cref="RSpreadsheetCollabAuthKind.None"/>.</summary>
    public RSpreadsheetCollabAuthKind AuthKind { get; set; } = RSpreadsheetCollabAuthKind.None;

    /// <summary>Gets or sets the optional PIN or bearer token when <see cref="AuthKind"/> is not <see cref="RSpreadsheetCollabAuthKind.None"/>.</summary>
    public string? AuthToken { get; set; }

    /// <summary>Gets or sets whether the client automatically reconnects with exponential backoff. Default: <c>true</c>.</summary>
    public bool AutoReconnect { get; set; } = true;

    /// <summary>Gets or sets the handshake timeout in milliseconds waiting for <c>SERVER_WELCOME</c>. Default: <c>10000</c>.</summary>
    public int HandshakeTimeoutMs { get; set; } = 10_000;

    /// <summary>
    /// Validates collaboration connection parameters.
    /// </summary>
    public void Validate()
    {
        if (string.IsNullOrWhiteSpace(EndpointUrl) ||
            !Uri.TryCreate(EndpointUrl, UriKind.Absolute, out Uri? uri) ||
            (!string.Equals(uri.Scheme, "ws", StringComparison.OrdinalIgnoreCase) &&
             !string.Equals(uri.Scheme, "wss", StringComparison.OrdinalIgnoreCase)))
        {
            throw new ArgumentException("EndpointUrl must be a valid absolute ws:// or wss:// URI.", nameof(EndpointUrl));
        }

        if (string.IsNullOrWhiteSpace(RoomId))
        {
            throw new ArgumentException("RoomId must not be empty.", nameof(RoomId));
        }

        if (string.IsNullOrWhiteSpace(DisplayName))
        {
            throw new ArgumentException("DisplayName must not be empty.", nameof(DisplayName));
        }

        if (AuthKind != RSpreadsheetCollabAuthKind.None && string.IsNullOrWhiteSpace(AuthToken))
        {
            throw new ArgumentException("AuthToken is required when AuthKind is not None.", nameof(AuthToken));
        }

        if (HandshakeTimeoutMs <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(HandshakeTimeoutMs), HandshakeTimeoutMs, "HandshakeTimeoutMs must be > 0.");
        }
    }
}

/// <summary>Zero-based cell coordinate (<see cref="Row"/>, <see cref="Col"/>).</summary>
public sealed record RSpreadsheetCellCoord(
    [property: JsonPropertyName("row")] int Row,
    [property: JsonPropertyName("col")] int Col);

/// <summary>Zero-based inclusive cell range.</summary>
public sealed record RSpreadsheetCellRange(
    [property: JsonPropertyName("startRow")] int StartRow,
    [property: JsonPropertyName("startCol")] int StartCol,
    [property: JsonPropertyName("endRow")] int EndRow,
    [property: JsonPropertyName("endCol")] int EndCol);

/// <summary>Metadata describing a worksheet tab.</summary>
public sealed record RSpreadsheetSheetInfo(
    [property: JsonPropertyName("id")] int Id,
    [property: JsonPropertyName("index")] int Index,
    [property: JsonPropertyName("name")] string Name,
    [property: JsonPropertyName("tabColor")] string? TabColor = null);

/// <summary>Stored cell formatting attributes.</summary>
public sealed class RSpreadsheetCellStyle
{
    /// <summary>Gets or sets the font family name.</summary>
    [JsonPropertyName("fontFamily")]
    public string? FontFamily { get; init; }

    /// <summary>Gets or sets the font size in points.</summary>
    [JsonPropertyName("fontSizePt")]
    public double? FontSizePt { get; init; }

    /// <summary>Gets or sets whether text is bold.</summary>
    [JsonPropertyName("bold")]
    public bool? Bold { get; init; }

    /// <summary>Gets or sets whether text is italic.</summary>
    [JsonPropertyName("italic")]
    public bool? Italic { get; init; }

    /// <summary>Gets or sets whether text is underlined.</summary>
    [JsonPropertyName("underline")]
    public bool? Underline { get; init; }

    /// <summary>Gets or sets whether text has strikethrough.</summary>
    [JsonPropertyName("strike")]
    public bool? Strike { get; init; }

    /// <summary>Gets or sets the foreground text color in CSS hex format.</summary>
    [JsonPropertyName("fgColor")]
    public string? FgColor { get; init; }

    /// <summary>Gets or sets the cell fill background color in CSS hex format.</summary>
    [JsonPropertyName("bgColor")]
    public string? BgColor { get; init; }

    /// <summary>Gets or sets horizontal alignment (<c>general</c>, <c>left</c>, <c>center</c>, <c>right</c>).</summary>
    [JsonPropertyName("hAlign")]
    public string? HAlign { get; init; }

    /// <summary>Gets or sets vertical alignment (<c>top</c>, <c>middle</c>, <c>bottom</c>).</summary>
    [JsonPropertyName("vAlign")]
    public string? VAlign { get; init; }

    /// <summary>Gets or sets whether text wrapping is enabled.</summary>
    [JsonPropertyName("wrap")]
    public bool? Wrap { get; init; }

    /// <summary>Gets or sets the indent level.</summary>
    [JsonPropertyName("indent")]
    public int? Indent { get; init; }

    /// <summary>Gets or sets the number format category.</summary>
    [JsonPropertyName("numberFormat")]
    public string? NumberFormat { get; init; }

    /// <summary>Gets or sets whether the cell renders as a checkbox.</summary>
    [JsonPropertyName("checkbox")]
    public bool? Checkbox { get; init; }
}

/// <summary>Strongly-typed snapshot of a single worksheet cell matching <c>CellSnapshot</c> in <c>@rspreadsheet/core</c>.</summary>
public sealed class RSpreadsheetCellSnapshot
{
    /// <summary>Gets the zero-based row index.</summary>
    [JsonPropertyName("row")]
    public int Row { get; init; }

    /// <summary>Gets the zero-based column index.</summary>
    [JsonPropertyName("col")]
    public int Col { get; init; }

    /// <summary>Gets the raw user input string.</summary>
    [JsonPropertyName("rawInput")]
    public string RawInput { get; init; } = string.Empty;

    /// <summary>Gets the editable text shown in the formula bar / cell editor.</summary>
    [JsonPropertyName("editText")]
    public string EditText { get; init; } = string.Empty;

    /// <summary>Gets the formatted display text rendered on the grid.</summary>
    [JsonPropertyName("displayText")]
    public string DisplayText { get; init; } = string.Empty;

    /// <summary>Gets the formula text if the cell contains a formula.</summary>
    [JsonPropertyName("formula")]
    public string? Formula { get; init; }

    /// <summary>Gets the evaluated value kind (<c>empty</c>, <c>number</c>, <c>text</c>, <c>boolean</c>, <c>error</c>).</summary>
    [JsonPropertyName("valueKind")]
    public string ValueKind { get; init; } = "empty";

    /// <summary>Gets the raw evaluated JSON scalar value (string, number, boolean, or null).</summary>
    [JsonPropertyName("rawValue")]
    public object? RawValue { get; init; }

    /// <summary>Gets the optional cell comment/note.</summary>
    [JsonPropertyName("comment")]
    public string? Comment { get; init; }

    /// <summary>Gets the cell style metadata.</summary>
    [JsonPropertyName("style")]
    public RSpreadsheetCellStyle? Style { get; init; }
}

/// <summary>Event arguments raised when the embedded <c>&lt;r-spreadsheet&gt;</c> runtime is ready.</summary>
public sealed class RSpreadsheetReadyEventArgs : EventArgs
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetReadyEventArgs"/>.</summary>
    public RSpreadsheetReadyEventArgs(string backendKind, bool hasWasm, int activeSheetIndex, IReadOnlyList<RSpreadsheetSheetInfo> sheets)
    {
        BackendKind = backendKind;
        HasWasm = hasWasm;
        ActiveSheetIndex = activeSheetIndex;
        Sheets = sheets;
    }

    /// <summary>Gets the active backend kind (<c>wasm</c>, <c>remote-host</c>, or <c>standalone-light</c>).</summary>
    public string BackendKind { get; }

    /// <summary>Gets a value indicating whether the WASM engine was detected and attached.</summary>
    public bool HasWasm { get; }

    /// <summary>Gets the initial active sheet index.</summary>
    public int ActiveSheetIndex { get; }

    /// <summary>Gets the initial worksheet list.</summary>
    public IReadOnlyList<RSpreadsheetSheetInfo> Sheets { get; }
}

/// <summary>Event arguments raised when cells or workbook contents change (<c>rs-cell-change</c>).</summary>
public sealed class RSpreadsheetCellChangedEventArgs : EventArgs
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetCellChangedEventArgs"/>.</summary>
    public RSpreadsheetCellChangedEventArgs(
        string kind,
        int sheetIndex,
        int? row,
        int? col,
        RSpreadsheetCellRange? range,
        string? input,
        RSpreadsheetCellSnapshot? snapshot)
    {
        Kind = kind;
        SheetIndex = sheetIndex;
        Row = row;
        Col = col;
        Range = range;
        Input = input;
        Snapshot = snapshot;
    }

    /// <summary>Gets the change kind (<c>cell-input</c>, <c>batch-tsv</c>, <c>paste</c>, <c>fill</c>, <c>clear</c>, <c>style</c>, <c>comment</c>, <c>replace</c>, <c>structure</c>, <c>size</c>, <c>sort</c>, <c>filter</c>, <c>sheet</c>, <c>undo</c>, <c>redo</c>, <c>remote-delta</c>, <c>load</c>).</summary>
    public string Kind { get; }

    /// <summary>Gets the zero-based sheet index where the change occurred.</summary>
    public int SheetIndex { get; }

    /// <summary>Gets the optional zero-based row index.</summary>
    public int? Row { get; }

    /// <summary>Gets the optional zero-based column index.</summary>
    public int? Col { get; }

    /// <summary>Gets the optional affected cell range.</summary>
    public RSpreadsheetCellRange? Range { get; }

    /// <summary>Gets the optional raw input string.</summary>
    public string? Input { get; }

    /// <summary>Gets the optional updated cell snapshot.</summary>
    public RSpreadsheetCellSnapshot? Snapshot { get; }
}

/// <summary>Event arguments raised when the user follows a link to a web page, mail address or file (<c>rs-hyperlink-open</c>).</summary>
public sealed class RSpreadsheetHyperlinkOpeningEventArgs : CancelEventArgs
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetHyperlinkOpeningEventArgs"/>.</summary>
    public RSpreadsheetHyperlinkOpeningEventArgs(string target, string? location, int sheetIndex, int row, int col)
    {
        Target = target;
        Location = location;
        SheetIndex = sheetIndex;
        Row = row;
        Col = col;
    }

    /// <summary>Gets the web address, mail address or file of the link.</summary>
    public string Target { get; }

    /// <summary>Gets the optional place inside <see cref="Target"/>.</summary>
    public string? Location { get; }

    /// <summary>Gets the zero-based index of the sheet that holds the link.</summary>
    public int SheetIndex { get; }

    /// <summary>Gets the zero-based row of the linked cell.</summary>
    public int Row { get; }

    /// <summary>Gets the zero-based column of the linked cell.</summary>
    public int Col { get; }
}

/// <summary>
/// Summary of unsupported <c>.xlsx</c> worksheet features detected when the workbook was opened
/// that would be dropped or converted to values when saving back to <c>.xlsx</c>.
/// </summary>
public sealed class RSpreadsheetUnsupportedContentReport
{
    /// <summary>Shared empty report representing a clean workbook with no unsupported features.</summary>
    public static RSpreadsheetUnsupportedContentReport Empty { get; } = new();

    /// <summary>Gets a value indicating whether at least one unsupported feature will be lost on save.</summary>
    [JsonPropertyName("hasUnsupported")]
    public bool HasUnsupported { get; init; }

    /// <summary>Gets legacy worksheet names with <c>&lt;sheetProtection&gt;</c> (retained for schema compatibility; preserved on save and empty in current versions).</summary>
    [JsonPropertyName("protectedSheets")]
    public IReadOnlyList<string> ProtectedSheets { get; init; } = Array.Empty<string>();

    /// <summary>Gets legacy count of external workbook formulas (retained for schema compatibility; preserved on save and 0 in current versions).</summary>
    [JsonPropertyName("externalFormulaCount")]
    public int ExternalFormulaCount { get; init; }

    /// <summary>Gets legacy worksheet names with external workbook formulas (retained for schema compatibility; preserved on save and empty in current versions).</summary>
    [JsonPropertyName("externalFormulaSheets")]
    public IReadOnlyList<string> ExternalFormulaSheets { get; init; } = Array.Empty<string>();

    /// <summary>Gets the number of form/ActiveX <c>&lt;controls&gt;</c> that will be removed.</summary>
    [JsonPropertyName("controlCount")]
    public int ControlCount { get; init; }

    /// <summary>Gets the worksheet names containing form/ActiveX controls.</summary>
    [JsonPropertyName("controlSheets")]
    public IReadOnlyList<string> ControlSheets { get; init; } = Array.Empty<string>();

    /// <summary>Gets the number of embedded <c>&lt;oleObjects&gt;</c> that will be removed.</summary>
    [JsonPropertyName("oleObjectCount")]
    public int OleObjectCount { get; init; }

    /// <summary>Gets the worksheet names containing embedded OLE objects.</summary>
    [JsonPropertyName("oleObjectSheets")]
    public IReadOnlyList<string> OleObjectSheets { get; init; } = Array.Empty<string>();

    /// <summary>Gets the number of unparseable formulas whose references could not be shifted after structural edits.</summary>
    [JsonPropertyName("unshiftedFormulaCount")]
    public int UnshiftedFormulaCount { get; init; }

    /// <summary>Gets the worksheet names containing unshifted unparseable formulas.</summary>
    [JsonPropertyName("unshiftedFormulaSheets")]
    public IReadOnlyList<string> UnshiftedFormulaSheets { get; init; } = Array.Empty<string>();
}

/// <summary>
/// Event arguments raised before saving an <c>.xlsx</c> workbook that contains unsupported features
/// (<c>rs-save-warning</c>). Set <see cref="CancelEventArgs.Cancel"/> to abort saving or set
/// <see cref="SaveAsRequested"/> to route the save to a new file path instead of overwriting.
/// </summary>
public sealed class RSpreadsheetSaveWarningEventArgs : CancelEventArgs
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetSaveWarningEventArgs"/>.</summary>
    public RSpreadsheetSaveWarningEventArgs(
        RSpreadsheetUnsupportedContentReport report,
        string format = "xlsx")
    {
        Report = report ?? RSpreadsheetUnsupportedContentReport.Empty;
        Format = string.IsNullOrWhiteSpace(format) ? "xlsx" : format;
    }

    /// <summary>Gets the structured report of features that will be dropped or converted on save.</summary>
    public RSpreadsheetUnsupportedContentReport Report { get; }

    /// <summary>Gets the target save format (currently <c>"xlsx"</c>).</summary>
    public string Format { get; }

    /// <summary>Gets or sets a value indicating whether the host should prompt for Save As instead of overwriting.</summary>
    public bool SaveAsRequested { get; set; }
}

/// <summary>
/// Structured result returned by <see cref="RSpreadsheetControl.ExportXlsxAsync"/>, preserving
/// whether a <see cref="RSpreadsheetControl.SaveWarning"/> subscriber requested Save As instead of overwriting.
/// </summary>
public sealed class RSpreadsheetXlsxExportResult
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetXlsxExportResult"/>.</summary>
    public RSpreadsheetXlsxExportResult(
        byte[] bytes,
        bool saveAsRequested,
        RSpreadsheetUnsupportedContentReport? unsupportedContent = null)
    {
        Bytes = bytes ?? Array.Empty<byte>();
        SaveAsRequested = saveAsRequested;
        UnsupportedContent = unsupportedContent ?? RSpreadsheetUnsupportedContentReport.Empty;
    }

    /// <summary>Gets the exported binary <c>.xlsx</c> bytes.</summary>
    public byte[] Bytes { get; }

    /// <summary>Gets a value indicating whether the <see cref="RSpreadsheetControl.SaveWarning"/> handler requested Save As instead of overwriting the original file.</summary>
    public bool SaveAsRequested { get; }

    /// <summary>Gets the unsupported-content report evaluated before exporting.</summary>
    public RSpreadsheetUnsupportedContentReport UnsupportedContent { get; }
}

/// <summary>
/// Event arguments raised when the user triggers toolbar Export XLSX or Export CSV (<c>rs-export</c>).
/// Set <see cref="HandledEventArgs.Handled"/> to <see langword="true"/> after saving the bytes yourself;
/// otherwise the control prompts with a standard WinForms <see cref="SaveFileDialog"/>.
/// </summary>
public sealed class RSpreadsheetExportRequestedEventArgs : HandledEventArgs
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetExportRequestedEventArgs"/>.</summary>
    public RSpreadsheetExportRequestedEventArgs(
        string format,
        byte[] bytes,
        bool saveAs = false,
        RSpreadsheetUnsupportedContentReport? unsupportedContent = null,
        string? suggestedFileName = null)
    {
        Format = string.Equals(format, "csv", StringComparison.OrdinalIgnoreCase) ? "csv" : "xlsx";
        Bytes = bytes ?? Array.Empty<byte>();
        SaveAs = saveAs;
        UnsupportedContent = unsupportedContent ?? RSpreadsheetUnsupportedContentReport.Empty;
        SuggestedFileName = !string.IsNullOrWhiteSpace(suggestedFileName)
            ? suggestedFileName
            : Format == "csv"
                ? "workbook.csv"
                : "workbook.xlsx";
    }

    /// <summary>Gets the export format (<c>"xlsx"</c> or <c>"csv"</c>).</summary>
    public string Format { get; }

    /// <summary>Gets the exported file bytes.</summary>
    public byte[] Bytes { get; }

    /// <summary>Gets a value indicating whether the user chose Save As after an overwrite warning.</summary>
    public bool SaveAs { get; }

    /// <summary>Gets the unsupported-content report associated with an <c>.xlsx</c> export.</summary>
    public RSpreadsheetUnsupportedContentReport UnsupportedContent { get; }

    /// <summary>Gets the suggested default file name for saving.</summary>
    public string SuggestedFileName { get; }
}

/// <summary>Event arguments raised when the active cell or selection range changes (<c>rs-selection-change</c>).</summary>
public sealed class RSpreadsheetSelectionChangedEventArgs : EventArgs
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetSelectionChangedEventArgs"/>.</summary>
    public RSpreadsheetSelectionChangedEventArgs(
        RSpreadsheetCellCoord? activeCell,
        RSpreadsheetCellRange? primaryRange,
        IReadOnlyList<RSpreadsheetCellRange> extraRanges,
        string addressLabel,
        int sheetIndex,
        string sheetName)
    {
        ActiveCell = activeCell;
        PrimaryRange = primaryRange;
        ExtraRanges = extraRanges;
        AddressLabel = addressLabel;
        SheetIndex = sheetIndex;
        SheetName = sheetName;
    }

    /// <summary>Gets the active cell coordinate.</summary>
    public RSpreadsheetCellCoord? ActiveCell { get; }

    /// <summary>Gets the primary selected range.</summary>
    public RSpreadsheetCellRange? PrimaryRange { get; }

    /// <summary>Gets any additional multi-selection ranges.</summary>
    public IReadOnlyList<RSpreadsheetCellRange> ExtraRanges { get; }

    /// <summary>Gets the formatted A1-style address label (e.g. <c>A1:C5</c>).</summary>
    public string AddressLabel { get; }

    /// <summary>Gets the active zero-based sheet index.</summary>
    public int SheetIndex { get; }

    /// <summary>Gets the active sheet name.</summary>
    public string SheetName { get; }
}

/// <summary>Event arguments raised when sheets are switched, added, renamed, deleted, or loaded (<c>rs-sheet-change</c>).</summary>
public sealed class RSpreadsheetSheetChangedEventArgs : EventArgs
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetSheetChangedEventArgs"/>.</summary>
    public RSpreadsheetSheetChangedEventArgs(string kind, int activeSheetIndex, IReadOnlyList<RSpreadsheetSheetInfo> sheets)
    {
        Kind = kind;
        ActiveSheetIndex = activeSheetIndex;
        Sheets = sheets;
    }

    /// <summary>Gets the sheet change kind (<c>switch</c>, <c>add</c>, <c>rename</c>, <c>delete</c>, <c>load</c>).</summary>
    public string Kind { get; }

    /// <summary>Gets the active sheet index after the change.</summary>
    public int ActiveSheetIndex { get; }

    /// <summary>Gets the updated list of worksheet tabs.</summary>
    public IReadOnlyList<RSpreadsheetSheetInfo> Sheets { get; }
}

/// <summary>Event arguments raised when the LAN/WebSocket collaboration connection state or peer count changes.</summary>
public sealed class RSpreadsheetCollabStateChangedEventArgs : EventArgs
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetCollabStateChangedEventArgs"/>.</summary>
    public RSpreadsheetCollabStateChangedEventArgs(RSpreadsheetCollabState state, int peerCount, string? errorMessage = null)
    {
        State = state;
        PeerCount = peerCount;
        ErrorMessage = errorMessage;
    }

    /// <summary>Gets the current collaboration state.</summary>
    public RSpreadsheetCollabState State { get; }

    /// <summary>Gets the number of active remote peers in the room.</summary>
    public int PeerCount { get; }

    /// <summary>Gets an optional error message associated with the state transition.</summary>
    public string? ErrorMessage { get; }
}

/// <summary>Event arguments raised when a data, plugin, collaboration, bridge, or WebView2 error occurs (<c>rs-error</c>).</summary>
public sealed class RSpreadsheetErrorEventArgs : EventArgs
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetErrorEventArgs"/>.</summary>
    public RSpreadsheetErrorEventArgs(
        string source,
        string? code,
        string message,
        bool retryable = false,
        Exception? exception = null,
        int rejectedCount = 0,
        bool localChangeUnsynced = false)
    {
        Source = source;
        Code = code;
        Message = message;
        Retryable = retryable;
        Exception = exception;
        RejectedCount = rejectedCount;
        LocalChangeUnsynced = localChangeUnsynced;
    }

    /// <summary>Gets the subsystem source (<c>data</c>, <c>plugin</c>, <c>collab</c>, <c>element</c>, <c>bridge</c>, <c>webview2</c>).</summary>
    public string Source { get; }

    /// <summary>Gets the optional structured error code.</summary>
    public string? Code { get; }

    /// <summary>Gets the human-readable error message.</summary>
    public string Message { get; }

    /// <summary>Gets a value indicating whether retrying the operation may succeed.</summary>
    public bool Retryable { get; }

    /// <summary>Gets the optional managed exception that caused the error.</summary>
    public Exception? Exception { get; }

    /// <summary>Gets the count of quarantined local collaboration edits that were not synced to the server.</summary>
    public int RejectedCount { get; }

    /// <summary>Gets a value indicating whether local workbook edits remain unsynced after server rejection.</summary>
    public bool LocalChangeUnsynced { get; }
}

/// <summary>
/// Exception thrown when a JSON-RPC or shared-buffer call to the embedded <c>&lt;r-spreadsheet&gt;</c> host returns an error.
/// </summary>
public sealed class RSpreadsheetBridgeException : Exception
{
    /// <summary>Initializes a new instance of <see cref="RSpreadsheetBridgeException"/>.</summary>
    public RSpreadsheetBridgeException(
        string message,
        string? errorCode = null,
        string? sourceArea = null,
        bool retryable = false,
        Exception? innerException = null)
        : base(message, innerException)
    {
        ErrorCode = errorCode;
        SourceArea = sourceArea;
        Retryable = retryable;
    }

    /// <summary>Gets the structured remote or protocol error code.</summary>
    public string? ErrorCode { get; }

    /// <summary>Gets the subsystem that reported the error.</summary>
    public string? SourceArea { get; }

    /// <summary>Gets a value indicating whether the failed operation is retryable.</summary>
    public bool Retryable { get; }
}
