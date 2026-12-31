using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Microsoft.Win32;

namespace RSpreadsheet.WinForms;

/// <summary>
/// Internal runtime seam allowing <see cref="RSpreadsheetControl"/> initialization, RPC messaging,
/// shared buffer transfer, and printing lifecycle to be verified deterministically in headless tests.
/// </summary>
internal interface IWebView2BridgeRuntime
{
    event Action<string>? WebMessageReceived;
    event Action<string, string>? NavigationFailed;
    event Action<string, string>? ProcessFailed;

    Task InitializeAsync(RSpreadsheetAssetManifest manifest, CancellationToken cancellationToken);
    ISharedBufferHost CreateSharedBufferHost(IUiThreadInvoker uiInvoker);
    void Navigate(string entryUrl);
    void PostWebMessageAsJson(string json);
    Task<bool> PrintToPdfAsync(string fullPdfPath, RSpreadsheetPrintOptions options, CancellationToken cancellationToken);
    void ShowPrintUI();
    void DetachEvents();
}

/// <summary>
/// WinForms <see cref="UserControl"/> hosting the <c>&lt;r-spreadsheet&gt;</c> Canvas spreadsheet engine
/// via a shared <see cref="CoreWebView2Environment"/>, virtual host asset mapping (<c>rspreadsheet.local</c>),
/// zero-copy <see cref="CoreWebView2SharedBuffer"/> file transfer, vector Light-paper PDF export,
/// and optional LAN collaboration.
/// </summary>
public class RSpreadsheetControl : UserControl
{
    private const double MillimetersPerInch = 25.4;
    private static readonly Color LightBackColor = Color.FromArgb(0xFA, 0xF8, 0xF5);
    private static readonly Color DarkBackColor = Color.FromArgb(0x22, 0x1F, 0x1C);

    private readonly WebView2 _webView;
    private readonly SemaphoreSlim _initLock = new(1, 1);
    private readonly SemaphoreSlim _collabLock = new(1, 1);
    private readonly SemaphoreSlim _printLock = new(1, 1);
    private readonly ControlUiThreadInvoker _uiInvoker;
    private readonly IWebView2BridgeRuntime _runtime;

    private int _uiThreadId;
    private SynchronizationContext? _uiSyncContext;

    private RSpreadsheetRpcChannel? _rpcChannel;
    private SharedBufferTransfer? _sharedBufferTransfer;
    private TaskCompletionSource<RSpreadsheetReadyEventArgs>? _readyTcs;
    private RSpreadsheetReadyEventArgs? _readyInfo;

    private RSpreadsheetTheme _theme = RSpreadsheetTheme.Light;
    private RSpreadsheetDisplayMode _displayMode = RSpreadsheetDisplayMode.Sheet;
    private string _culture = "vi-VN";
    private bool _readOnly;
    private bool _showFormulaBar = true;
    private bool _showToolbar = true;
    private bool _showSheetTabs = true;
    private bool _showStatusBar = true;
    private bool _compactToolbar;
    private bool _isShareLan;
    private int _activeSheetIndex;
    private bool _activeSheetIndexExplicitlySet;
    private string? _assetDirectory;
    private string? _loadedFilePath;
    private TimeSpan _bridgeTimeout = RSpreadsheetBridgeProtocol.DefaultRequestTimeout;
    private long _workbookByteLength;
    private int _maxTransferBytes = RSpreadsheetBridgeProtocol.DefaultMaxBufferBytes;

    private bool _initialized;
    private bool _disposed;
    private bool _systemEventsSubscribed;

    /// <summary>
    /// Initializes a new instance of <see cref="RSpreadsheetControl"/>.
    /// Properties may be configured before calling <see cref="EnsureInitializedAsync"/>.
    /// </summary>
    public RSpreadsheetControl()
        : this(runtime: null)
    {
    }

    internal RSpreadsheetControl(IWebView2BridgeRuntime? runtime)
    {
        _uiThreadId = Environment.CurrentManagedThreadId;
        _uiSyncContext = SynchronizationContext.Current;
        _uiInvoker = new ControlUiThreadInvoker(this);

        SuspendLayout();
        Name = nameof(RSpreadsheetControl);
        Size = new Size(960, 600);
        BackColor = LightBackColor;

        _webView = new WebView2
        {
            Dock = DockStyle.Fill,
            DefaultBackgroundColor = LightBackColor,
        };
        Controls.Add(_webView);
        ResumeLayout(performLayout: false);

        _runtime = runtime ?? new LiveWebView2BridgeRuntime(_webView);

        try
        {
            SystemEvents.UserPreferenceChanged += OnSystemUserPreferenceChanged;
            _systemEventsSubscribed = true;
        }
        catch (Exception ex)
        {
            Debug.WriteLine($"[RSpreadsheetControl] SystemEvents subscription unavailable: {ex.Message}");
        }
    }

    /// <inheritdoc />
    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        _uiThreadId = Environment.CurrentManagedThreadId;
        if (SynchronizationContext.Current is not null)
        {
            _uiSyncContext = SynchronizationContext.Current;
        }
    }

    #region Public Properties

    /// <summary>Gets a value indicating whether WebView2 and <c>&lt;r-spreadsheet&gt;</c> have finished initializing.</summary>
    [Browsable(false)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public bool IsInitialized => _initialized && !_disposed;

    /// <summary>Gets or sets the spreadsheet UI color theme. Default: <see cref="RSpreadsheetTheme.Light"/>.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(RSpreadsheetTheme.Light)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public RSpreadsheetTheme Theme
    {
        get => _theme;
        set
        {
            if (_theme == value) return;
            _theme = value;
            UpdateControlBackground(value);
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets the display mode (<see cref="RSpreadsheetDisplayMode.Sheet"/>, <see cref="RSpreadsheetDisplayMode.Table"/>, or <see cref="RSpreadsheetDisplayMode.Viewer"/>).</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(RSpreadsheetDisplayMode.Sheet)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public RSpreadsheetDisplayMode DisplayMode
    {
        get => _displayMode;
        set
        {
            if (_displayMode == value) return;
            _displayMode = value;
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets the BCP-47 UI and number formatting culture (e.g. <c>"vi-VN"</c>, <c>"en-US"</c>, <c>"zh-CN"</c>). Default: <c>"vi-VN"</c>.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue("vi-VN")]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public string Culture
    {
        get => _culture;
        set
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                throw new ArgumentException("Culture must not be null or whitespace.", nameof(value));
            }

            string trimmed = value.Trim();
            if (string.Equals(_culture, trimmed, StringComparison.Ordinal)) return;
            _culture = trimmed;
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets whether interactive editing is disabled while preserving selection and copy.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(false)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public bool ReadOnly
    {
        get => _readOnly;
        set
        {
            if (_readOnly == value) return;
            _readOnly = value;
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets whether the formula bar is visible. Default: <c>true</c>.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(true)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public bool ShowFormulaBar
    {
        get => _showFormulaBar;
        set
        {
            if (_showFormulaBar == value) return;
            _showFormulaBar = value;
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets whether the formatting toolbar is visible. Default: <c>true</c>.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(true)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public bool ShowToolbar
    {
        get => _showToolbar;
        set
        {
            if (_showToolbar == value) return;
            _showToolbar = value;
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets whether the compact single-row toolbar layout is enabled. Default: <c>false</c>.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(false)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public bool CompactToolbar
    {
        get => _compactToolbar;
        set
        {
            if (_compactToolbar == value) return;
            _compactToolbar = value;
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets whether the LAN Share button and its File menu entry are visible. Default: <c>false</c>.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(false)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public bool IsShareLan
    {
        get => _isShareLan;
        set
        {
            if (_isShareLan == value) return;
            _isShareLan = value;
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets whether the bottom worksheet tab strip is visible. Default: <c>true</c>.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(true)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public bool ShowSheetTabs
    {
        get => _showSheetTabs;
        set
        {
            if (_showSheetTabs == value) return;
            _showSheetTabs = value;
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets whether the bottom status/aggregate bar is visible. Default: <c>true</c>.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(true)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public bool ShowStatusBar
    {
        get => _showStatusBar;
        set
        {
            if (_showStatusBar == value) return;
            _showStatusBar = value;
            PushConfigIfInitialized();
        }
    }

    /// <summary>Gets or sets the zero-based active worksheet index.</summary>
    [Category("RSpreadsheet")]
    [DefaultValue(0)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
    public int ActiveSheetIndex
    {
        get => _activeSheetIndex;
        set
        {
            if (value < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(value), value, "ActiveSheetIndex must be >= 0.");
            }

            _activeSheetIndexExplicitlySet = true;
            if (_activeSheetIndex == value) return;
            _activeSheetIndex = value;
            if (_initialized && _rpcChannel is not null && !_disposed)
            {
                _ = SendFireAndForgetConfigAsync(
                    "setActiveSheet",
                    new { sheetIndex = value });
            }
        }
    }

    /// <summary>
    /// Gets or sets an optional override path to the <c>wwwroot</c> directory mapped to <c>rspreadsheet.local</c>.
    /// Must be set before <see cref="EnsureInitializedAsync"/> if used.
    /// </summary>
    [Browsable(false)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public string? AssetDirectory
    {
        get => _assetDirectory;
        set
        {
            if (_initialized)
            {
                throw new InvalidOperationException("AssetDirectory cannot be changed after initialization.");
            }

            _assetDirectory = string.IsNullOrWhiteSpace(value) ? null : value.Trim();
        }
    }

    /// <summary>
    /// Gets or sets the per-request JSON-RPC timeout. Default: 30 seconds. Loading and exporting a workbook
    /// get one more second for every MiB of the file.
    /// </summary>
    [Browsable(false)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public TimeSpan BridgeTimeout
    {
        get => _bridgeTimeout;
        set
        {
            if (value <= TimeSpan.Zero)
            {
                throw new ArgumentOutOfRangeException(nameof(value), value, "BridgeTimeout must be > 0.");
            }

            _bridgeTimeout = value;
        }
    }

    /// <summary>Gets or sets the maximum binary payload size in bytes (anti-OOM guard). Default: 512 MiB.</summary>
    [Browsable(false)]
    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    public int MaxTransferBytes
    {
        get => _maxTransferBytes;
        set
        {
            if (value <= 0)
            {
                throw new ArgumentOutOfRangeException(nameof(value), value, "MaxTransferBytes must be > 0.");
            }

            if (_maxTransferBytes == value) return;
            _maxTransferBytes = value;
            PushConfigIfInitialized();
        }
    }

    #endregion

    #region Public Events

    /// <summary>Raised on the UI thread when <c>&lt;r-spreadsheet&gt;</c> has mounted and completed its initial handshake.</summary>
    public event EventHandler<RSpreadsheetReadyEventArgs>? Ready;

    /// <summary>Raised on the UI thread when cell contents, styles, or workbook data change.</summary>
    public event EventHandler<RSpreadsheetCellChangedEventArgs>? CellChanged;

    /// <summary>
    /// Raised on the UI thread before a link is opened. Set <see cref="System.ComponentModel.CancelEventArgs.Cancel"/>
    /// to open it yourself; otherwise web and mail addresses open in the default program. Links to files are never
    /// opened by the control.
    /// </summary>
    public event EventHandler<RSpreadsheetHyperlinkOpeningEventArgs>? HyperlinkOpening;

    /// <summary>
    /// Raised on the UI thread before saving/exporting an <c>.xlsx</c> workbook that contains unsupported
    /// features (<c>&lt;controls&gt;</c>, <c>&lt;oleObjects&gt;</c>, or unshifted formulas).
    /// </summary>
    public event EventHandler<RSpreadsheetSaveWarningEventArgs>? SaveWarning;

    /// <summary>
    /// Raised on the UI thread when the user triggers toolbar Export XLSX or Export CSV (<c>rs-export</c>).
    /// Set <see cref="HandledEventArgs.Handled"/> to <see langword="true"/> to handle saving manually;
    /// otherwise a WinForms <see cref="SaveFileDialog"/> is displayed.
    /// </summary>
    public event EventHandler<RSpreadsheetExportRequestedEventArgs>? ExportRequested;

    /// <summary>Raised on the UI thread when the active cell or selected range changes.</summary>
    public event EventHandler<RSpreadsheetSelectionChangedEventArgs>? SelectionChanged;

    /// <summary>Raised on the UI thread when sheets are switched, added, renamed, deleted, or loaded.</summary>
    public event EventHandler<RSpreadsheetSheetChangedEventArgs>? SheetChanged;

    /// <summary>Raised on the UI thread when the collaboration connection state or active peer count changes.</summary>
    public event EventHandler<RSpreadsheetCollabStateChangedEventArgs>? CollabStateChanged;

    /// <summary>Raised on the UI thread when an error occurs in data loading, plugins, collaboration, or WebView2.</summary>
    public event EventHandler<RSpreadsheetErrorEventArgs>? ErrorOccurred;

    #endregion

    #region Initialization & Core Async API

    /// <summary>
    /// Ensures the shared WebView2 environment, virtual host mapping, and <c>&lt;r-spreadsheet&gt;</c> bridge
    /// are initialized and ready to accept commands. Safe to call multiple times and retry after transient failure.
    /// </summary>
    public async Task EnsureInitializedAsync(CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();

        if (_initialized)
        {
            return;
        }

        await _initLock.WaitAsync(cancellationToken);
        try
        {
            ThrowIfDisposed();
            if (_initialized)
            {
                return;
            }

            // Capture current UI context if running on the owning STA thread
            if (IsCurrentThreadUiThread() && SynchronizationContext.Current is not null)
            {
                _uiSyncContext = SynchronizationContext.Current;
            }

            string assetDir = RSpreadsheetAssetResolver.ResolveAssetDirectory(_assetDirectory);
            RSpreadsheetAssetManifest manifest = RSpreadsheetAssetResolver.ValidateAssetDirectory(assetDir);
            if (!manifest.IsValid)
            {
                throw new FileNotFoundException(
                    $"RSpreadsheet web assets are incomplete under '{manifest.RootDirectory}'. Missing: {string.Join(", ", manifest.MissingRequiredFiles)}.");
            }

            // Clean up any leftover channel/handlers from a previously failed attempt before re-attaching
            CleanupBridgeResources();

            try
            {
                await InvokeOnUiThreadAsync(async () =>
                {
                    ThrowIfDisposed();
                    await _runtime.InitializeAsync(manifest, cancellationToken);
                });
                ThrowIfDisposed();

                _rpcChannel = new RSpreadsheetRpcChannel(
                    postJsonMessage: PostJsonToWebView,
                    onEventReceived: HandleBridgeEvent,
                    onProtocolError: err => RaiseOnUiThread(() => ErrorOccurred?.Invoke(this, err)),
                    defaultTimeout: _bridgeTimeout);

                ISharedBufferHost sharedHost = InvokeOnUiThread(() => _runtime.CreateSharedBufferHost(_uiInvoker));
                _sharedBufferTransfer = new SharedBufferTransfer(
                    sharedHost,
                    _rpcChannel,
                    () => _maxTransferBytes,
                    _uiInvoker);

                _readyTcs = new TaskCompletionSource<RSpreadsheetReadyEventArgs>(TaskCreationOptions.RunContinuationsAsynchronously);

                InvokeOnUiThread(() =>
                {
                    _runtime.WebMessageReceived += OnRuntimeWebMessageReceived;
                    _runtime.NavigationFailed += OnRuntimeNavigationFailed;
                    _runtime.ProcessFailed += OnRuntimeProcessFailed;
                    _runtime.Navigate(manifest.EntryUrl);
                });

                using var timeoutCts = new CancellationTokenSource(_bridgeTimeout);
                using var linkedCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, timeoutCts.Token);

                RSpreadsheetReadyEventArgs readyArgs;
                try
                {
                    readyArgs = await _readyTcs.Task.WaitAsync(linkedCts.Token);
                }
                catch (OperationCanceledException) when (timeoutCts.IsCancellationRequested && !cancellationToken.IsCancellationRequested)
                {
                    throw new TimeoutException(
                        $"Timed out waiting for <r-spreadsheet> bridge startup from '{manifest.EntryUrl}' after {_bridgeTimeout.TotalSeconds:F1}s.");
                }

                // Apply initial properties (including pre-init ActiveSheetIndex if explicitly set) BEFORE marking _initialized = true.
                JsonElement? appliedConfig = await ApplyCurrentConfigAsync(
                    includeActiveSheetIndex: _activeSheetIndexExplicitlySet,
                    cancellationToken);
                SyncActiveSheetIndexFromResult(appliedConfig);

                _readyInfo = readyArgs;
                _initialized = true;
                RaiseOnUiThread(() => Ready?.Invoke(this, readyArgs));
            }
            catch
            {
                _initialized = false;
                CleanupBridgeResources();
                throw;
            }
        }
        finally
        {
            SafeRelease(_initLock);
        }
    }

    /// <summary>
    /// Reads a local <c>.csv</c>, <c>.xls</c>, or <c>.xlsx</c> file and loads it into the spreadsheet
    /// via zero-copy <see cref="CoreWebView2SharedBuffer"/> (format detected by magic bytes).
    /// </summary>
    public async Task LoadFileAsync(string path, CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();

        if (string.IsNullOrWhiteSpace(path))
        {
            throw new ArgumentException("File path must not be empty.", nameof(path));
        }

        string fullPath = Path.GetFullPath(path);
        var info = new FileInfo(fullPath);
        if (!info.Exists)
        {
            throw new FileNotFoundException($"Spreadsheet file not found: '{fullPath}'.", fullPath);
        }

        RSpreadsheetBridgeProtocol.ValidateBufferSize(info.Length, _maxTransferBytes);
        byte[] bytes = await File.ReadAllBytesAsync(fullPath, cancellationToken);
        await LoadBytesAsync(bytes, info.Name, cancellationToken);
        _loadedFilePath = fullPath;
    }

    /// <summary>
    /// Loads raw spreadsheet bytes (<c>.csv</c>, <c>.xls</c>, or <c>.xlsx</c>) into the spreadsheet.
    /// Uses <see cref="CoreWebView2SharedBuffer"/> for non-empty payloads to avoid Base64 memory duplication,
    /// with deterministic <c>Close()</c>/<c>Dispose()</c> cleanup on ACK, timeout, or error.
    /// </summary>
    public Task LoadBytesAsync(
        ReadOnlyMemory<byte> bytes,
        string fileName = "workbook.xlsx",
        CancellationToken cancellationToken = default) =>
        LoadBytesAsync(bytes, fileName, recalculate: false, cancellationToken);

    /// <summary>
    /// Imports raw bytes, calculating every formula again instead of using the results stored in the
    /// file when <paramref name="recalculate"/> is <see langword="true"/>.
    /// </summary>
    public async Task LoadBytesAsync(
        ReadOnlyMemory<byte> bytes,
        string fileName,
        bool recalculate,
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        _loadedFilePath = null;
        RSpreadsheetBridgeProtocol.ValidateBufferSize(bytes.Length, _maxTransferBytes);

        await EnsureInitializedAsync(cancellationToken);
        ThrowIfDisposed();

        if (bytes.Length > 0 && _sharedBufferTransfer is not null)
        {
            JsonElement? ack = await _sharedBufferTransfer.TransferAndAwaitAckAsync(
                bytes,
                fileName,
                recalculate: recalculate,
                timeout: WorkbookTimeout(bytes.Length),
                cancellationToken: cancellationToken);
            _workbookByteLength = bytes.Length;
            SyncActiveSheetIndexFromResult(ack);
            return;
        }

        // Safe fallback for empty payloads (0 bytes) where CreateSharedBuffer(0) is invalid.
        string base64 = bytes.Length == 0 ? string.Empty : Convert.ToBase64String(bytes.Span);
        JsonElement? result = await RequireChannel().SendRequestRawAsync(
            "loadBytesBase64",
            new { base64, fileName, recalculate },
            _bridgeTimeout,
            cancellationToken);
        SyncActiveSheetIndexFromResult(result);
    }

    private TimeSpan WorkbookTimeout(long byteLength) => _bridgeTimeout + TimeSpan.FromSeconds(byteLength >> 20);

    /// <summary>
    /// Exports the current workbook as binary <c>.xlsx</c> bytes. When <see cref="SaveWarning"/> has subscribers
    /// and the workbook contains unsupported features, raises <see cref="SaveWarning"/> first and throws
    /// <see cref="OperationCanceledException"/> if a subscriber sets <see cref="CancelEventArgs.Cancel"/>.
    /// Call <see cref="ExportXlsxAsync"/> when you also need to inspect <see cref="RSpreadsheetSaveWarningEventArgs.SaveAsRequested"/>.
    /// </summary>
    public Task<byte[]> ExportXlsxBytesAsync(CancellationToken cancellationToken = default) =>
        ExportXlsxBytesAsync(skipWarning: false, cancellationToken);

    /// <summary>
    /// Exports the current workbook as binary <c>.xlsx</c> bytes, optionally skipping the <see cref="SaveWarning"/> check.
    /// </summary>
    public async Task<byte[]> ExportXlsxBytesAsync(
        bool skipWarning,
        CancellationToken cancellationToken = default)
    {
        RSpreadsheetXlsxExportResult result = await ExportXlsxAsync(skipWarning, cancellationToken);
        return result.Bytes;
    }

    /// <summary>
    /// Exports the current workbook as binary <c>.xlsx</c> bytes together with the resolved
    /// <see cref="RSpreadsheetSaveWarningEventArgs.SaveAsRequested"/> decision and unsupported-content report.
    /// </summary>
    public async Task<RSpreadsheetXlsxExportResult> ExportXlsxAsync(
        bool skipWarning = false,
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        await EnsureInitializedAsync(cancellationToken);

        RSpreadsheetUnsupportedContentReport report = RSpreadsheetUnsupportedContentReport.Empty;
        bool saveAsRequested = false;

        EventHandler<RSpreadsheetSaveWarningEventArgs>? warningHandler = SaveWarning;
        if (!skipWarning && warningHandler is not null)
        {
            report = await GetUnsupportedContentAsync(cancellationToken);
            if (report.HasUnsupported)
            {
                var warningArgs = new RSpreadsheetSaveWarningEventArgs(report, "xlsx");
                await InvokeOnUiThreadAsync(() =>
                {
                    if (_disposed || IsDisposed || Disposing) return Task.CompletedTask;
                    SaveWarning?.Invoke(this, warningArgs);
                    return Task.CompletedTask;
                });

                if (warningArgs.Cancel)
                {
                    throw new OperationCanceledException(
                        "XLSX export was cancelled by a SaveWarning handler.",
                        cancellationToken);
                }

                saveAsRequested = warningArgs.SaveAsRequested;
            }
        }

        ExportXlsxResponse response = await RequireChannel().SendRequestAsync<ExportXlsxResponse>(
            "exportXlsx",
            parameters: null,
            timeout: WorkbookTimeout(_workbookByteLength),
            cancellationToken: cancellationToken);

        RSpreadsheetBridgeProtocol.ValidateBufferSize(response.ByteLength, _maxTransferBytes);
        byte[] decoded = string.IsNullOrEmpty(response.Base64)
            ? Array.Empty<byte>()
            : Convert.FromBase64String(response.Base64);
        RSpreadsheetBridgeProtocol.ValidateBufferSize(decoded.Length, _maxTransferBytes);
        return new RSpreadsheetXlsxExportResult(decoded, saveAsRequested, report);
    }

    /// <summary>
    /// Queries unsupported <c>.xlsx</c> features detected when the current workbook was opened
    /// (<c>&lt;controls&gt;</c>, <c>&lt;oleObjects&gt;</c>, or unshifted unparseable formulas).
    /// </summary>
    public async Task<RSpreadsheetUnsupportedContentReport> GetUnsupportedContentAsync(
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        await EnsureInitializedAsync(cancellationToken);

        RSpreadsheetUnsupportedContentReport? response =
            await RequireChannel().SendRequestAsync<RSpreadsheetUnsupportedContentReport>(
                "getUnsupportedContent",
                parameters: null,
                timeout: _bridgeTimeout,
                cancellationToken: cancellationToken);

        return response ?? RSpreadsheetUnsupportedContentReport.Empty;
    }

    /// <summary>
    /// Clears the recorded unsupported-content warning after the host has confirmed an overwrite save succeeded.
    /// </summary>
    public async Task ClearUnsupportedContentAsync(CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        await EnsureInitializedAsync(cancellationToken);

        await RequireChannel().SendRequestRawAsync(
            "clearUnsupportedContent",
            parameters: null,
            timeout: _bridgeTimeout,
            cancellationToken: cancellationToken);
    }

    /// <summary>Exports a worksheet as a UTF-8 CSV string.</summary>
    /// <param name="sheetIndex">Optional zero-based sheet index; null exports the active sheet.</param>
    /// <param name="delimiter">Field delimiter character (default <c>','</c>).</param>
    /// <param name="includeUtf8Bom">Whether to prepend a UTF-8 BOM for Windows Excel compatibility.</param>
    /// <param name="cancellationToken">Cancellation token.</param>
    public async Task<string> ExportCsvAsync(
        int? sheetIndex = null,
        char delimiter = ',',
        bool includeUtf8Bom = true,
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        if (sheetIndex is < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(sheetIndex), sheetIndex, "sheetIndex must be >= 0.");
        }

        await EnsureInitializedAsync(cancellationToken);

        ExportCsvResponse response = await RequireChannel().SendRequestAsync<ExportCsvResponse>(
            "exportCsv",
            new
            {
                sheetIndex,
                delimiter = (int)delimiter,
                includeUtf8Bom,
            },
            WorkbookTimeout(_workbookByteLength),
            cancellationToken);

        RSpreadsheetBridgeProtocol.ValidateBufferSize(response.ByteLength, _maxTransferBytes);
        return response.Csv ?? string.Empty;
    }

    /// <summary>Sets raw user input (value or formula) on the specified cell.</summary>
    public async Task SetCellInputAsync(
        int sheet,
        int row,
        int col,
        string input,
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        ValidateCellCoordinates(sheet, row, col);
        await EnsureInitializedAsync(cancellationToken);

        await RequireChannel().SendRequestRawAsync(
            "setCellInput",
            new { sheet, row, col, input = input ?? string.Empty },
            _bridgeTimeout,
            cancellationToken);
    }

    /// <summary>Retrieves the strongly-typed snapshot (display text, formula, value, style) of a cell.</summary>
    public async Task<RSpreadsheetCellSnapshot> GetCellSnapshotAsync(
        int sheet,
        int row,
        int col,
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        ValidateCellCoordinates(sheet, row, col);
        await EnsureInitializedAsync(cancellationToken);

        return await RequireChannel().SendRequestAsync<RSpreadsheetCellSnapshot>(
            "getCellSnapshot",
            new { sheet, row, col },
            _bridgeTimeout,
            cancellationToken);
    }

    /// <summary>Reverts the most recent workbook mutation.</summary>
    public async Task<bool> UndoAsync(CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        await EnsureInitializedAsync(cancellationToken);

        BoolChangedResponse response = await RequireChannel().SendRequestAsync<BoolChangedResponse>(
            "undo",
            parameters: null,
            timeout: _bridgeTimeout,
            cancellationToken: cancellationToken);
        return response.Changed;
    }

    /// <summary>Reapplies the most recently undone workbook mutation.</summary>
    public async Task<bool> RedoAsync(CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        await EnsureInitializedAsync(cancellationToken);

        BoolChangedResponse response = await RequireChannel().SendRequestAsync<BoolChangedResponse>(
            "redo",
            parameters: null,
            timeout: _bridgeTimeout,
            cancellationToken: cancellationToken);
        return response.Changed;
    }

    /// <summary>Adds a new worksheet and returns its zero-based index.</summary>
    public async Task<int> AddSheetAsync(string? name = null, CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        await EnsureInitializedAsync(cancellationToken);

        AddSheetResponse response = await RequireChannel().SendRequestAsync<AddSheetResponse>(
            "addSheet",
            new { name },
            _bridgeTimeout,
            cancellationToken);
        _activeSheetIndex = response.ActiveSheetIndex;
        return response.SheetIndex;
    }

    /// <summary>
    /// Exports the active worksheet to a crisp vector PDF file using WebView2 COM
    /// <see cref="CoreWebView2.PrintToPdfAsync"/>, automatically bypassing Dark Mode to print on clean white paper.
    /// Serialized so concurrent print operations never clobber theme state.
    /// </summary>
    public async Task<bool> PrintToPdfAsync(
        string outputPdfPath,
        RSpreadsheetPrintOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        if (string.IsNullOrWhiteSpace(outputPdfPath))
        {
            throw new ArgumentException("Output PDF path must not be empty.", nameof(outputPdfPath));
        }

        options?.Validate();

        string fullPdfPath = Path.GetFullPath(outputPdfPath);
        string? outputDir = Path.GetDirectoryName(fullPdfPath);
        if (!string.IsNullOrEmpty(outputDir))
        {
            Directory.CreateDirectory(outputDir);
        }

        await EnsureInitializedAsync(cancellationToken);

        await _printLock.WaitAsync(cancellationToken);
        try
        {
            ThrowIfDisposed();
            object prepPayload = options is not null
                ? BuildPrintPayload(options, autoCleanupAfterPrint: false, hideAppShellOnScreen: true)
                : BuildSheetDefaultPrintPayload(autoCleanupAfterPrint: false, hideAppShellOnScreen: true);

            JsonElement? prepResult = await RequireChannel().SendRequestRawAsync(
                "preparePrintDocument",
                prepPayload,
                _bridgeTimeout,
                cancellationToken);

            RSpreadsheetPrintOptions runtimeOptions = options
                ?? BuildRuntimePrintOptionsFromPreparedSheet(prepResult);

            try
            {
                return await InvokeOnUiThreadAsync(() =>
                    _runtime.PrintToPdfAsync(fullPdfPath, runtimeOptions, cancellationToken));
            }
            finally
            {
                await CleanupPrintDocumentBestEffortAsync();
            }
        }
        finally
        {
            SafeRelease(_printLock);
        }
    }

    /// <summary>
    /// Opens the native Windows system print dialog with a Light-paper vector representation of the active sheet
    /// without hiding the live on-screen grid shell (so canceling the dialog never leaves a blank screen or loses Dark Mode).
    /// </summary>
    public async Task ShowPrintDialogAsync(
        RSpreadsheetPrintOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        options?.Validate();

        await EnsureInitializedAsync(cancellationToken);

        await _printLock.WaitAsync(cancellationToken);
        try
        {
            ThrowIfDisposed();
            object prepPayload = options is not null
                ? BuildPrintPayload(options, autoCleanupAfterPrint: true, hideAppShellOnScreen: false)
                : BuildSheetDefaultPrintPayload(autoCleanupAfterPrint: true, hideAppShellOnScreen: false);

            await RequireChannel().SendRequestRawAsync(
                "preparePrintDocument",
                prepPayload,
                _bridgeTimeout,
                cancellationToken);

            try
            {
                InvokeOnUiThread(() => _runtime.ShowPrintUI());
            }
            catch
            {
                await CleanupPrintDocumentBestEffortAsync();
                throw;
            }
        }
        finally
        {
            SafeRelease(_printLock);
        }
    }

    /// <summary>
    /// Connects the spreadsheet to a LAN/WebSocket collaboration room via <c>@rspreadsheet/collab</c>.
    /// Serialized with <see cref="DisconnectCollabAsync"/>; sends a best-effort <c>disconnectCollab</c>
    /// if the connect handshake is cancelled or times out.
    /// </summary>
    public async Task ConnectCollabAsync(
        RSpreadsheetCollabOptions options,
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(options);
        options.Validate();

        await EnsureInitializedAsync(cancellationToken);

        await _collabLock.WaitAsync(cancellationToken);
        try
        {
            ThrowIfDisposed();
            TimeSpan rpcTimeout = TimeSpan.FromMilliseconds(
                Math.Max(_bridgeTimeout.TotalMilliseconds, options.HandshakeTimeoutMs + 5000));

            try
            {
                await RequireChannel().SendRequestRawAsync(
                    "connectCollab",
                    new
                    {
                        endpointUrl = options.EndpointUrl,
                        roomId = options.RoomId,
                        displayName = options.DisplayName,
                        authKind = RSpreadsheetBridgeProtocol.ToProtocolAuthKind(options.AuthKind),
                        authToken = options.AuthToken,
                        autoReconnect = options.AutoReconnect,
                        handshakeTimeoutMs = options.HandshakeTimeoutMs,
                    },
                    rpcTimeout,
                    cancellationToken);
            }
            catch (Exception ex) when (ex is OperationCanceledException or TimeoutException)
            {
                await SendBestEffortDisconnectCollabAsync();
                throw;
            }
        }
        finally
        {
            SafeRelease(_collabLock);
        }
    }

    /// <summary>Disconnects any active collaboration session.</summary>
    public async Task DisconnectCollabAsync(CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        if (!_initialized)
        {
            return;
        }

        await _collabLock.WaitAsync(cancellationToken);
        try
        {
            ThrowIfDisposed();
            if (!_initialized || _rpcChannel is null)
            {
                return;
            }

            await _rpcChannel.SendRequestRawAsync(
                "disconnectCollab",
                parameters: null,
                timeout: _bridgeTimeout,
                cancellationToken: cancellationToken);
        }
        finally
        {
            SafeRelease(_collabLock);
        }
    }

    #endregion

    #region Disposal

    /// <inheritdoc />
    protected override void Dispose(bool disposing)
    {
        if (!_disposed)
        {
            _disposed = true;
            _initialized = false;

            if (disposing)
            {
                if (_systemEventsSubscribed)
                {
                    _systemEventsSubscribed = false;
                    try
                    {
                        SystemEvents.UserPreferenceChanged -= OnSystemUserPreferenceChanged;
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine($"[RSpreadsheetControl] SystemEvents detach ignored during teardown: {ex.Message}");
                    }
                }

                CleanupBridgeResources();
                _webView.Dispose();
                _initLock.Dispose();
                _collabLock.Dispose();
                _printLock.Dispose();
            }
        }

        base.Dispose(disposing);
    }

    #endregion

    #region Private Helpers & UI/STA Thread Marshaling

    private void CleanupBridgeResources()
    {
        _runtime.WebMessageReceived -= OnRuntimeWebMessageReceived;
        _runtime.NavigationFailed -= OnRuntimeNavigationFailed;
        _runtime.ProcessFailed -= OnRuntimeProcessFailed;
        InvokeCleanupOnUiThread(() =>
        {
            try
            {
                _runtime.DetachEvents();
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[RSpreadsheetControl] COM detach failed during teardown: {ex.Message}");
            }
        });

        _readyTcs?.TrySetCanceled();
        _readyTcs = null;

        _sharedBufferTransfer?.Dispose();
        _sharedBufferTransfer = null;

        _rpcChannel?.Dispose();
        _rpcChannel = null;
    }

    private void ThrowIfDisposed()
    {
        ObjectDisposedException.ThrowIf(_disposed || IsDisposed || Disposing, this);
    }

    private static void SafeRelease(SemaphoreSlim gate)
    {
        try
        {
            gate.Release();
        }
        catch (ObjectDisposedException ex)
        {
            Debug.WriteLine($"[RSpreadsheetControl] Semaphore already disposed during release: {ex.Message}");
        }
    }

    private RSpreadsheetRpcChannel RequireChannel() =>
        _rpcChannel ?? throw new InvalidOperationException("RSpreadsheetControl is not initialized.");

    private static void ValidateCellCoordinates(int sheet, int row, int col)
    {
        if (sheet < 0) throw new ArgumentOutOfRangeException(nameof(sheet), sheet, "sheet must be >= 0.");
        if (row < 0) throw new ArgumentOutOfRangeException(nameof(row), row, "row must be >= 0.");
        if (col < 0) throw new ArgumentOutOfRangeException(nameof(col), col, "col must be >= 0.");
    }

    internal static bool IsSystemDarkMode()
    {
        if (!OperatingSystem.IsWindows())
        {
            return false;
        }

        try
        {
            object? value = Registry.GetValue(
                @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
                "AppsUseLightTheme",
                1);
            return value is int intVal && intVal == 0;
        }
        catch
        {
            return false;
        }
    }

    internal static Color ResolveEffectiveBackgroundColor(RSpreadsheetTheme theme, bool systemPrefersDark) =>
        theme switch
        {
            RSpreadsheetTheme.Dark => DarkBackColor,
            RSpreadsheetTheme.Auto => systemPrefersDark ? DarkBackColor : LightBackColor,
            _ => LightBackColor,
        };

    private void UpdateControlBackground(RSpreadsheetTheme theme)
    {
        Color bg = ResolveEffectiveBackgroundColor(theme, IsSystemDarkMode());
        if (_disposed || IsDisposed || Disposing) return;

        if (IsHandleCreated && InvokeRequired)
        {
            RaiseOnUiThread(() =>
            {
                BackColor = bg;
                _webView.DefaultBackgroundColor = bg;
            });
            return;
        }

        BackColor = bg;
        _webView.DefaultBackgroundColor = bg;
    }

    private void OnSystemUserPreferenceChanged(object? sender, UserPreferenceChangedEventArgs e)
    {
        if (_disposed || IsDisposed || Disposing || _theme != RSpreadsheetTheme.Auto)
        {
            return;
        }

        if (e.Category is UserPreferenceCategory.General or UserPreferenceCategory.Color or UserPreferenceCategory.VisualStyle)
        {
            UpdateControlBackground(_theme);
        }
    }

    private object BuildCurrentConfigPayload(bool includeActiveSheetIndex = false)
    {
        var payload = new Dictionary<string, object>
        {
            ["theme"] = RSpreadsheetBridgeProtocol.ToProtocolTheme(_theme),
            ["displayMode"] = RSpreadsheetBridgeProtocol.ToProtocolDisplayMode(_displayMode),
            ["culture"] = _culture,
            ["readOnly"] = _readOnly,
            ["showFormulaBar"] = _showFormulaBar,
            ["showToolbar"] = _showToolbar,
            ["compactToolbar"] = _compactToolbar,
            ["isShareLan"] = _isShareLan,
            ["showSheetTabs"] = _showSheetTabs,
            ["showStatusBar"] = _showStatusBar,
            ["maxTransferBytes"] = _maxTransferBytes,
        };
        if (includeActiveSheetIndex)
        {
            payload["activeSheetIndex"] = _activeSheetIndex;
        }

        return payload;
    }

    private static object BuildPrintPayload(
        RSpreadsheetPrintOptions opts,
        bool autoCleanupAfterPrint,
        bool hideAppShellOnScreen) => new
    {
        paperSize = opts.PaperSize.ToString(),
        orientation = opts.Orientation == RSpreadsheetPrintOrientation.Landscape ? "landscape" : "portrait",
        fitMode = RSpreadsheetBridgeProtocol.ToProtocolFitMode(opts.FitMode),
        scalePercent = Math.Round(opts.ScaleFactor * 100.0, 2),
        marginTopMm = opts.MarginTopMm,
        marginRightMm = opts.MarginRightMm,
        marginBottomMm = opts.MarginBottomMm,
        marginLeftMm = opts.MarginLeftMm,
        marginHeaderMm = opts.MarginHeaderMm,
        marginFooterMm = opts.MarginFooterMm,
        repeatHeaderRows = opts.RepeatHeaderRows,
        repeatHeaderCols = opts.RepeatHeaderCols,
        showGridlines = opts.ShowGridlines,
        showHeadings = opts.ShowHeadings,
        forceLightTheme = opts.ForceLightTheme,
        autoCleanupAfterPrint,
        hideAppShellOnScreen,
        headerTemplate = opts.HeaderTemplate,
        footerTemplate = opts.FooterTemplate,
        workbookTitle = opts.WorkbookTitle,
    };

    private static object BuildSheetDefaultPrintPayload(
        bool autoCleanupAfterPrint,
        bool hideAppShellOnScreen) => new
    {
        forceLightTheme = true,
        autoCleanupAfterPrint,
        hideAppShellOnScreen,
    };

    private static RSpreadsheetPrintOptions BuildRuntimePrintOptionsFromPreparedSheet(JsonElement? prepResult)
    {
        var opts = new RSpreadsheetPrintOptions();
        if (prepResult is not JsonElement root || root.ValueKind != JsonValueKind.Object)
        {
            return opts;
        }

        if (root.TryGetProperty("orientation", out JsonElement orientProp) &&
            orientProp.ValueKind == JsonValueKind.String &&
            string.Equals(orientProp.GetString(), "landscape", StringComparison.OrdinalIgnoreCase))
        {
            opts.Orientation = RSpreadsheetPrintOrientation.Landscape;
        }

        if (root.TryGetProperty("paperSize", out JsonElement paperProp) &&
            paperProp.ValueKind == JsonValueKind.String)
        {
            opts.PaperSize = paperProp.GetString() switch
            {
                "Letter" => RSpreadsheetPaperSize.Letter,
                "A3" => RSpreadsheetPaperSize.A3,
                "Legal" => RSpreadsheetPaperSize.Legal,
                _ => RSpreadsheetPaperSize.A4,
            };
        }

        if (root.TryGetProperty("basePaperWidthMm", out JsonElement bwProp) &&
            bwProp.TryGetDouble(out double bw) &&
            double.IsFinite(bw) &&
            bw >= 25.0 &&
            root.TryGetProperty("basePaperHeightMm", out JsonElement bhProp) &&
            bhProp.TryGetDouble(out double bh) &&
            double.IsFinite(bh) &&
            bh >= 25.0)
        {
            opts.CustomBaseWidthMm = bw;
            opts.CustomBaseHeightMm = bh;
        }

        return opts;
    }

    private static CoreWebView2PrintSettings BuildWebView2PrintSettings(CoreWebView2 core, RSpreadsheetPrintOptions opts)
    {
        CoreWebView2PrintSettings settings = core.Environment.CreatePrintSettings();
        // CoreWebView2PrintSettings expects Portrait (unrotated) PageWidth/PageHeight in inches and rotates automatically when Orientation == Landscape.
        (double baseWidthMm, double baseHeightMm) = opts.ResolveBasePaperSizeMm();

        settings.Orientation = opts.Orientation == RSpreadsheetPrintOrientation.Landscape
            ? CoreWebView2PrintOrientation.Landscape
            : CoreWebView2PrintOrientation.Portrait;
        settings.PageWidth = baseWidthMm / MillimetersPerInch;
        settings.PageHeight = baseHeightMm / MillimetersPerInch;
        // Margins and scaling are controlled precisely in millimeters by @page CSS and whole-cell pagination.
        settings.MarginTop = 0;
        settings.MarginRight = 0;
        settings.MarginBottom = 0;
        settings.MarginLeft = 0;
        settings.ScaleFactor = 1.0;
        settings.ShouldPrintBackgrounds = opts.ShouldPrintBackgrounds;
        settings.ShouldPrintHeaderAndFooter = false;
        return settings;
    }

    private Task<JsonElement?> ApplyCurrentConfigAsync(bool includeActiveSheetIndex, CancellationToken cancellationToken) =>
        RequireChannel().SendRequestRawAsync(
            "applyConfig",
            BuildCurrentConfigPayload(includeActiveSheetIndex),
            _bridgeTimeout,
            cancellationToken);

    private void PushConfigIfInitialized()
    {
        if (_initialized && !_disposed && _rpcChannel is not null)
        {
            _ = SendFireAndForgetConfigAsync("applyConfig", BuildCurrentConfigPayload(includeActiveSheetIndex: false));
        }
    }

    private async Task SendFireAndForgetConfigAsync(string method, object payload)
    {
        if (_disposed || _rpcChannel is null) return;
        try
        {
            await _rpcChannel.SendRequestRawAsync(method, payload, _bridgeTimeout, CancellationToken.None);
        }
        catch (ObjectDisposedException ex)
        {
            Debug.WriteLine($"[RSpreadsheetControl] Control disposed while config sync was in flight: {ex.Message}");
        }
        catch (Exception ex)
        {
            RaiseOnUiThread(() => ErrorOccurred?.Invoke(
                this,
                new RSpreadsheetErrorEventArgs("bridge", "CONFIG_SYNC_FAILED", ex.Message, exception: ex)));
        }
    }

    private async Task CleanupPrintDocumentBestEffortAsync()
    {
        if (_disposed || _rpcChannel is null)
        {
            return;
        }

        try
        {
            await _rpcChannel.SendRequestRawAsync(
                "cleanupPrintDocument",
                parameters: null,
                timeout: TimeSpan.FromSeconds(5),
                cancellationToken: CancellationToken.None);
        }
        catch (Exception ex)
        {
            RaiseOnUiThread(() => ErrorOccurred?.Invoke(
                this,
                new RSpreadsheetErrorEventArgs("print", "PRINT_CLEANUP_FAILED", ex.Message, exception: ex)));
        }
    }

    private async Task SendBestEffortDisconnectCollabAsync()
    {
        if (_disposed || _rpcChannel is null)
        {
            return;
        }

        try
        {
            await _rpcChannel.SendRequestRawAsync(
                "disconnectCollab",
                parameters: null,
                timeout: TimeSpan.FromSeconds(3),
                cancellationToken: CancellationToken.None);
        }
        catch (Exception ex)
        {
            Debug.WriteLine($"[RSpreadsheetControl] Best-effort collab disconnect ignored: {ex.Message}");
        }
    }

    private bool IsCurrentThreadUiThread()
    {
        if (IsHandleCreated)
        {
            return !InvokeRequired;
        }

        return Environment.CurrentManagedThreadId == _uiThreadId &&
               Thread.CurrentThread.GetApartmentState() == ApartmentState.STA;
    }

    internal void InvokeOnUiThread(Action action)
    {
        _ = InvokeOnUiThread<int>(() =>
        {
            action();
            return 0;
        });
    }

    internal T InvokeOnUiThread<T>(Func<T> func)
    {
        ThrowIfDisposed();

        if (IsHandleCreated)
        {
            if (!InvokeRequired)
            {
                return func();
            }

            try
            {
                return (T)Invoke(new Func<T>(() =>
                {
                    ThrowIfDisposed();
                    return func();
                }))!;
            }
            catch (InvalidOperationException ex) when (_disposed || IsDisposed || Disposing || !IsHandleCreated)
            {
                throw new ObjectDisposedException(nameof(RSpreadsheetControl), ex);
            }
        }

        if (Environment.CurrentManagedThreadId == _uiThreadId &&
            Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
        {
            return func();
        }

        SynchronizationContext? ctx = _uiSyncContext;
        if (ctx is not null)
        {
            T result = default!;
            Exception? captured = null;
            ctx.Send(_ =>
            {
                try
                {
                    ThrowIfDisposed();
                    result = func();
                }
                catch (Exception ex)
                {
                    captured = ex;
                }
            }, null);

            if (captured is not null)
            {
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(captured).Throw();
            }

            return result;
        }

        throw new InvalidOperationException(
            "Cannot marshal a WebView2 operation from a background thread before the RSpreadsheetControl handle or UI SynchronizationContext is created.");
    }

    internal Task InvokeOnUiThreadAsync(Func<Task> asyncAction) =>
        InvokeOnUiThreadAsync(async () =>
        {
            await asyncAction();
            return true;
        });

    private async Task ExecuteMarshaledAsync<T>(Func<Task<T>> asyncFunc, TaskCompletionSource<T> tcs)
    {
        if (_disposed || IsDisposed || Disposing)
        {
            tcs.TrySetException(new ObjectDisposedException(nameof(RSpreadsheetControl)));
            return;
        }

        try
        {
            T res = await asyncFunc();
            tcs.TrySetResult(res);
        }
        catch (OperationCanceledException oce)
        {
            tcs.TrySetCanceled(oce.CancellationToken);
        }
        catch (Exception ex)
        {
            tcs.TrySetException(ex);
        }
    }

    internal Task<T> InvokeOnUiThreadAsync<T>(Func<Task<T>> asyncFunc)
    {
        ThrowIfDisposed();

        if (IsHandleCreated)
        {
            if (!InvokeRequired)
            {
                return asyncFunc();
            }

            var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            try
            {
                BeginInvoke(new Action(() => _ = ExecuteMarshaledAsync(asyncFunc, tcs)));
            }
            catch (InvalidOperationException ex) when (_disposed || IsDisposed || Disposing || !IsHandleCreated)
            {
                tcs.TrySetException(new ObjectDisposedException(nameof(RSpreadsheetControl), ex));
            }
            catch (ObjectDisposedException ode)
            {
                tcs.TrySetException(ode);
            }

            return tcs.Task;
        }

        if (Environment.CurrentManagedThreadId == _uiThreadId &&
            Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
        {
            return asyncFunc();
        }

        SynchronizationContext? ctx = _uiSyncContext;
        if (ctx is not null)
        {
            var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            ctx.Post(_ => _ = ExecuteMarshaledAsync(asyncFunc, tcs), null);
            return tcs.Task;
        }

        return Task.FromException<T>(new InvalidOperationException(
            "Cannot marshal an async WebView2 operation from a background thread before the RSpreadsheetControl handle or UI SynchronizationContext is created."));
    }

    internal void InvokeCleanupOnUiThread(Action action)
    {
        // During Dispose() on the UI thread, execute immediately while COM objects are still alive.
        if (Environment.CurrentManagedThreadId == _uiThreadId &&
            Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
        {
            action();
            return;
        }

        if (IsHandleCreated && !IsDisposed && !Disposing)
        {
            if (!InvokeRequired)
            {
                action();
                return;
            }

            try
            {
                Invoke(action);
                return;
            }
            catch (ObjectDisposedException)
            {
                return;
            }
            catch (InvalidOperationException)
            {
                return;
            }
        }

        SynchronizationContext? ctx = _uiSyncContext;
        if (ctx is not null)
        {
            try
            {
                ctx.Post(_ =>
                {
                    try
                    {
                        action();
                    }
                    catch (Exception ex)
                    {
                        Debug.WriteLine($"[RSpreadsheetControl] Deferred UI cleanup failed: {ex.Message}");
                    }
                }, null);
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"[RSpreadsheetControl] Posting UI cleanup failed: {ex.Message}");
            }
        }
    }

    private void PostJsonToWebView(string json)
    {
        InvokeOnUiThread(() => _runtime.PostWebMessageAsJson(json));
    }

    private void OnRuntimeWebMessageReceived(string webMessageJson)
    {
        if (_disposed || IsDisposed || Disposing || _rpcChannel is null) return;
        _rpcChannel.HandleIncomingMessage(webMessageJson);
    }

    private void OnRuntimeNavigationFailed(string errorCode, string message)
    {
        if (_disposed || IsDisposed || Disposing) return;

        _readyTcs?.TrySetException(new RSpreadsheetBridgeException(message, errorCode, "webview2"));
        RaiseOnUiThread(() => ErrorOccurred?.Invoke(
            this,
            new RSpreadsheetErrorEventArgs("webview2", errorCode, message)));
    }

    private void OnRuntimeProcessFailed(string errorCode, string message)
    {
        if (_disposed || IsDisposed || Disposing) return;

        _readyTcs?.TrySetException(new RSpreadsheetBridgeException(message, errorCode, "webview2"));
        RaiseOnUiThread(() => ErrorOccurred?.Invoke(
            this,
            new RSpreadsheetErrorEventArgs("webview2", errorCode, message, retryable: true)));
    }

    private void HandleBridgeEvent(string eventName, JsonElement? payload)
    {
        if (_disposed || IsDisposed || Disposing) return;

        switch (eventName)
        {
            case "ready":
                HandleReadyEvent(payload);
                break;

            case "rs-cell-change":
                HandleCellChangeEvent(payload);
                break;

            case "rs-selection-change":
                HandleSelectionChangeEvent(payload);
                break;

            case "rs-sheet-change":
                HandleSheetChangeEvent(payload);
                break;

            case "rs-hyperlink-open":
                HandleHyperlinkEvent(payload);
                break;

            case "rs-save-warning":
                HandleSaveWarningEvent(payload);
                break;

            case "rs-export":
                HandleExportEvent(payload);
                break;

            case "rs-collab-state-change":
                HandleCollabStateEvent(payload);
                break;

            case "rs-error":
                HandleErrorEvent(payload);
                break;
        }
    }

    private void HandleReadyEvent(JsonElement? payload)
    {
        ReadyPayload? data = payload.HasValue
            ? payload.Value.Deserialize<ReadyPayload>(RSpreadsheetBridgeProtocol.JsonOptions)
            : null;

        var args = new RSpreadsheetReadyEventArgs(
            data?.BackendKind ?? "standalone-light",
            data?.HasWasm ?? false,
            data?.ActiveSheetIndex ?? 0,
            data?.Sheets ?? Array.Empty<RSpreadsheetSheetInfo>());

        // Preserve caller-configured ActiveSheetIndex before initial ApplyCurrentConfigAsync runs.
        if (_initialized || !_activeSheetIndexExplicitlySet)
        {
            _activeSheetIndex = args.ActiveSheetIndex;
        }

        if (_readyTcs is not null && _readyTcs.TrySetResult(args))
        {
            return;
        }

        if (_readyInfo is not null)
        {
            RaiseOnUiThread(() => Ready?.Invoke(this, args));
        }
    }

    private void HandleCellChangeEvent(JsonElement? payload)
    {
        if (!payload.HasValue) return;
        CellChangePayload? data = payload.Value.Deserialize<CellChangePayload>(RSpreadsheetBridgeProtocol.JsonOptions);
        if (data is null) return;

        var args = new RSpreadsheetCellChangedEventArgs(
            data.Kind ?? "custom",
            data.SheetIndex,
            data.Row,
            data.Col,
            data.Range,
            data.Input,
            data.Snapshot);

        RaiseOnUiThread(() => CellChanged?.Invoke(this, args));
    }

    private void HandleHyperlinkEvent(JsonElement? payload)
    {
        HyperlinkPayload? data = payload?.Deserialize<HyperlinkPayload>(RSpreadsheetBridgeProtocol.JsonOptions);
        if (string.IsNullOrEmpty(data?.Target)) return;

        var args = new RSpreadsheetHyperlinkOpeningEventArgs(data.Target, data.Location, data.SheetIndex, data.Row, data.Col);
        RaiseOnUiThread(() =>
        {
            HyperlinkOpening?.Invoke(this, args);
            if (args.Cancel) return;

            // Only addresses: starting a file named by a workbook could run a program.
            bool isAddress = Uri.TryCreate(args.Target, UriKind.Absolute, out Uri? address)
                && address.Scheme is ("http" or "https" or "mailto" or "tel");
            try
            {
                if (!isAddress) throw new NotSupportedException($"Links to '{args.Target}' are left to the HyperlinkOpening event.");
                string place = string.IsNullOrEmpty(args.Location) ? string.Empty : "#" + args.Location;
                using Process? _ = Process.Start(new ProcessStartInfo(address!.AbsoluteUri + place) { UseShellExecute = true });
            }
            catch (Exception ex) when (ex is NotSupportedException or Win32Exception or InvalidOperationException)
            {
                ErrorOccurred?.Invoke(this, new RSpreadsheetErrorEventArgs("hyperlink", "HYPERLINK_NOT_OPENED", ex.Message, exception: ex));
            }
        });
    }

    private void HandleSaveWarningEvent(JsonElement? payload)
    {
        SaveWarningPayload? data = payload?.Deserialize<SaveWarningPayload>(RSpreadsheetBridgeProtocol.JsonOptions);
        RSpreadsheetUnsupportedContentReport report = data?.Report ?? RSpreadsheetUnsupportedContentReport.Empty;
        string format = data?.Format ?? "xlsx";
        string? warningId = data?.WarningId;

        PostOnUiThread(() =>
        {
            EventHandler<RSpreadsheetSaveWarningEventArgs>? handler = SaveWarning;
            string decision = "cancel";
            try
            {
                if (handler is null)
                {
                    decision = "prompt";
                }
                else
                {
                    var args = new RSpreadsheetSaveWarningEventArgs(report, format);
                    handler.Invoke(this, args);
                    decision = args.Cancel
                        ? "cancel"
                        : args.SaveAsRequested
                            ? "save-as"
                            : "continue";
                }
            }
            catch (Exception ex)
            {
                decision = "cancel";
                ErrorOccurred?.Invoke(
                    this,
                    new RSpreadsheetErrorEventArgs(
                        "bridge",
                        "SAVE_WARNING_HANDLER_FAILED",
                        ex.Message,
                        exception: ex));
            }
            finally
            {
                if (!string.IsNullOrEmpty(warningId) && _rpcChannel is not null && !_disposed)
                {
                    _ = SendFireAndForgetConfigAsync(
                        "resolveSaveWarning",
                        new { warningId, decision });
                }
            }
        });
    }

    private void HandleExportEvent(JsonElement? payload)
    {
        if (!payload.HasValue) return;
        ExportEventPayload? data = payload.Value.Deserialize<ExportEventPayload>(RSpreadsheetBridgeProtocol.JsonOptions);
        if (data is null) return;

        byte[] decoded;
        try
        {
            RSpreadsheetBridgeProtocol.ValidateBufferSize(data.ByteLength, _maxTransferBytes);
            decoded = string.IsNullOrEmpty(data.Base64)
                ? Array.Empty<byte>()
                : Convert.FromBase64String(data.Base64);
            RSpreadsheetBridgeProtocol.ValidateBufferSize(decoded.Length, _maxTransferBytes);
        }
        catch (Exception ex)
        {
            RaiseOnUiThread(() => ErrorOccurred?.Invoke(
                this,
                new RSpreadsheetErrorEventArgs("bridge", "EXPORT_DECODE_FAILED", ex.Message, exception: ex)));
            return;
        }

        var args = new RSpreadsheetExportRequestedEventArgs(
            data.Format ?? "xlsx",
            decoded,
            data.SaveAs,
            data.UnsupportedContent,
            data.SuggestedFileName);

        PostOnUiThread(() =>
        {
            ExportRequested?.Invoke(this, args);
            if (args.Handled || _runtime is not LiveWebView2BridgeRuntime || !IsHandleCreated)
            {
                return;
            }

            string? targetPath = null;
            try
            {
                using var dialog = new SaveFileDialog
                {
                    Title = RSpreadsheetLocalizedStrings.GetSaveFileDialogTitle(_culture, args.SaveAs),
                    FileName = args.SuggestedFileName,
                    DefaultExt = args.Format,
                    Filter = RSpreadsheetLocalizedStrings.GetSaveFileDialogFilter(_culture, args.Format),
                    OverwritePrompt = true,
                };
                if (dialog.ShowDialog(FindForm()) == DialogResult.OK && !string.IsNullOrWhiteSpace(dialog.FileName))
                {
                    targetPath = dialog.FileName;
                }
            }
            catch (Exception ex)
            {
                ErrorOccurred?.Invoke(
                    this,
                    new RSpreadsheetErrorEventArgs("bridge", "EXPORT_SAVE_FAILED", ex.Message, exception: ex));
                return;
            }

            if (string.IsNullOrWhiteSpace(targetPath))
            {
                return;
            }

            bool overwroteLoadedFile =
                _loadedFilePath is not null &&
                string.Equals(
                    Path.GetFullPath(targetPath),
                    Path.GetFullPath(_loadedFilePath),
                    StringComparison.OrdinalIgnoreCase);
            bool shouldClearUnsupported =
                string.Equals(args.Format, "xlsx", StringComparison.OrdinalIgnoreCase) &&
                !args.SaveAs &&
                overwroteLoadedFile &&
                args.UnsupportedContent.HasUnsupported;
            byte[] bytesToWrite = args.Bytes;

            _ = Task.Run(() =>
            {
                try
                {
                    AtomicFileWriter.WriteAllBytesAtomic(targetPath, bytesToWrite);
                    if (shouldClearUnsupported && _rpcChannel is not null && !_disposed)
                    {
                        _ = SendFireAndForgetConfigAsync("clearUnsupportedContent", new { });
                    }
                }
                catch (Exception ex)
                {
                    RaiseOnUiThread(() => ErrorOccurred?.Invoke(
                        this,
                        new RSpreadsheetErrorEventArgs("bridge", "EXPORT_SAVE_FAILED", ex.Message, exception: ex)));
                }
            });
        });
    }

    private void HandleSelectionChangeEvent(JsonElement? payload)
    {
        if (!payload.HasValue) return;
        SelectionChangePayload? data = payload.Value.Deserialize<SelectionChangePayload>(RSpreadsheetBridgeProtocol.JsonOptions);
        if (data is null) return;

        var args = new RSpreadsheetSelectionChangedEventArgs(
            data.ActiveCell,
            data.PrimaryRange,
            data.ExtraRanges ?? Array.Empty<RSpreadsheetCellRange>(),
            data.AddressLabel ?? string.Empty,
            data.SheetIndex,
            data.SheetName ?? string.Empty);

        RaiseOnUiThread(() => SelectionChanged?.Invoke(this, args));
    }

    private void HandleSheetChangeEvent(JsonElement? payload)
    {
        if (!payload.HasValue) return;
        SheetChangePayload? data = payload.Value.Deserialize<SheetChangePayload>(RSpreadsheetBridgeProtocol.JsonOptions);
        if (data is null) return;

        _activeSheetIndex = data.ActiveSheetIndex;
        var args = new RSpreadsheetSheetChangedEventArgs(
            data.Kind ?? "switch",
            data.ActiveSheetIndex,
            data.Sheets ?? Array.Empty<RSpreadsheetSheetInfo>());

        RaiseOnUiThread(() => SheetChanged?.Invoke(this, args));
    }

    private void HandleCollabStateEvent(JsonElement? payload)
    {
        if (!payload.HasValue) return;
        CollabStatePayload? data = payload.Value.Deserialize<CollabStatePayload>(RSpreadsheetBridgeProtocol.JsonOptions);
        if (data is null) return;

        var args = new RSpreadsheetCollabStateChangedEventArgs(
            RSpreadsheetBridgeProtocol.ParseCollabState(data.State),
            data.PeerCount,
            data.ErrorMessage);

        RaiseOnUiThread(() => CollabStateChanged?.Invoke(this, args));
    }

    private void HandleErrorEvent(JsonElement? payload)
    {
        ErrorPayload? data = payload.HasValue
            ? payload.Value.Deserialize<ErrorPayload>(RSpreadsheetBridgeProtocol.JsonOptions)
            : null;

        var args = new RSpreadsheetErrorEventArgs(
            data?.Source ?? "element",
            data?.Code,
            data?.Message ?? RSpreadsheetLocalizedStrings.GetUnexpectedErrorMessage(_culture),
            data?.Retryable ?? false,
            rejectedCount: data?.RejectedCount ?? 0,
            localChangeUnsynced: data?.LocalChangeUnsynced ?? false);

        RaiseOnUiThread(() => ErrorOccurred?.Invoke(this, args));
    }

    private void SyncActiveSheetIndexFromResult(JsonElement? result)
    {
        if (result.HasValue &&
            result.Value.ValueKind == JsonValueKind.Object &&
            result.Value.TryGetProperty("activeSheetIndex", out JsonElement idxProp) &&
            idxProp.TryGetInt32(out int idx) &&
            idx >= 0)
        {
            _activeSheetIndex = idx;
        }
    }

    [DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
    internal bool DeferUiCallbacksForTesting { get; set; }

    /// <summary>
    /// Marshals <paramref name="action"/> to the UI thread, always deferring via <c>BeginInvoke</c>
    /// when backed by live WebView2 (or <see cref="DeferUiCallbacksForTesting"/>) so modal dialogs
    /// and re-entrant COM calls never execute synchronously inside <c>CoreWebView2.WebMessageReceived</c>.
    /// </summary>
    internal void PostOnUiThread(Action action)
    {
        if (_disposed || IsDisposed || Disposing)
        {
            return;
        }

        if (IsHandleCreated && (_runtime is LiveWebView2BridgeRuntime || DeferUiCallbacksForTesting))
        {
            try
            {
                BeginInvoke(new Action(() =>
                {
                    if (_disposed || IsDisposed || Disposing) return;
                    action();
                }));
                return;
            }
            catch (ObjectDisposedException)
            {
                return;
            }
            catch (InvalidOperationException)
            {
                return;
            }
        }

        RaiseOnUiThread(action);
    }

    internal void RaiseOnUiThread(Action action)
    {
        if (_disposed || IsDisposed || Disposing)
        {
            return;
        }

        if (IsHandleCreated)
        {
            if (InvokeRequired)
            {
                try
                {
                    BeginInvoke(new Action(() =>
                    {
                        if (_disposed || IsDisposed || Disposing) return;
                        action();
                    }));
                }
                catch (ObjectDisposedException ex)
                {
                    Debug.WriteLine($"[RSpreadsheetControl] Control disposed during UI dispatch: {ex.Message}");
                }
                catch (InvalidOperationException ex)
                {
                    Debug.WriteLine($"[RSpreadsheetControl] Handle destroyed during UI dispatch: {ex.Message}");
                }
            }
            else
            {
                action();
            }

            return;
        }

        // Never invoke WinForms event handlers directly on a background thread when !IsHandleCreated.
        if (Environment.CurrentManagedThreadId == _uiThreadId &&
            Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
        {
            action();
            return;
        }

        SynchronizationContext? ctx = _uiSyncContext;
        if (ctx is not null)
        {
            ctx.Post(_ =>
            {
                if (_disposed || IsDisposed || Disposing) return;
                action();
            }, null);
        }
    }

    #endregion

    #region Internal Runtime & UI Invoker Implementations

    private sealed class ControlUiThreadInvoker : IUiThreadInvoker
    {
        private readonly RSpreadsheetControl _owner;

        public ControlUiThreadInvoker(RSpreadsheetControl owner)
        {
            _owner = owner;
        }

        public void Invoke(Action action) => _owner.InvokeOnUiThread(action);

        public T Invoke<T>(Func<T> func) => _owner.InvokeOnUiThread(func);

        public void InvokeForCleanup(Action action) => _owner.InvokeCleanupOnUiThread(action);
    }

    private sealed class LiveWebView2BridgeRuntime : IWebView2BridgeRuntime
    {
        private readonly WebView2 _webView;
        private CoreWebView2Environment? _env;
        private CoreWebView2? _core;
        private string? _allowedHostPrefix;

        public LiveWebView2BridgeRuntime(WebView2 webView)
        {
            _webView = webView;
        }

        public event Action<string>? WebMessageReceived;
        public event Action<string, string>? NavigationFailed;
        public event Action<string, string>? ProcessFailed;

        public async Task InitializeAsync(RSpreadsheetAssetManifest manifest, CancellationToken cancellationToken)
        {
            _env = await SharedWebViewEnvironment.GetOrCreateAsync(cancellationToken);
            await _webView.EnsureCoreWebView2Async(_env);

            CoreWebView2 core = _webView.CoreWebView2
                ?? throw new InvalidOperationException("CoreWebView2 initialization did not produce a valid instance.");

            DetachEvents();
            _core = core;
            _allowedHostPrefix = $"https://{manifest.VirtualHostName}/";

            // Map virtual HTTPS host (never file://) so ES modules, import maps, and WASM load cleanly.
            core.SetVirtualHostNameToFolderMapping(
                manifest.VirtualHostName,
                manifest.RootDirectory,
                CoreWebView2HostResourceAccessKind.Allow);

            core.Settings.IsWebMessageEnabled = true;
            core.Settings.AreDefaultScriptDialogsEnabled = true;
            core.Settings.IsStatusBarEnabled = false;

            core.WebMessageReceived += OnCoreWebMessageReceived;
            core.NavigationStarting += OnCoreNavigationStarting;
            core.NewWindowRequested += OnCoreNewWindowRequested;
            core.NavigationCompleted += OnCoreNavigationCompleted;
            core.ProcessFailed += OnCoreProcessFailed;
        }

        public ISharedBufferHost CreateSharedBufferHost(IUiThreadInvoker uiInvoker)
        {
            CoreWebView2Environment env = _env ?? throw new InvalidOperationException("CoreWebView2Environment is not initialized.");
            CoreWebView2 core = _core ?? throw new InvalidOperationException("CoreWebView2 is not initialized.");
            return new WebView2SharedBufferHost(env, core, uiInvoker);
        }

        public void Navigate(string entryUrl)
        {
            CoreWebView2 core = _core ?? throw new InvalidOperationException("CoreWebView2 is not initialized.");
            core.Navigate(entryUrl);
        }

        public void PostWebMessageAsJson(string json)
        {
            CoreWebView2 core = _core ?? throw new InvalidOperationException("CoreWebView2 is not initialized.");
            core.PostWebMessageAsJson(json);
        }

        public async Task<bool> PrintToPdfAsync(
            string fullPdfPath,
            RSpreadsheetPrintOptions options,
            CancellationToken cancellationToken)
        {
            CoreWebView2 core = _core ?? throw new InvalidOperationException("CoreWebView2 is not initialized.");
            CoreWebView2PrintSettings printSettings = BuildWebView2PrintSettings(core, options);
            return await core.PrintToPdfAsync(fullPdfPath, printSettings).WaitAsync(cancellationToken);
        }

        public void ShowPrintUI()
        {
            CoreWebView2 core = _core ?? throw new InvalidOperationException("CoreWebView2 is not initialized.");
            core.ShowPrintUI(CoreWebView2PrintDialogKind.System);
        }

        public void DetachEvents()
        {
            if (_core is not null)
            {
                _core.WebMessageReceived -= OnCoreWebMessageReceived;
                _core.NavigationStarting -= OnCoreNavigationStarting;
                _core.NewWindowRequested -= OnCoreNewWindowRequested;
                _core.NavigationCompleted -= OnCoreNavigationCompleted;
                _core.ProcessFailed -= OnCoreProcessFailed;
            }
        }

        private void OnCoreNavigationStarting(object? sender, CoreWebView2NavigationStartingEventArgs e)
        {
            string uri = e.Uri ?? string.Empty;
            if (string.Equals(uri, "about:blank", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            if (_allowedHostPrefix is not null &&
                uri.StartsWith(_allowedHostPrefix, StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            // Block drag-and-drop file:// or external navigations that would replace the workbook UI.
            e.Cancel = true;
        }

        private void OnCoreNewWindowRequested(object? sender, CoreWebView2NewWindowRequestedEventArgs e)
        {
            e.Handled = true;
        }

        private void OnCoreWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            WebMessageReceived?.Invoke(e.WebMessageAsJson);
        }

        private void OnCoreNavigationCompleted(object? sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            if (e.IsSuccess) return;

            string message = string.Create(
                CultureInfo.InvariantCulture,
                $"WebView2 failed to load RSpreadsheet host page (WebErrorStatus={e.WebErrorStatus}).");
            NavigationFailed?.Invoke(e.WebErrorStatus.ToString(), message);
        }

        private void OnCoreProcessFailed(object? sender, CoreWebView2ProcessFailedEventArgs e)
        {
            string message = $"WebView2 process failed ({e.ProcessFailedKind}, reason={e.Reason}).";
            ProcessFailed?.Invoke(e.ProcessFailedKind.ToString(), message);
        }
    }

    #endregion

    #region Internal DTOs

    private sealed class ExportXlsxResponse
    {
        [JsonPropertyName("base64")]
        public string? Base64 { get; init; }

        [JsonPropertyName("byteLength")]
        public long ByteLength { get; init; }
    }

    private sealed class ExportCsvResponse
    {
        [JsonPropertyName("csv")]
        public string? Csv { get; init; }

        [JsonPropertyName("byteLength")]
        public long ByteLength { get; init; }
    }

    private sealed class BoolChangedResponse
    {
        [JsonPropertyName("changed")]
        public bool Changed { get; init; }
    }

    private sealed class AddSheetResponse
    {
        [JsonPropertyName("sheetIndex")]
        public int SheetIndex { get; init; }

        [JsonPropertyName("activeSheetIndex")]
        public int ActiveSheetIndex { get; init; }
    }

    private sealed class ReadyPayload
    {
        [JsonPropertyName("backendKind")]
        public string? BackendKind { get; init; }

        [JsonPropertyName("hasWasm")]
        public bool HasWasm { get; init; }

        [JsonPropertyName("activeSheetIndex")]
        public int ActiveSheetIndex { get; init; }

        [JsonPropertyName("sheets")]
        public RSpreadsheetSheetInfo[]? Sheets { get; init; }
    }

    private sealed class HyperlinkPayload
    {
        public string? Target { get; set; }
        public string? Location { get; set; }
        public int SheetIndex { get; set; }
        public int Row { get; set; }
        public int Col { get; set; }
    }

    private sealed class SaveWarningPayload
    {
        [JsonPropertyName("warningId")]
        public string? WarningId { get; init; }

        [JsonPropertyName("report")]
        public RSpreadsheetUnsupportedContentReport? Report { get; init; }

        [JsonPropertyName("format")]
        public string? Format { get; init; }
    }

    private sealed class ExportEventPayload
    {
        [JsonPropertyName("format")]
        public string? Format { get; init; }

        [JsonPropertyName("base64")]
        public string? Base64 { get; init; }

        [JsonPropertyName("byteLength")]
        public int ByteLength { get; init; }

        [JsonPropertyName("saveAs")]
        public bool SaveAs { get; init; }

        [JsonPropertyName("unsupportedContent")]
        public RSpreadsheetUnsupportedContentReport? UnsupportedContent { get; init; }

        [JsonPropertyName("suggestedFileName")]
        public string? SuggestedFileName { get; init; }
    }

    private sealed class CellChangePayload
    {
        [JsonPropertyName("kind")]
        public string? Kind { get; init; }

        [JsonPropertyName("sheetIndex")]
        public int SheetIndex { get; init; }

        [JsonPropertyName("row")]
        public int? Row { get; init; }

        [JsonPropertyName("col")]
        public int? Col { get; init; }

        [JsonPropertyName("range")]
        public RSpreadsheetCellRange? Range { get; init; }

        [JsonPropertyName("input")]
        public string? Input { get; init; }

        [JsonPropertyName("snapshot")]
        public RSpreadsheetCellSnapshot? Snapshot { get; init; }
    }

    private sealed class SelectionChangePayload
    {
        [JsonPropertyName("activeCell")]
        public RSpreadsheetCellCoord? ActiveCell { get; init; }

        [JsonPropertyName("primaryRange")]
        public RSpreadsheetCellRange? PrimaryRange { get; init; }

        [JsonPropertyName("extraRanges")]
        public RSpreadsheetCellRange[]? ExtraRanges { get; init; }

        [JsonPropertyName("addressLabel")]
        public string? AddressLabel { get; init; }

        [JsonPropertyName("sheetIndex")]
        public int SheetIndex { get; init; }

        [JsonPropertyName("sheetName")]
        public string? SheetName { get; init; }
    }

    private sealed class SheetChangePayload
    {
        [JsonPropertyName("kind")]
        public string? Kind { get; init; }

        [JsonPropertyName("activeSheetIndex")]
        public int ActiveSheetIndex { get; init; }

        [JsonPropertyName("sheets")]
        public RSpreadsheetSheetInfo[]? Sheets { get; init; }
    }

    private sealed class CollabStatePayload
    {
        [JsonPropertyName("state")]
        public string? State { get; init; }

        [JsonPropertyName("peerCount")]
        public int PeerCount { get; init; }

        [JsonPropertyName("errorMessage")]
        public string? ErrorMessage { get; init; }
    }

    private sealed class ErrorPayload
    {
        [JsonPropertyName("source")]
        public string? Source { get; init; }

        [JsonPropertyName("code")]
        public string? Code { get; init; }

        [JsonPropertyName("message")]
        public string? Message { get; init; }

        [JsonPropertyName("retryable")]
        public bool Retryable { get; init; }

        [JsonPropertyName("rejectedCount")]
        public int RejectedCount { get; init; }

        [JsonPropertyName("localChangeUnsynced")]
        public bool LocalChangeUnsynced { get; init; }
    }

    #endregion
}
