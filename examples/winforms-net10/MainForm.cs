using RSpreadsheet.WinForms;

namespace RSpreadsheetSample;

public sealed class MainForm : Form
{
    private readonly RSpreadsheetControl _spreadsheet;
    private readonly ToolStrip _toolStrip;
    private readonly StatusStrip _statusStrip;
    private readonly ToolStripStatusLabel _statusMessage;
    private readonly ToolStripStatusLabel _selectionLabel;
    private readonly ToolStripStatusLabel _collabLabel;
    private readonly ToolStripButton _themeButton;
    private readonly ToolStripButton _collabButton;

    private bool _collabConnected;

    public MainForm()
    {
        Text = "RSpreadsheet.WinForms — .NET Sample";
        Width = 1200;
        Height = 760;
        StartPosition = FormStartPosition.CenterScreen;

        _spreadsheet = new RSpreadsheetControl
        {
            Dock = DockStyle.Fill,
            Theme = RSpreadsheetTheme.Light,
            DisplayMode = RSpreadsheetDisplayMode.Sheet,
            Culture = "vi-VN",
            CompactToolbar = false,
            ShowFormulaBar = true,
            ShowToolbar = true,
            ShowSheetTabs = true,
            ShowStatusBar = true,
        };

        _toolStrip = new ToolStrip { GripStyle = ToolStripGripStyle.Hidden };
        var openBtn = new ToolStripButton("Mở tệp (.xlsx/.xls/.csv)");
        var saveXlsxBtn = new ToolStripButton("Lưu .xlsx");
        var exportCsvBtn = new ToolStripButton("Xuất .csv");
        var pdfBtn = new ToolStripButton("Xuất PDF Vector");
        var printBtn = new ToolStripButton("In...");
        var undoBtn = new ToolStripButton("Hoàn tác");
        var redoBtn = new ToolStripButton("Làm lại");
        _themeButton = new ToolStripButton("Chế độ Tối");
        _collabButton = new ToolStripButton("Kết nối LAN...");

        openBtn.Click += async (_, _) => await OpenFileAsync();
        saveXlsxBtn.Click += async (_, _) => await SaveXlsxAsync();
        exportCsvBtn.Click += async (_, _) => await ExportCsvAsync();
        pdfBtn.Click += async (_, _) => await ExportPdfAsync();
        printBtn.Click += async (_, _) => await ShowPrintDialogAsync();
        undoBtn.Click += async (_, _) => await RunSafeAsync(async () => _ = await _spreadsheet.UndoAsync());
        redoBtn.Click += async (_, _) => await RunSafeAsync(async () => _ = await _spreadsheet.RedoAsync());
        _themeButton.Click += (_, _) => ToggleTheme();
        _collabButton.Click += async (_, _) => await ToggleCollabAsync();

        _toolStrip.Items.AddRange(
        [
            openBtn,
            saveXlsxBtn,
            exportCsvBtn,
            new ToolStripSeparator(),
            pdfBtn,
            printBtn,
            new ToolStripSeparator(),
            undoBtn,
            redoBtn,
            new ToolStripSeparator(),
            _themeButton,
            _collabButton,
        ]);

        _statusStrip = new StatusStrip();
        _statusMessage = new ToolStripStatusLabel("Đang khởi tạo WebView2 + WASM...")
        {
            Spring = true,
            TextAlign = ContentAlignment.MiddleLeft,
        };
        _selectionLabel = new ToolStripStatusLabel("A1") { AutoSize = true };
        _collabLabel = new ToolStripStatusLabel("LAN: Chưa kết nối") { AutoSize = true };
        _statusStrip.Items.AddRange([_statusMessage, _selectionLabel, _collabLabel]);

        _spreadsheet.Ready += OnSpreadsheetReady;
        _spreadsheet.SelectionChanged += OnSelectionChanged;
        _spreadsheet.CellChanged += OnCellChanged;
        _spreadsheet.CollabStateChanged += OnCollabStateChanged;
        _spreadsheet.ErrorOccurred += OnErrorOccurred;

        Controls.Add(_spreadsheet);
        Controls.Add(_toolStrip);
        Controls.Add(_statusStrip);

        Shown += async (_, _) => await InitializeSpreadsheetAsync();
    }

    private async Task InitializeSpreadsheetAsync()
    {
        await RunSafeAsync(async () =>
        {
            await _spreadsheet.EnsureInitializedAsync();
            await SeedSampleDataAsync();
        });
    }

    private async Task SeedSampleDataAsync()
    {
        string[,] table =
        {
            { "Mã hạng mục", "Nội dung chi phí", "Đơn vị", "Số lượng", "Đơn giá", "Thành tiền" },
            { "CP-01", "Vật tư chính", "Gói", "3", "12500000", "=D2*E2" },
            { "CP-02", "Nhân công lắp đặt", "Công", "24", "650000", "=D3*E3" },
            { "CP-03", "Kiểm định thiết bị", "Đợt", "2", "4200000", "=D4*E4" },
            { "", "Tổng dự toán", "", "=SUM(D2:D4)", "", "=SUM(F2:F4)" },
        };

        for (int r = 0; r < table.GetLength(0); r++)
        {
            for (int c = 0; c < table.GetLength(1); c++)
            {
                string value = table[r, c];
                if (!string.IsNullOrEmpty(value))
                {
                    await _spreadsheet.SetCellInputAsync(0, r, c, value);
                }
            }
        }

        await _spreadsheet.SetCellInputAsync(0, 0, 7, "Tra cứu XLOOKUP");
        await _spreadsheet.SetCellInputAsync(0, 1, 7, "CP-02");
        await _spreadsheet.SetCellInputAsync(0, 1, 8, "=XLOOKUP(H2,A2:A4,F2:F4,0)");
    }

    private void OnSpreadsheetReady(object? sender, RSpreadsheetReadyEventArgs e)
    {
        string engineLabel = e.HasWasm ? "WASM (313 hàm Excel & Google Sheets)" : e.BackendKind;
        _statusMessage.Text = $"Sẵn sàng · Lõi: {engineLabel} · {e.Sheets.Count} trang tính";
    }

    private void OnSelectionChanged(object? sender, RSpreadsheetSelectionChangedEventArgs e)
    {
        _selectionLabel.Text = $"{e.SheetName}!{e.AddressLabel}";
    }

    private void OnCellChanged(object? sender, RSpreadsheetCellChangedEventArgs e)
    {
        if (e.Row.HasValue && e.Col.HasValue)
        {
            _statusMessage.Text = $"Đã cập nhật R{e.Row.Value + 1}C{e.Col.Value + 1} ({e.Kind})";
        }
    }

    private void OnCollabStateChanged(object? sender, RSpreadsheetCollabStateChangedEventArgs e)
    {
        _collabConnected = e.State is RSpreadsheetCollabState.Connected or RSpreadsheetCollabState.Reconnecting;
        _collabButton.Text = _collabConnected ? "Ngắt LAN" : "Kết nối LAN...";
        _collabLabel.Text = $"LAN: {e.State} ({e.PeerCount} đồng nghiệp)";
        if (!string.IsNullOrWhiteSpace(e.ErrorMessage))
        {
            _statusMessage.Text = $"LAN: {e.ErrorMessage}";
        }
    }

    private void OnErrorOccurred(object? sender, RSpreadsheetErrorEventArgs e)
    {
        _statusMessage.Text = $"Lỗi [{e.Source}]: {e.Message}";
    }

    private async Task OpenFileAsync()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Mở bảng tính",
            Filter = "Bảng tính (*.xlsx;*.xls;*.csv)|*.xlsx;*.xls;*.csv|Tất cả tệp (*.*)|*.*",
        };

        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        await RunSafeAsync(async () =>
        {
            await _spreadsheet.LoadFileAsync(dialog.FileName);
            _statusMessage.Text = $"Đã mở: {Path.GetFileName(dialog.FileName)}";
        });
    }

    private async Task SaveXlsxAsync()
    {
        using var dialog = new SaveFileDialog
        {
            Title = "Lưu bảng tính Excel (.xlsx)",
            Filter = "Excel Workbook (*.xlsx)|*.xlsx",
            FileName = "rspreadsheet-winforms.xlsx",
        };

        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        await RunSafeAsync(async () =>
        {
            byte[] bytes = await _spreadsheet.ExportXlsxBytesAsync();
            await File.WriteAllBytesAsync(dialog.FileName, bytes);
            _statusMessage.Text = $"Đã lưu {Path.GetFileName(dialog.FileName)} ({bytes.Length:N0} byte)";
        });
    }

    private async Task ExportCsvAsync()
    {
        using var dialog = new SaveFileDialog
        {
            Title = "Xuất CSV (UTF-8 BOM)",
            Filter = "CSV UTF-8 (*.csv)|*.csv",
            FileName = "rspreadsheet-winforms.csv",
        };

        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        await RunSafeAsync(async () =>
        {
            string csv = await _spreadsheet.ExportCsvAsync(sheetIndex: null, delimiter: ',', includeUtf8Bom: true);
            await File.WriteAllTextAsync(dialog.FileName, csv);
            _statusMessage.Text = $"Đã xuất CSV: {Path.GetFileName(dialog.FileName)}";
        });
    }

    private async Task ExportPdfAsync()
    {
        using var dialog = new SaveFileDialog
        {
            Title = "Xuất PDF Vector (nền giấy trắng)",
            Filter = "PDF Document (*.pdf)|*.pdf",
            FileName = "rspreadsheet-report.pdf",
        };

        if (dialog.ShowDialog(this) != DialogResult.OK)
        {
            return;
        }

        await RunSafeAsync(async () =>
        {
            var options = new RSpreadsheetPrintOptions
            {
                PaperSize = RSpreadsheetPaperSize.A4,
                Orientation = RSpreadsheetPrintOrientation.Landscape,
                FitMode = RSpreadsheetPrintFitMode.FitColumns,
                RepeatHeaderRows = 1,
                ShowGridlines = true,
                ForceLightTheme = true,
                WorkbookTitle = Text,
            };

            bool ok = await _spreadsheet.PrintToPdfAsync(dialog.FileName, options);
            _statusMessage.Text = ok
                ? $"Đã xuất PDF Vector: {Path.GetFileName(dialog.FileName)}"
                : "Xuất PDF không hoàn tất.";
        });
    }

    private async Task ShowPrintDialogAsync()
    {
        await RunSafeAsync(async () =>
        {
            await _spreadsheet.ShowPrintDialogAsync(new RSpreadsheetPrintOptions
            {
                PaperSize = RSpreadsheetPaperSize.A4,
                FitMode = RSpreadsheetPrintFitMode.FitColumns,
                ForceLightTheme = true,
            });
        });
    }

    private void ToggleTheme()
    {
        if (_spreadsheet.Theme == RSpreadsheetTheme.Dark)
        {
            _spreadsheet.Theme = RSpreadsheetTheme.Light;
            _themeButton.Text = "Chế độ Tối";
        }
        else
        {
            _spreadsheet.Theme = RSpreadsheetTheme.Dark;
            _themeButton.Text = "Chế độ Sáng";
        }
    }

    private async Task ToggleCollabAsync()
    {
        if (_collabConnected)
        {
            await RunSafeAsync(() => _spreadsheet.DisconnectCollabAsync());
            return;
        }

        await RunSafeAsync(async () =>
        {
            // Kết nối tới rspreadsheet-server cục bộ (ví dụ: RSPREADSHEET_PIN=482910 rspreadsheet-server --port 8787 --room demo-lan)
            var options = new RSpreadsheetCollabOptions
            {
                EndpointUrl = "ws://127.0.0.1:8787/ws/demo-lan",
                RoomId = "demo-lan",
                DisplayName = Environment.UserName,
                AuthKind = RSpreadsheetCollabAuthKind.Pin,
                AuthToken = "482910",
                AutoReconnect = true,
            };

            await _spreadsheet.ConnectCollabAsync(options);
        });
    }

    private async Task RunSafeAsync(Func<Task> action)
    {
        try
        {
            await action();
        }
        catch (Exception ex)
        {
            _statusMessage.Text = $"Lỗi: {ex.Message}";
        }
    }
}
