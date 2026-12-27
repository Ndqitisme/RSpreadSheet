// A WinForms application that uses every part of the control. Usage: host <folder>
// Results go to <folder>/log.jsonl. Licensed under MIT OR Apache-2.0.
using System.Globalization;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using RSpreadsheet.WinForms;

namespace Host;

static class Program
{
    static string? ParseDebugCdpBrowserArgs(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        string trimmed = raw.Trim();
        const string prefix = "--remote-debugging-port=";
        if (!trimmed.StartsWith(prefix, StringComparison.Ordinal)) return null;
        string portText = trimmed[prefix.Length..];
        if (portText.Length == 0 || portText[0] == '0') return null;
        foreach (char c in portText)
        {
            if (c < '0' || c > '9') return null;
        }
        if (!ushort.TryParse(portText, NumberStyles.None, CultureInfo.InvariantCulture, out ushort port) || port == 0)
        {
            return null;
        }
        return $"{prefix}{port.ToString(CultureInfo.InvariantCulture)}";
    }

    [STAThread]
    static void Main(string[] args)
    {
        string dir = args[0];
        var gate = new object();
        void Log(string name, object? value)
        {
            lock (gate) File.AppendAllText(Path.Combine(dir, "log.jsonl"), JsonSerializer.Serialize(new { name, value }) + "\n");
        }

        // WebView2 Runtime ignores WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS when running elevated
        // (e.g. GitHub Actions windows-latest runneradmin), and SpecialFolder.LocalApplicationData
        // ignores the LOCALAPPDATA env override, so configure both programmatically here.
        string? cdpArgs = ParseDebugCdpBrowserArgs(Environment.GetEnvironmentVariable("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"));
        CoreWebView2EnvironmentOptions? options = cdpArgs is null
            ? null
            : new CoreWebView2EnvironmentOptions { AdditionalBrowserArguments = cdpArgs };
        SharedWebViewEnvironment.Configure(
            userDataFolder: Path.Combine(dir, "WebView2"),
            options: options);

        ApplicationConfiguration.Initialize();
        var form = new Form { Width = 1100, Height = 700 };
        var sheet = new RSpreadsheetControl { Dock = DockStyle.Fill, Culture = "vi-VN" };
        form.Controls.Add(sheet);
        sheet.CellChanged += (_, e) => Log("changed", e.Kind);
        sheet.SelectionChanged += (_, e) => Log("selected", e.AddressLabel);
        sheet.HyperlinkOpening += (_, e) =>
        {
            Log("link", e.Target);
            e.Cancel = true;
        };
        sheet.ErrorOccurred += (_, e) => Log("error", e.Message);

        form.Shown += async (_, _) =>
        {
            try
            {
                await sheet.EnsureInitializedAsync();
                await sheet.SetCellInputAsync(0, 0, 0, "21");
                await sheet.SetCellInputAsync(0, 1, 0, "=SUM(A1:A1)*2");
                Log("formula", (await sheet.GetCellSnapshotAsync(0, 1, 0)).DisplayText);
                byte[] saved = await sheet.ExportXlsxBytesAsync();
                await sheet.LoadBytesAsync(saved, "book.xlsx", recalculate: true);
                Log("reopened", (await sheet.GetCellSnapshotAsync(0, 1, 0)).Formula);
                await sheet.SetCellInputAsync(0, 2, 0, "x");
                Log("undo", await sheet.UndoAsync());
                Log("undone", (await sheet.GetCellSnapshotAsync(0, 2, 0)).DisplayText);
                Log("pdf", await sheet.PrintToPdfAsync(Path.Combine(dir, "out.pdf")));
                sheet.ReadOnly = true;
                sheet.Theme = RSpreadsheetTheme.Dark;
                await Task.Delay(200);
                sheet.ReadOnly = false;

                // A second control in the same process, closed while it is still starting.
                var other = new Form { Width = 600, Height = 400 };
                other.Controls.Add(new RSpreadsheetControl { Dock = DockStyle.Fill });
                other.Show();
                await Task.Delay(50);
                other.Close();
                Log("ready", true);
            }
            catch (Exception ex)
            {
                Log("exception", ex.ToString());
            }
        };
        Application.Run(form);
    }
}
