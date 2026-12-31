using System.Collections.Concurrent;
using System.Drawing;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using Xunit;

namespace RSpreadsheet.WinForms.Tests;

public sealed class RSpreadsheetControlTests
{
    private static void RunOnStaThread(Action action)
    {
        Exception? captured = null;
        var thread = new Thread(() =>
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                captured = ex;
            }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        thread.Join();

        if (captured is not null)
        {
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(captured).Throw();
        }
    }

    private static Task RunOnWinFormsStaAsync(Func<System.Windows.Forms.Form, Task> body)
    {
        var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            using var form = new System.Windows.Forms.Form
            {
                ShowInTaskbar = false,
                Opacity = 0,
                WindowState = System.Windows.Forms.FormWindowState.Minimized,
            };
            form.Load += async (_, _) =>
            {
                try
                {
                    await body(form);
                    tcs.TrySetResult(true);
                }
                catch (Exception ex)
                {
                    tcs.TrySetException(ex);
                }
                finally
                {
                    form.Close();
                }
            };
            System.Windows.Forms.Application.Run(form);
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return tcs.Task.ContinueWith(t =>
        {
            thread.Join(TimeSpan.FromSeconds(5));
            t.GetAwaiter().GetResult();
        }, TaskScheduler.Default);
    }

    private sealed class FakeBridgeRuntime : IWebView2BridgeRuntime
    {
        public event Action<string>? WebMessageReceived;
        public event Action<string, string>? NavigationFailed;
        public event Action<string, string>? ProcessFailed;

        public ConcurrentQueue<(string Method, JsonElement Params, string RequestId)> ReceivedRequests { get; } = new();
        public ConcurrentQueue<(string Op, int ThreadId, ApartmentState Apt)> ThreadCalls { get; } = new();
        public Func<string, string, JsonElement, Task>? OnRequestAsync { get; set; }
        public Func<string, RSpreadsheetPrintOptions, CancellationToken, Task<bool>>? OnPrintToPdfAsync { get; set; }
        public Action? OnShowPrintUI { get; set; }
        public Action? OnNavigate { get; set; }
        public Action? OnDetachEvents { get; set; }
        public int DetachCount { get; private set; }
        public int InitializeCount { get; private set; }

        public Task InitializeAsync(RSpreadsheetAssetManifest manifest, CancellationToken cancellationToken)
        {
            InitializeCount++;
            ThreadCalls.Enqueue(("InitializeAsync", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
            return Task.CompletedTask;
        }

        public ISharedBufferHost CreateSharedBufferHost(IUiThreadInvoker uiInvoker)
        {
            ThreadCalls.Enqueue(("CreateSharedBufferHost", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
            return new NullSharedBufferHost();
        }

        public void Navigate(string entryUrl)
        {
            ThreadCalls.Enqueue(("Navigate", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
            if (OnNavigate is not null)
            {
                OnNavigate();
                return;
            }

            EmitReady();
        }

        public void PostWebMessageAsJson(string json)
        {
            ThreadCalls.Enqueue(("PostWebMessageAsJson", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
            using JsonDocument doc = JsonDocument.Parse(json);
            string reqId = doc.RootElement.GetProperty("requestId").GetString()!;
            string method = doc.RootElement.GetProperty("method").GetString()!;
            JsonElement parameters = doc.RootElement.TryGetProperty("params", out JsonElement p)
                ? p.Clone()
                : default;

            ReceivedRequests.Enqueue((method, parameters, reqId));

            if (OnRequestAsync is not null)
            {
                _ = OnRequestAsync(reqId, method, parameters);
            }
            else
            {
                RespondOk(reqId, new { activeSheetIndex = 0 });
            }
        }

        public async Task<bool> PrintToPdfAsync(string fullPdfPath, RSpreadsheetPrintOptions options, CancellationToken cancellationToken)
        {
            ThreadCalls.Enqueue(("PrintToPdfAsync", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
            if (OnPrintToPdfAsync is not null)
            {
                return await OnPrintToPdfAsync(fullPdfPath, options, cancellationToken);
            }

            return true;
        }

        public void ShowPrintUI()
        {
            ThreadCalls.Enqueue(("ShowPrintUI", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
            OnShowPrintUI?.Invoke();
        }

        public void DetachEvents()
        {
            DetachCount++;
            ThreadCalls.Enqueue(("DetachEvents", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
            OnDetachEvents?.Invoke();
        }

        public void EmitReady(int activeSheetIndex = 0, int sheetCount = 3)
        {
            var sheets = Enumerable.Range(0, sheetCount)
                .Select(i => new { id = i + 1, index = i, name = $"Sheet{i + 1}" })
                .ToArray();
            EmitEvent("ready", new { backendKind = "standalone-light", hasWasm = false, activeSheetIndex, sheets });
        }

        public void EmitEvent(string eventName, object payload)
        {
            string json = JsonSerializer.Serialize(new { type = "event", @event = eventName, payload });
            WebMessageReceived?.Invoke(json);
        }

        public void EmitNavigationFailed(string code, string message) => NavigationFailed?.Invoke(code, message);
        public void EmitProcessFailed(string code, string message) => ProcessFailed?.Invoke(code, message);

        public void RespondOk(string requestId, object? result = null)
        {
            string json = JsonSerializer.Serialize(new { type = "response", requestId, ok = true, result });
            WebMessageReceived?.Invoke(json);
        }

        public void RespondError(string requestId, string code, string message)
        {
            string json = JsonSerializer.Serialize(new
            {
                type = "response",
                requestId,
                ok = false,
                error = new { code, message, source = "bridge", retryable = false },
            });
            WebMessageReceived?.Invoke(json);
        }

        private sealed class NullSharedBufferHost : ISharedBufferHost
        {
            public ISharedBufferHandle CreateBuffer(ulong size) => new MemHandle(size);
            public void PostBufferToScript(ISharedBufferHandle buffer, CoreWebView2SharedBufferAccess access, string additionalDataJson) { }

            private sealed class MemHandle(ulong size) : ISharedBufferHandle
            {
                public ulong Size { get; } = size;
                public Stream OpenStream() => new MemoryStream(new byte[checked((int)Size)], writable: true);
                public void Close() { }
                public void Dispose() { }
            }
        }
    }

    [Fact]
    public void Control_AllowsConfiguringAllPropertiesBeforeWebView2Initialization()
    {
        RunOnStaThread(() =>
        {
            using var control = new RSpreadsheetControl();

            Assert.False(control.IsInitialized);
            Assert.Equal(RSpreadsheetTheme.Light, control.Theme);
            Assert.Equal("vi-VN", control.Culture);
            Assert.False(control.ReadOnly);
            Assert.True(control.ShowFormulaBar);
            Assert.True(control.ShowToolbar);
            Assert.True(control.ShowSheetTabs);
            Assert.True(control.ShowStatusBar);
            Assert.Equal(0, control.ActiveSheetIndex);

            control.Theme = RSpreadsheetTheme.Dark;
            Assert.Equal(Color.FromArgb(0x22, 0x1F, 0x1C), control.BackColor);

            control.Theme = RSpreadsheetTheme.Light;
            Assert.Equal(Color.FromArgb(0xFA, 0xF8, 0xF5), control.BackColor);

            control.DisplayMode = RSpreadsheetDisplayMode.Table;
            control.Culture = "en-US";
            control.ReadOnly = true;
            control.ShowFormulaBar = false;
            control.ShowToolbar = false;
            control.CompactToolbar = true;
            Assert.False(control.IsShareLan);
            control.IsShareLan = true;
            control.ShowSheetTabs = false;
            control.ShowStatusBar = false;
            control.ActiveSheetIndex = 2;
            control.BridgeTimeout = TimeSpan.FromSeconds(15);
            control.MaxTransferBytes = 10 * 1024 * 1024;
            control.AssetDirectory = @"C:\CustomAssets\wwwroot";

            Assert.Equal(RSpreadsheetDisplayMode.Table, control.DisplayMode);
            Assert.Equal("en-US", control.Culture);
            Assert.True(control.ReadOnly);
            Assert.False(control.ShowFormulaBar);
            Assert.False(control.ShowToolbar);
            Assert.True(control.CompactToolbar);
            Assert.True(control.IsShareLan);
            Assert.False(control.ShowSheetTabs);
            Assert.False(control.ShowStatusBar);
            Assert.Equal(2, control.ActiveSheetIndex);
            Assert.Equal(TimeSpan.FromSeconds(15), control.BridgeTimeout);
            Assert.Equal(10 * 1024 * 1024, control.MaxTransferBytes);
            Assert.Equal(@"C:\CustomAssets\wwwroot", control.AssetDirectory);
        });
    }

    [Fact]
    public void Control_RejectsInvalidPropertyValuesBeforeInitialization()
    {
        RunOnStaThread(() =>
        {
            using var control = new RSpreadsheetControl();

            Assert.Throws<ArgumentException>(() => control.Culture = "");
            Assert.Throws<ArgumentException>(() => control.Culture = "   ");
            Assert.Throws<ArgumentOutOfRangeException>(() => control.ActiveSheetIndex = -1);
            Assert.Throws<ArgumentOutOfRangeException>(() => control.BridgeTimeout = TimeSpan.Zero);
            Assert.Throws<ArgumentOutOfRangeException>(() => control.BridgeTimeout = TimeSpan.FromSeconds(-1));
            Assert.Throws<ArgumentOutOfRangeException>(() => control.MaxTransferBytes = 0);
            Assert.Throws<ArgumentOutOfRangeException>(() => control.MaxTransferBytes = -100);
        });
    }

    [Fact]
    public void Control_DisposeBeforeInitializationIsIdempotentAndBlocksFurtherAsyncCalls()
    {
        RunOnStaThread(() =>
        {
            var control = new RSpreadsheetControl();
            control.Dispose();
            control.Dispose(); // Must be safe to call twice

            Assert.False(control.IsInitialized);
            Assert.Throws<ObjectDisposedException>(() => control.EnsureInitializedAsync().GetAwaiter().GetResult());
            Assert.Throws<ObjectDisposedException>(() => control.LoadBytesAsync(new byte[] { 1, 2 }).GetAwaiter().GetResult());
            Assert.Throws<ObjectDisposedException>(() => control.UndoAsync().GetAwaiter().GetResult());
            Assert.Throws<ObjectDisposedException>(() => control.DisconnectCollabAsync().GetAwaiter().GetResult());
        });
    }

    [Fact]
    public void Control_ValidatesArgumentsBeforeWebView2Initialization()
    {
        RunOnStaThread(() =>
        {
            using var control = new RSpreadsheetControl { MaxTransferBytes = 64 };

            Assert.Throws<FileNotFoundException>(() =>
                control.LoadFileAsync(Path.Combine(Path.GetTempPath(), $"missing-{Guid.NewGuid():N}.xlsx")).GetAwaiter().GetResult());

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                control.LoadBytesAsync(new byte[65], "oversized.xlsx").GetAwaiter().GetResult());

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                control.SetCellInputAsync(-1, 0, 0, "hello").GetAwaiter().GetResult());

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                control.GetCellSnapshotAsync(0, -1, 0).GetAwaiter().GetResult());

            Assert.Throws<ArgumentOutOfRangeException>(() =>
                control.PrintToPdfAsync("out.pdf", new RSpreadsheetPrintOptions { ScaleFactor = 0 }).GetAwaiter().GetResult());

            Assert.Throws<ArgumentException>(() =>
                control.ConnectCollabAsync(new RSpreadsheetCollabOptions { EndpointUrl = "http://invalid", RoomId = "r", DisplayName = "u" }).GetAwaiter().GetResult());
        });
    }

    [Fact]
    public void Control_ThemeAutoResolvesDarkAndLightBackgroundColors()
    {
        Assert.Equal(Color.FromArgb(0x22, 0x1F, 0x1C), RSpreadsheetControl.ResolveEffectiveBackgroundColor(RSpreadsheetTheme.Auto, systemPrefersDark: true));
        Assert.Equal(Color.FromArgb(0xFA, 0xF8, 0xF5), RSpreadsheetControl.ResolveEffectiveBackgroundColor(RSpreadsheetTheme.Auto, systemPrefersDark: false));
        Assert.Equal(Color.FromArgb(0x22, 0x1F, 0x1C), RSpreadsheetControl.ResolveEffectiveBackgroundColor(RSpreadsheetTheme.Dark, systemPrefersDark: false));
        Assert.Equal(Color.FromArgb(0xFA, 0xF8, 0xF5), RSpreadsheetControl.ResolveEffectiveBackgroundColor(RSpreadsheetTheme.Light, systemPrefersDark: true));
    }

    [Fact]
    public async Task EnsureInitializedAsync_RetriesCleanlyAfterApplyConfigFailureWithoutDuplicateHandlers()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            int applyConfigAttempts = 0;
            runtime.OnRequestAsync = (reqId, method, _) =>
            {
                if (method == "applyConfig" && Interlocked.Increment(ref applyConfigAttempts) == 1)
                {
                    runtime.RespondError(reqId, "INIT_CONFIG_FAIL", "Simulated initial config failure");
                    return Task.CompletedTask;
                }

                runtime.RespondOk(reqId, new { activeSheetIndex = 0 });
                return Task.CompletedTask;
            };

            using var control = new RSpreadsheetControl(runtime);
            form.Controls.Add(control);

            int readyCount = 0;
            int cellChangedCount = 0;
            control.Ready += (_, _) => Interlocked.Increment(ref readyCount);
            control.CellChanged += (_, _) => Interlocked.Increment(ref cellChangedCount);

            // Attempt 1 fails during ApplyCurrentConfigAsync -> must NOT mark initialized or fire Ready
            await Assert.ThrowsAsync<RSpreadsheetBridgeException>(() => control.EnsureInitializedAsync());
            Assert.False(control.IsInitialized);
            Assert.Equal(0, readyCount);
            Assert.True(runtime.DetachCount >= 1);

            // Attempt 2 succeeds cleanly
            await control.EnsureInitializedAsync();
            Assert.True(control.IsInitialized);
            Assert.Equal(1, readyCount);

            // Emit one cell change event -> must fire exactly ONCE (no duplicated WebMessageReceived handlers)
            runtime.EmitEvent("rs-cell-change", new { kind = "cell-input", sheetIndex = 0, row = 0, col = 0, input = "42" });
            Assert.Equal(1, cellChangedCount);
        });
    }

    [Fact]
    public async Task EnsureInitializedAsync_PreservesPreInitActiveSheetIndexAndDecouplesFromRegularApplyConfig()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            var applyConfigPayloads = new List<JsonElement>();
            runtime.OnRequestAsync = (reqId, method, parameters) =>
            {
                if (method == "applyConfig")
                {
                    applyConfigPayloads.Add(parameters.Clone());
                    int idx = parameters.TryGetProperty("activeSheetIndex", out JsonElement p) ? p.GetInt32() : 2;
                    runtime.RespondOk(reqId, new { activeSheetIndex = idx });
                }
                else
                {
                    runtime.RespondOk(reqId, new { activeSheetIndex = 2 });
                }

                return Task.CompletedTask;
            };

            using var control = new RSpreadsheetControl(runtime)
            {
                ActiveSheetIndex = 2,
                MaxTransferBytes = 12 * 1024 * 1024,
            };
            form.Controls.Add(control);

            // Fake runtime emits ready with activeSheetIndex=0, but pre-init ActiveSheetIndex=2 must NOT be clobbered
            await control.EnsureInitializedAsync();

            Assert.Equal(2, control.ActiveSheetIndex);
            Assert.Single(applyConfigPayloads);
            Assert.True(applyConfigPayloads[0].TryGetProperty("activeSheetIndex", out JsonElement initialIdx));
            Assert.Equal(2, initialIdx.GetInt32());
            Assert.Equal(12 * 1024 * 1024, applyConfigPayloads[0].GetProperty("maxTransferBytes").GetInt32());

            // Subsequent property updates must NOT send activeSheetIndex (prevents snapping back sheets on race)
            control.Theme = RSpreadsheetTheme.Dark;
            control.MaxTransferBytes = 8 * 1024 * 1024;
            await Task.Delay(50);

            Assert.True(applyConfigPayloads.Count >= 3);
            Assert.False(applyConfigPayloads[1].TryGetProperty("activeSheetIndex", out _));
            Assert.Equal("dark", applyConfigPayloads[1].GetProperty("theme").GetString());
            Assert.False(applyConfigPayloads[2].TryGetProperty("activeSheetIndex", out _));
            Assert.Equal(8 * 1024 * 1024, applyConfigPayloads[2].GetProperty("maxTransferBytes").GetInt32());
        });
    }

    [Fact]
    public async Task ConnectCollabAsync_SerializesConcurrentCallsAndSendsBestEffortDisconnectOnCancel()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            int inFlightConnects = 0;
            int maxObservedConcurrent = 0;
            int disconnectSent = 0;
            var firstConnectStarted = new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
            var releaseFirstConnect = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);

            runtime.OnRequestAsync = async (reqId, method, _) =>
            {
                if (method == "connectCollab")
                {
                    int current = Interlocked.Increment(ref inFlightConnects);
                    maxObservedConcurrent = Math.Max(maxObservedConcurrent, current);
                    try
                    {
                        if (firstConnectStarted.TrySetResult(reqId))
                        {
                            await releaseFirstConnect.Task;
                        }
                        else
                        {
                            await Task.Delay(20);
                        }
                    }
                    finally
                    {
                        Interlocked.Decrement(ref inFlightConnects);
                    }

                    runtime.RespondOk(reqId, new { state = "connected", peerCount = 1 });
                }
                else if (method == "disconnectCollab")
                {
                    Interlocked.Increment(ref disconnectSent);
                    runtime.RespondOk(reqId, new { state = "disconnected" });
                }
                else
                {
                    runtime.RespondOk(reqId, new { activeSheetIndex = 0 });
                }
            };

            using var control = new RSpreadsheetControl(runtime);
            form.Controls.Add(control);
            await control.EnsureInitializedAsync();

            var opts = new RSpreadsheetCollabOptions
            {
                EndpointUrl = "ws://127.0.0.1:9999/ws",
                RoomId = "room-1",
                DisplayName = "Tester",
                HandshakeTimeoutMs = 2000,
            };

            // 1. Concurrent non-cancelled ConnectCollabAsync calls must serialize (maxObservedConcurrent == 1)
            Task firstConnect = control.ConnectCollabAsync(opts);
            _ = await firstConnectStarted.Task.WaitAsync(TimeSpan.FromSeconds(5));

            Task secondConnect = control.ConnectCollabAsync(opts);
            await Task.Delay(40);
            Assert.Equal(1, maxObservedConcurrent);

            releaseFirstConnect.TrySetResult(true);
            await Task.WhenAll(firstConnect, secondConnect);
            Assert.Equal(1, maxObservedConcurrent);

            // 2. Cancelling an in-flight ConnectCollabAsync triggers best-effort disconnectCollab
            var stuckConnectStarted = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            var releaseStuck = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            runtime.OnRequestAsync = async (reqId, method, _) =>
            {
                if (method == "connectCollab")
                {
                    stuckConnectStarted.TrySetResult(true);
                    await releaseStuck.Task;
                    runtime.RespondOk(reqId, new { state = "connected", peerCount = 0 });
                }
                else if (method == "disconnectCollab")
                {
                    Interlocked.Increment(ref disconnectSent);
                    releaseStuck.TrySetResult(true);
                    runtime.RespondOk(reqId, new { state = "disconnected" });
                }
                else
                {
                    runtime.RespondOk(reqId, new { activeSheetIndex = 0 });
                }
            };

            using var cancelThird = new CancellationTokenSource();
            Task thirdConnect = control.ConnectCollabAsync(opts, cancelThird.Token);
            await stuckConnectStarted.Task.WaitAsync(TimeSpan.FromSeconds(5));
            cancelThird.Cancel();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => thirdConnect);
            Assert.True(Volatile.Read(ref disconnectSent) >= 1, "Expected best-effort disconnectCollab after cancelled connect.");
        });
    }

    [Fact]
    public async Task PrintOperations_SerializePdfAndCleanUpOnShowPrintDialogError()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            var eventLog = new ConcurrentQueue<string>();
            JsonElement? dialogPreparePayload = null;
            int activePrints = 0;
            int maxConcurrentPrints = 0;

            runtime.OnRequestAsync = (reqId, method, parameters) =>
            {
                eventLog.Enqueue(method);
                if (method == "preparePrintDocument" &&
                    parameters.TryGetProperty("autoCleanupAfterPrint", out JsonElement autoClean) &&
                    autoClean.GetBoolean())
                {
                    dialogPreparePayload = parameters.Clone();
                }

                runtime.RespondOk(reqId, new { ready = true, cleaned = true, activeSheetIndex = 0 });
                return Task.CompletedTask;
            };

            runtime.OnPrintToPdfAsync = async (_, _, _) =>
            {
                int current = Interlocked.Increment(ref activePrints);
                maxConcurrentPrints = Math.Max(maxConcurrentPrints, current);
                eventLog.Enqueue("PrintToPdfAsync");
                await Task.Delay(40);
                Interlocked.Decrement(ref activePrints);
                return true;
            };

            using var control = new RSpreadsheetControl(runtime);
            form.Controls.Add(control);
            await control.EnsureInitializedAsync();

            // Clear init applyConfig from log
            while (eventLog.TryDequeue(out _)) { }

            string pdf1 = Path.Combine(Path.GetTempPath(), $"rs-test-1-{Guid.NewGuid():N}.pdf");
            string pdf2 = Path.Combine(Path.GetTempPath(), $"rs-test-2-{Guid.NewGuid():N}.pdf");

            // Concurrent PrintToPdfAsync calls must be serialized
            await Task.WhenAll(control.PrintToPdfAsync(pdf1), control.PrintToPdfAsync(pdf2));
            Assert.Equal(1, maxConcurrentPrints);
            Assert.Equal(
                ["preparePrintDocument", "PrintToPdfAsync", "cleanupPrintDocument", "preparePrintDocument", "PrintToPdfAsync", "cleanupPrintDocument"],
                eventLog.ToArray());

            // ShowPrintDialogAsync passes hideAppShellOnScreen: false and cleans up if ShowPrintUI throws
            while (eventLog.TryDequeue(out _)) { }
            runtime.OnShowPrintUI = () => throw new InvalidOperationException("Simulated print dialog failure");

            await Assert.ThrowsAsync<InvalidOperationException>(() => control.ShowPrintDialogAsync());
            Assert.NotNull(dialogPreparePayload);
            Assert.False(dialogPreparePayload!.Value.GetProperty("hideAppShellOnScreen").GetBoolean());
            Assert.Equal(["preparePrintDocument", "cleanupPrintDocument"], eventLog.ToArray());
        });
    }

    [Fact]
    public async Task UiThreadMarshaling_ProtectsBackgroundCallsAndSkipsEventsAfterDisposeOrWithoutHandle()
    {
        // 1. Without a created handle or SynchronizationContext, RaiseOnUiThread must NOT execute on a background MTA thread
        int backgroundExecuted = 0;
        RunOnStaThread(() =>
        {
            using var control = new RSpreadsheetControl();
            Assert.False(control.IsHandleCreated);
            Task.Run(() => control.RaiseOnUiThread(() => Interlocked.Increment(ref backgroundExecuted))).GetAwaiter().GetResult();
        });
        Assert.Equal(0, backgroundExecuted);

        // 2. With a real WinForms STA handle, background PrintToPdfAsync & PostWebMessageAsJson marshal onto the STA UI thread,
        //    and queued BeginInvoke events are skipped if control is disposed before execution.
        await RunOnWinFormsStaAsync(async form =>
        {
            int staThreadId = Environment.CurrentManagedThreadId;
            var runtime = new FakeBridgeRuntime();
            using var control = new RSpreadsheetControl(runtime);
            form.Controls.Add(control);
            await control.EnsureInitializedAsync();

            // Clear init calls, then invoke PrintToPdfAsync from a ThreadPool (MTA) thread
            while (runtime.ThreadCalls.TryDequeue(out _)) { }
            string pdf = Path.Combine(Path.GetTempPath(), $"rs-sta-{Guid.NewGuid():N}.pdf");
            bool printed = await Task.Run(() => control.PrintToPdfAsync(pdf));
            Assert.True(printed);
            Assert.NotEmpty(runtime.ThreadCalls);
            Assert.All(runtime.ThreadCalls, call =>
            {
                Assert.Equal(staThreadId, call.ThreadId);
                Assert.Equal(ApartmentState.STA, call.Apt);
            });

            // Verify RaiseOnUiThread from background thread runs on STA thread
            var eventThreadTcs = new TaskCompletionSource<(int ThreadId, ApartmentState Apt)>(TaskCreationOptions.RunContinuationsAsynchronously);
            _ = Task.Run(() => control.RaiseOnUiThread(() =>
                eventThreadTcs.TrySetResult((Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()))));
            var observed = await eventThreadTcs.Task.WaitAsync(TimeSpan.FromSeconds(5));
            Assert.Equal(staThreadId, observed.ThreadId);
            Assert.Equal(ApartmentState.STA, observed.Apt);

            // Verify BeginInvoke skips callback if control is disposed while callback is queued
            int postDisposeRuns = 0;
            var queuedFromBg = new ManualResetEventSlim();
            Task bgPost = Task.Run(() =>
            {
                control.RaiseOnUiThread(() => Interlocked.Increment(ref postDisposeRuns));
                queuedFromBg.Set();
            });
            queuedFromBg.Wait(TimeSpan.FromSeconds(5));
            control.Dispose();
            await bgPost;
            System.Windows.Forms.Application.DoEvents();
            Assert.Equal(0, postDisposeRuns);
        });
    }

    [Fact]
    public async Task CleanupBridgeResources_MarshalsDetachEventsToStaUiThreadOnBackgroundInitFailureOrCancel()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            int staThreadId = Environment.CurrentManagedThreadId;
            var runtime = new FakeBridgeRuntime();
            int applyConfigAttempts = 0;
            bool throwOnceOnDetach = true;

            runtime.OnDetachEvents = () =>
            {
                // Simulate COM error on second detach (the catch-block cleanup) to verify original error is preserved
                // and managed resources (_sharedBufferTransfer / _rpcChannel) are still cleaned up.
                if (runtime.DetachCount == 2 && throwOnceOnDetach)
                {
                    throwOnceOnDetach = false;
                    throw new InvalidOperationException("Simulated COM detach failure");
                }
            };

            runtime.OnRequestAsync = (reqId, method, parameters) =>
            {
                if (method == "applyConfig" && Interlocked.Increment(ref applyConfigAttempts) == 1)
                {
                    // Respond from a ThreadPool (MTA) thread so EnsureInitializedAsync's catch block runs on MTA
                    _ = Task.Run(() => runtime.RespondError(reqId, "INIT_CONFIG_FAIL", "Simulated MTA applyConfig failure"));
                    return Task.CompletedTask;
                }

                runtime.RespondOk(reqId, new { activeSheetIndex = 0 });
                return Task.CompletedTask;
            };

            using var control = new RSpreadsheetControl(runtime);
            form.Controls.Add(control);

            // 1. Background (MTA) EnsureInitializedAsync failing in applyConfig must run DetachEvents on STA UI thread
            var ex = await Assert.ThrowsAsync<RSpreadsheetBridgeException>(() =>
                Task.Run(() => control.EnsureInitializedAsync()));
            Assert.Equal("INIT_CONFIG_FAIL", ex.ErrorCode);
            Assert.False(control.IsInitialized);

            var detachCallsAfterConfigFail = runtime.ThreadCalls
                .Where(c => c.Op == "DetachEvents")
                .ToArray();
            Assert.True(detachCallsAfterConfigFail.Length >= 2);
            Assert.All(detachCallsAfterConfigFail, call =>
            {
                Assert.Equal(staThreadId, call.ThreadId);
                Assert.Equal(ApartmentState.STA, call.Apt);
            });

            // 2. Background (MTA) EnsureInitializedAsync cancelled while awaiting ready must also marshal DetachEvents to STA UI thread
            while (runtime.ThreadCalls.TryDequeue(out _)) { }
            var navStarted = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            runtime.OnNavigate = () => navStarted.TrySetResult(true);

            using var cts = new CancellationTokenSource();
            Task bgCancelledInit = Task.Run(() => control.EnsureInitializedAsync(cts.Token));
            await navStarted.Task.WaitAsync(TimeSpan.FromSeconds(5));
            cts.Cancel();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => bgCancelledInit);
            Assert.False(control.IsInitialized);

            var detachCallsAfterCancel = runtime.ThreadCalls
                .Where(c => c.Op == "DetachEvents")
                .ToArray();
            Assert.True(detachCallsAfterCancel.Length >= 2);
            Assert.All(detachCallsAfterCancel, call =>
            {
                Assert.Equal(staThreadId, call.ThreadId);
                Assert.Equal(ApartmentState.STA, call.Apt);
            });

            // 3. Subsequent retry succeeds cleanly with no duplicate event subscriptions
            runtime.OnNavigate = null;
            int cellChangedCount = 0;
            control.CellChanged += (_, _) => Interlocked.Increment(ref cellChangedCount);

            await Task.Run(() => control.EnsureInitializedAsync());
            Assert.True(control.IsInitialized);

            runtime.EmitEvent("rs-cell-change", new { kind = "cell-input", sheetIndex = 0, row = 0, col = 0, input = "ok" });
            Assert.Equal(1, cellChangedCount);
        });
    }

    [Fact]
    public async Task HyperlinkOpening_LetsTheApplicationOpenLinks_AndNeverStartsFiles()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            using var control = new RSpreadsheetControl(runtime);
            form.Controls.Add(control);
            await control.EnsureInitializedAsync();

            RSpreadsheetHyperlinkOpeningEventArgs? asked = null;
            var errors = new List<RSpreadsheetErrorEventArgs>();
            control.ErrorOccurred += (_, e) => errors.Add(e);
            void TakeOver(object? sender, RSpreadsheetHyperlinkOpeningEventArgs e)
            {
                asked = e;
                e.Cancel = true;
            }

            control.HyperlinkOpening += TakeOver;
            runtime.EmitEvent("rs-hyperlink-open", new { target = "https://example.com/", location = "top", sheetIndex = 1, row = 2, col = 3 });
            Assert.Equal(("https://example.com/", "top", 1, 2, 3), (asked!.Target, asked.Location, asked.SheetIndex, asked.Row, asked.Col));
            Assert.Empty(errors);

            control.HyperlinkOpening -= TakeOver;
            foreach (string file in new[] { @"C:\Windows\System32\calc.exe", "file:///C:/Windows/System32/calc.exe", "bao-cao.xlsx" })
            {
                runtime.EmitEvent("rs-hyperlink-open", new { target = file, sheetIndex = 0, row = 0, col = 0 });
            }

            Assert.Equal(3, errors.Count);
            Assert.All(errors, e => Assert.Equal("HYPERLINK_NOT_OPENED", e.Code));
        });
    }

    [Fact]
    public async Task Phase4_CultureZhCnAndViewerDisplayMode_KeepDefaultViVnAndSyncCleanlyToBridge()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            var applyConfigPayloads = new List<JsonElement>();
            runtime.OnRequestAsync = (reqId, method, parameters) =>
            {
                if (method == "applyConfig")
                {
                    applyConfigPayloads.Add(parameters.Clone());
                }

                runtime.RespondOk(reqId, new { activeSheetIndex = 0 });
                return Task.CompletedTask;
            };

            using var control = new RSpreadsheetControl(runtime);
            Assert.Equal("vi-VN", control.Culture);
            Assert.Equal(RSpreadsheetDisplayMode.Sheet, control.DisplayMode);

            control.Culture = "zh-CN";
            control.DisplayMode = RSpreadsheetDisplayMode.Viewer;
            Assert.Equal("zh-CN", control.Culture);
            Assert.Equal(RSpreadsheetDisplayMode.Viewer, control.DisplayMode);
            Assert.Equal("viewer", RSpreadsheetBridgeProtocol.ToProtocolDisplayMode(RSpreadsheetDisplayMode.Viewer));

            form.Controls.Add(control);
            await control.EnsureInitializedAsync();

            Assert.Single(applyConfigPayloads);
            Assert.Equal("zh-CN", applyConfigPayloads[0].GetProperty("culture").GetString());
            Assert.Equal("viewer", applyConfigPayloads[0].GetProperty("displayMode").GetString());
        });
    }

    [Fact]
    public async Task Bug6_SaveWarningEventAndGetUnsupportedContentAsync_ExposeStructuredReport()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            runtime.OnRequestAsync = (reqId, method, _) =>
            {
                if (method == "getUnsupportedContent")
                {
                    runtime.RespondOk(reqId, new
                    {
                        hasUnsupported = true,
                        protectedSheets = new[] { "Orders", "Summary" },
                        externalFormulaCount = 12,
                        externalFormulaSheets = new[] { "Orders" },
                        controlCount = 3,
                        controlSheets = new[] { "FormSheet" },
                        oleObjectCount = 2,
                        oleObjectSheets = new[] { "Attachments" },
                        unshiftedFormulaCount = 4,
                        unshiftedFormulaSheets = new[] { "Orders" },
                    });
                    return Task.CompletedTask;
                }

                runtime.RespondOk(reqId, new { activeSheetIndex = 0 });
                return Task.CompletedTask;
            };

            using var control = new RSpreadsheetControl(runtime);
            form.Controls.Add(control);
            await control.EnsureInitializedAsync();

            RSpreadsheetUnsupportedContentReport report = await control.GetUnsupportedContentAsync();
            Assert.True(report.HasUnsupported);
            Assert.Equal(new[] { "Orders", "Summary" }, report.ProtectedSheets);
            Assert.Equal(12, report.ExternalFormulaCount);
            Assert.Equal(new[] { "Orders" }, report.ExternalFormulaSheets);
            Assert.Equal(3, report.ControlCount);
            Assert.Equal(new[] { "FormSheet" }, report.ControlSheets);
            Assert.Equal(2, report.OleObjectCount);
            Assert.Equal(new[] { "Attachments" }, report.OleObjectSheets);
            Assert.Equal(4, report.UnshiftedFormulaCount);
            Assert.Equal(new[] { "Orders" }, report.UnshiftedFormulaSheets);

            RSpreadsheetSaveWarningEventArgs? received = null;
            control.SaveWarning += (_, e) =>
            {
                received = e;
                e.Cancel = true;
                e.SaveAsRequested = true;
            };

            runtime.EmitEvent("rs-save-warning", new
            {
                format = "xlsx",
                report = new
                {
                    hasUnsupported = true,
                    protectedSheets = new[] { "Orders" },
                    externalFormulaCount = 5,
                    externalFormulaSheets = new[] { "Orders" },
                    controlCount = 1,
                    controlSheets = new[] { "Orders" },
                    oleObjectCount = 0,
                    oleObjectSheets = Array.Empty<string>(),
                },
            });

            Assert.NotNull(received);
            Assert.IsAssignableFrom<System.ComponentModel.CancelEventArgs>(received);
            Assert.True(received!.Cancel);
            Assert.True(received.SaveAsRequested);
            Assert.Equal("xlsx", received.Format);
            Assert.True(received.Report.HasUnsupported);
            Assert.Equal(new[] { "Orders" }, received.Report.ProtectedSheets);
            Assert.Equal(5, received.Report.ExternalFormulaCount);
            Assert.Equal(1, received.Report.ControlCount);
            Assert.Equal(0, received.Report.OleObjectCount);
        });
    }

    [Fact]
    public async Task Loop4_SaveWarningRoundTrip_ExportXlsxBytesAsyncGuard_AndExportRequestedEvent()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            var resolvedDecisions = new List<(string WarningId, string Decision)>();
            byte[] sampleXlsx = new byte[] { 0x50, 0x4B, 0x03, 0x04, 0x14, 0x00 };

            runtime.OnRequestAsync = (reqId, method, parameters) =>
            {
                if (method == "resolveSaveWarning")
                {
                    resolvedDecisions.Add((
                        parameters.GetProperty("warningId").GetString() ?? "",
                        parameters.GetProperty("decision").GetString() ?? ""));
                    runtime.RespondOk(reqId, new { resolved = true });
                    return Task.CompletedTask;
                }

                if (method == "getUnsupportedContent")
                {
                    runtime.RespondOk(reqId, new
                    {
                        hasUnsupported = true,
                        controlCount = 2,
                        controlSheets = new[] { "FormSheet" },
                        oleObjectCount = 0,
                        oleObjectSheets = Array.Empty<string>(),
                        unshiftedFormulaCount = 1,
                        unshiftedFormulaSheets = new[] { "Sheet1" },
                    });
                    return Task.CompletedTask;
                }

                if (method == "exportXlsx")
                {
                    runtime.RespondOk(reqId, new
                    {
                        base64 = Convert.ToBase64String(sampleXlsx),
                        byteLength = sampleXlsx.Length,
                    });
                    return Task.CompletedTask;
                }

                runtime.RespondOk(reqId, new { activeSheetIndex = 0 });
                return Task.CompletedTask;
            };

            using var control = new RSpreadsheetControl(runtime);
            form.Controls.Add(control);
            await control.EnsureInitializedAsync();

            object sampleWarningPayload(string warningId) => new
            {
                warningId,
                format = "xlsx",
                report = new
                {
                    hasUnsupported = true,
                    controlCount = 1,
                    controlSheets = new[] { "FormSheet" },
                },
            };

            // 1. No SaveWarning subscriber -> resolves with "prompt" so built-in modal opens instead of silent cancel
            runtime.EmitEvent("rs-save-warning", sampleWarningPayload("warn-1"));
            Assert.Contains(("warn-1", "prompt"), resolvedDecisions);

            // 2. Subscriber sets Cancel = true -> resolves with "cancel"
            EventHandler<RSpreadsheetSaveWarningEventArgs> cancelHandler = (_, e) => e.Cancel = true;
            control.SaveWarning += cancelHandler;
            runtime.EmitEvent("rs-save-warning", sampleWarningPayload("warn-2"));
            Assert.Contains(("warn-2", "cancel"), resolvedDecisions);

            // ExportXlsxBytesAsync honors SaveWarning Cancel = true by throwing OperationCanceledException
            await Assert.ThrowsAsync<OperationCanceledException>(() => control.ExportXlsxBytesAsync());
            // skipWarning: true bypasses SaveWarning cleanly
            byte[] skippedBytes = await control.ExportXlsxBytesAsync(skipWarning: true);
            Assert.Equal(sampleXlsx, skippedBytes);
            control.SaveWarning -= cancelHandler;

            // 3. Subscriber sets SaveAsRequested = true (Cancel = false) -> resolves with "save-as"
            EventHandler<RSpreadsheetSaveWarningEventArgs> saveAsHandler = (_, e) => e.SaveAsRequested = true;
            control.SaveWarning += saveAsHandler;
            runtime.EmitEvent("rs-save-warning", sampleWarningPayload("warn-3"));
            Assert.Contains(("warn-3", "save-as"), resolvedDecisions);
            control.SaveWarning -= saveAsHandler;

            // 4. Subscriber leaves Cancel = false & SaveAsRequested = false -> resolves with "continue" and allows ExportXlsxBytesAsync
            EventHandler<RSpreadsheetSaveWarningEventArgs> continueHandler = (_, _) => { };
            control.SaveWarning += continueHandler;
            runtime.EmitEvent("rs-save-warning", sampleWarningPayload("warn-4"));
            Assert.Contains(("warn-4", "continue"), resolvedDecisions);
            byte[] allowedBytes = await control.ExportXlsxBytesAsync();
            Assert.Equal(sampleXlsx, allowedBytes);
            control.SaveWarning -= continueHandler;

            // 5. rs-export raises ExportRequested with decoded bytes, format, saveAs, and unsupported content
            var exports = new List<RSpreadsheetExportRequestedEventArgs>();
            control.ExportRequested += (_, e) =>
            {
                exports.Add(e);
                e.Handled = true;
            };

            runtime.EmitEvent("rs-export", new
            {
                format = "xlsx",
                base64 = Convert.ToBase64String(sampleXlsx),
                byteLength = sampleXlsx.Length,
                saveAs = true,
                suggestedFileName = "orders.xlsx",
                unsupportedContent = new
                {
                    hasUnsupported = true,
                    controlCount = 2,
                    controlSheets = new[] { "FormSheet" },
                },
            });

            byte[] csvBytes = System.Text.Encoding.UTF8.GetBytes("A,B\n1,2\n");
            runtime.EmitEvent("rs-export", new
            {
                format = "csv",
                base64 = Convert.ToBase64String(csvBytes),
                byteLength = csvBytes.Length,
                saveAs = false,
                suggestedFileName = "orders.csv",
            });

            Assert.Equal(2, exports.Count);
            Assert.Equal("xlsx", exports[0].Format);
            Assert.Equal(sampleXlsx, exports[0].Bytes);
            Assert.True(exports[0].SaveAs);
            Assert.Equal("orders.xlsx", exports[0].SuggestedFileName);
            Assert.Equal(2, exports[0].UnsupportedContent.ControlCount);

            Assert.Equal("csv", exports[1].Format);
            Assert.Equal(csvBytes, exports[1].Bytes);
            Assert.False(exports[1].SaveAs);
            Assert.Equal("orders.csv", exports[1].SuggestedFileName);
        });
    }

    [Fact]
    public async Task SaveWarningExceptionAlwaysResolvesCancel_DeferredCallbackExitsSyncFrame_AndExportXlsxAsyncPreservesSaveAs()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            var resolvedDecisions = new List<(string WarningId, string Decision)>();
            var clearedCount = 0;
            byte[] sampleXlsx = new byte[] { 0x50, 0x4B, 0x03, 0x04, 0x14, 0x00 };

            runtime.OnRequestAsync = (reqId, method, parameters) =>
            {
                if (method == "resolveSaveWarning")
                {
                    resolvedDecisions.Add((
                        parameters.GetProperty("warningId").GetString() ?? "",
                        parameters.GetProperty("decision").GetString() ?? ""));
                    runtime.RespondOk(reqId, new { resolved = true });
                    return Task.CompletedTask;
                }

                if (method == "getUnsupportedContent")
                {
                    runtime.RespondOk(reqId, new
                    {
                        hasUnsupported = true,
                        controlCount = 1,
                        controlSheets = new[] { "Sheet1" },
                    });
                    return Task.CompletedTask;
                }

                if (method == "clearUnsupportedContent")
                {
                    clearedCount++;
                    runtime.RespondOk(reqId, new { cleared = true });
                    return Task.CompletedTask;
                }

                if (method == "exportXlsx")
                {
                    runtime.RespondOk(reqId, new
                    {
                        base64 = Convert.ToBase64String(sampleXlsx),
                        byteLength = sampleXlsx.Length,
                    });
                    return Task.CompletedTask;
                }

                runtime.RespondOk(reqId, new { activeSheetIndex = 0 });
                return Task.CompletedTask;
            };

            using var control = new RSpreadsheetControl(runtime) { Culture = "vi-VN" };
            form.Controls.Add(control);
            await control.EnsureInitializedAsync();

            var errors = new List<RSpreadsheetErrorEventArgs>();
            control.ErrorOccurred += (_, e) => errors.Add(e);

            // 1. Throwing SaveWarning handler must ALWAYS resolve "cancel" and emit ErrorOccurred
            EventHandler<RSpreadsheetSaveWarningEventArgs> throwingHandler = (_, _) =>
                throw new InvalidOperationException("Boom in SaveWarning handler");
            control.SaveWarning += throwingHandler;
            runtime.EmitEvent("rs-save-warning", new
            {
                warningId = "warn-throw",
                format = "xlsx",
                report = new { hasUnsupported = true, controlCount = 1, controlSheets = new[] { "Sheet1" } },
            });
            Assert.Contains(("warn-throw", "cancel"), resolvedDecisions);
            Assert.Contains(errors, e => e.Code == "SAVE_WARNING_HANDLER_FAILED");
            control.SaveWarning -= throwingHandler;

            // 2. ExportXlsxAsync preserves SaveAsRequested = true without clearing unsupportedContent prematurely
            EventHandler<RSpreadsheetSaveWarningEventArgs> saveAsHandler = (_, e) => e.SaveAsRequested = true;
            control.SaveWarning += saveAsHandler;
            RSpreadsheetXlsxExportResult exportResult = await control.ExportXlsxAsync();
            Assert.Equal(sampleXlsx, exportResult.Bytes);
            Assert.True(exportResult.SaveAsRequested);
            Assert.True(exportResult.UnsupportedContent.HasUnsupported);
            Assert.Equal(0, clearedCount);
            control.SaveWarning -= saveAsHandler;

            // 3. Explicit ClearUnsupportedContentAsync sends clearUnsupportedContent RPC
            await control.ClearUnsupportedContentAsync();
            Assert.Equal(1, clearedCount);

            // 4. Fallback error message uses active Culture (vi-VN)
            runtime.EmitEvent("rs-error", new { source = "element", code = "UNKNOWN" });
            Assert.Contains(errors, e => e.Message.Contains("lỗi bảng tính", StringComparison.Ordinal));

            // 5. Deferred UI callback mode pushes ExportRequested out of synchronous WebMessageReceived frame
            control.DeferUiCallbacksForTesting = true;
            var deferredTcs = new TaskCompletionSource<bool>();
            bool insideEmit = false;
            bool ranInsideEmit = false;
            control.ExportRequested += (_, e) =>
            {
                ranInsideEmit = insideEmit;
                e.Handled = true;
                deferredTcs.TrySetResult(true);
            };
            insideEmit = true;
            runtime.EmitEvent("rs-export", new
            {
                format = "xlsx",
                base64 = Convert.ToBase64String(sampleXlsx),
                byteLength = sampleXlsx.Length,
                saveAs = false,
                suggestedFileName = "deferred.xlsx",
            });
            insideEmit = false;
            Assert.False(ranInsideEmit, "ExportRequested must execute asynchronously after WebMessageReceived returns");
            Assert.True(await deferredTcs.Task.WaitAsync(TimeSpan.FromSeconds(3)));
        });
    }

    [Fact]
    public async Task Bug4a_PrintToPdfAndShowPrintDialog_WithNullOptions_PreserveWorkbookSheetPageSetup()
    {
        await RunOnWinFormsStaAsync(async form =>
        {
            var runtime = new FakeBridgeRuntime();
            var preparePayloads = new List<JsonElement>();
            RSpreadsheetPrintOptions? capturedRuntimePdfOptions = null;

            runtime.OnRequestAsync = (reqId, method, parameters) =>
            {
                if (method == "preparePrintDocument")
                {
                    preparePayloads.Add(parameters.Clone());
                    runtime.RespondOk(reqId, new
                    {
                        ready = true,
                        paperSize = "A3",
                        orientation = "landscape",
                        basePaperWidthMm = 297.0,
                        basePaperHeightMm = 420.0,
                    });
                    return Task.CompletedTask;
                }

                if (method == "cleanupPrintDocument")
                {
                    runtime.RespondOk(reqId, new { cleaned = true });
                    return Task.CompletedTask;
                }

                runtime.RespondOk(reqId, new { activeSheetIndex = 0 });
                return Task.CompletedTask;
            };
            runtime.OnPrintToPdfAsync = (_, opts, _) =>
            {
                capturedRuntimePdfOptions = opts;
                return Task.FromResult(true);
            };

            using var control = new RSpreadsheetControl(runtime);
            form.Controls.Add(control);
            await control.EnsureInitializedAsync();

            string tempPdf = Path.Combine(Path.GetTempPath(), $"rs-bug4a-{Guid.NewGuid():N}.pdf");
            bool ok = await control.PrintToPdfAsync(tempPdf, options: null);
            Assert.True(ok);
            Assert.Single(preparePayloads);

            // `options: null` MUST NOT send paperSize="A4", orientation="portrait", fitMode="actual", or repeatHeaderRows=0!
            JsonElement nullPdfPayload = preparePayloads[0];
            Assert.False(nullPdfPayload.TryGetProperty("paperSize", out _));
            Assert.False(nullPdfPayload.TryGetProperty("orientation", out _));
            Assert.False(nullPdfPayload.TryGetProperty("fitMode", out _));
            Assert.False(nullPdfPayload.TryGetProperty("repeatHeaderRows", out _));
            Assert.True(nullPdfPayload.GetProperty("forceLightTheme").GetBoolean());

            // Runtime PrintToPdf settings MUST adopt the sheet's effective A3 Landscape geometry returned by preparePrintDocument!
            Assert.NotNull(capturedRuntimePdfOptions);
            Assert.Equal(RSpreadsheetPaperSize.A3, capturedRuntimePdfOptions!.PaperSize);
            Assert.Equal(RSpreadsheetPrintOrientation.Landscape, capturedRuntimePdfOptions.Orientation);
            Assert.Equal((420.0, 297.0), capturedRuntimePdfOptions.ResolvePaperSizeMm());

            // ShowPrintDialogAsync(options: null) must likewise omit override keys
            await control.ShowPrintDialogAsync(options: null);
            Assert.Equal(2, preparePayloads.Count);
            Assert.False(preparePayloads[1].TryGetProperty("paperSize", out _));
            Assert.False(preparePayloads[1].TryGetProperty("orientation", out _));
        });
    }
}
