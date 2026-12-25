using System.Runtime.InteropServices;
using System.Text;
using Xunit;

namespace RSpreadsheet.WinForms.Tests;

public sealed class AssetAndEnvironmentTests
{
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint GetShortPathNameW(string lpszLongPath, StringBuilder lpszShortPath, uint cchBuffer);

    [Fact]
    public void SharedWebViewEnvironment_DefaultFolderIsUnderLocalAppDataAndNotTemp()
    {
        string folder = SharedWebViewEnvironment.DefaultUserDataFolder;

        Assert.EndsWith(
            Path.Combine("RSpreadsheet", "WebView2"),
            folder,
            StringComparison.OrdinalIgnoreCase);
        Assert.False(SharedWebViewEnvironment.IsInsideTempDirectory(folder));
        Assert.Equal(Path.GetFullPath(folder), SharedWebViewEnvironment.ResolveUserDataFolder(null));
    }

    [Fact]
    public void SharedWebViewEnvironment_RejectsTempDirectoryPaths()
    {
        string tempRoot = Path.GetTempPath();
        string tempChild = Path.Combine(tempRoot, "RSpreadsheet-WebView2");

        Assert.Throws<ArgumentException>(() => SharedWebViewEnvironment.ResolveUserDataFolder(tempRoot));
        Assert.Throws<ArgumentException>(() => SharedWebViewEnvironment.ResolveUserDataFolder(tempChild));
    }

    [Fact]
    public void SharedWebViewEnvironment_RejectsShortPathAliasUnderTempDirectory()
    {
        string tempRoot = Path.GetTempPath();
        var shortBuf = new StringBuilder(1024);
        uint len = GetShortPathNameW(tempRoot, shortBuf, (uint)shortBuf.Capacity);
        if (len > 0 && len < shortBuf.Capacity)
        {
            string shortTemp = shortBuf.ToString();
            string nonExistentChildUnderShort = Path.Combine(shortTemp, $"nonexistent-{Guid.NewGuid():N}", "WebView2");

            Assert.True(SharedWebViewEnvironment.IsInsideTempDirectory(shortTemp));
            Assert.True(SharedWebViewEnvironment.IsInsideTempDirectory(nonExistentChildUnderShort));
            Assert.Throws<ArgumentException>(() => SharedWebViewEnvironment.ResolveUserDataFolder(nonExistentChildUnderShort));
        }

        string longTemp = SharedWebViewEnvironment.NormalizeLongFullPath(tempRoot);
        string nonExistentChildUnderLong = Path.Combine(longTemp, $"nonexistent-{Guid.NewGuid():N}", "WebView2");
        Assert.True(SharedWebViewEnvironment.IsInsideTempDirectory(nonExistentChildUnderLong));
        Assert.Throws<ArgumentException>(() => SharedWebViewEnvironment.ResolveUserDataFolder(nonExistentChildUnderLong));
    }

    [Fact]
    public async Task AsyncSingleton_PreservesStaSynchronizationContextUnderContention()
    {
        var completed = new TaskCompletionSource<(int FactoryThreadId, ApartmentState FactoryApartment, int ExpectedStaThreadId)>(
            TaskCreationOptions.RunContinuationsAsynchronously);

        var staThread = new Thread(() =>
        {
            int staId = Environment.CurrentManagedThreadId;
            using var form = new System.Windows.Forms.Form { ShowInTaskbar = false, Opacity = 0 };
            _ = form.Handle;
            var uiCtx = new System.Windows.Forms.WindowsFormsSynchronizationContext();
            SynchronizationContext.SetSynchronizationContext(uiCtx);

            var gateFirstAttempt = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            int attempt = 0;
            int secondFactoryThreadId = -1;
            ApartmentState secondFactoryApt = ApartmentState.Unknown;

            var singleton = new AsyncSingleton<object>(async _ =>
            {
                int current = Interlocked.Increment(ref attempt);
                if (current == 1)
                {
                    await gateFirstAttempt.Task;
                    throw new InvalidOperationException("First attempt failed");
                }

                secondFactoryThreadId = Environment.CurrentManagedThreadId;
                secondFactoryApt = Thread.CurrentThread.GetApartmentState();
                return new object();
            });

            form.Load += async (_, _) =>
            {
                try
                {
                    // Start a failing first attempt so the second caller contends on the semaphore and awaits it.
                    Task<object> firstTask = singleton.GetOrCreateAsync();
                    gateFirstAttempt.TrySetResult(true);
                    await Assert.ThrowsAsync<InvalidOperationException>(() => firstTask);

                    // Second attempt must run its factory on the STA UI thread.
                    _ = await singleton.GetOrCreateAsync();
                    completed.TrySetResult((secondFactoryThreadId, secondFactoryApt, staId));
                }
                catch (Exception ex)
                {
                    completed.TrySetException(ex);
                }
                finally
                {
                    form.Close();
                }
            };

            System.Windows.Forms.Application.Run(form);
        });
        staThread.SetApartmentState(ApartmentState.STA);
        staThread.Start();

        var result = await completed.Task.WaitAsync(TimeSpan.FromSeconds(10));
        staThread.Join(TimeSpan.FromSeconds(5));

        Assert.Equal(result.ExpectedStaThreadId, result.FactoryThreadId);
        Assert.Equal(ApartmentState.STA, result.FactoryApartment);
    }

    [Fact]
    public async Task AsyncSingleton_CreatesExactlyOneInstanceUnderConcurrencyAndRetriesAfterFailure()
    {
        int calls = 0;
        var singleton = new AsyncSingleton<object>(async _ =>
        {
            int attempt = Interlocked.Increment(ref calls);
            await Task.Delay(25);
            if (attempt == 1)
            {
                throw new InvalidOperationException("Transient startup error");
            }

            return new object();
        });

        await Assert.ThrowsAsync<InvalidOperationException>(() => singleton.GetOrCreateAsync());
        Assert.False(singleton.IsCreated);

        Task<object>[] concurrent = Enumerable.Range(0, 16)
            .Select(_ => singleton.GetOrCreateAsync())
            .ToArray();

        object[] results = await Task.WhenAll(concurrent);
        Assert.True(singleton.IsCreated);
        Assert.Equal(2, calls); // 1 failed + 1 shared success
        Assert.All(results, item => Assert.Same(results[0], item));
    }

    [Fact]
    public void AssetResolver_BuildsVirtualHostHttpsUrlAndRejectsFileScheme()
    {
        Assert.Equal("https://rspreadsheet.local/index.html", RSpreadsheetAssetResolver.BuildVirtualHostEntryUrl());
        Assert.Equal("https://sheet.internal/index.html", RSpreadsheetAssetResolver.BuildVirtualHostEntryUrl("sheet.internal"));

        Assert.Throws<ArgumentException>(() => RSpreadsheetAssetResolver.BuildVirtualHostEntryUrl("file:///C:/wwwroot"));
        Assert.Throws<ArgumentException>(() => RSpreadsheetAssetResolver.BuildVirtualHostEntryUrl("https://rspreadsheet.local"));
        Assert.Throws<ArgumentException>(() => RSpreadsheetAssetResolver.BuildVirtualHostEntryUrl("rspreadsheet.local/path"));
        Assert.Throws<ArgumentException>(() => RSpreadsheetAssetResolver.BuildVirtualHostEntryUrl(""));
    }

    [Fact]
    public void AssetResolver_ValidatesBuiltWwwrootAndCorePackagesAndRepoLicenses()
    {
        string wwwrootDir = RSpreadsheetAssetResolver.ResolveAssetDirectory();
        RSpreadsheetAssetManifest manifest = RSpreadsheetAssetResolver.ValidateAssetDirectory(wwwrootDir);

        Assert.True(manifest.IsValid, $"Missing required assets: {string.Join(", ", manifest.MissingRequiredFiles)}");
        Assert.Equal(RSpreadsheetAssetResolver.DefaultVirtualHostName, manifest.VirtualHostName);
        Assert.Equal(RSpreadsheetAssetResolver.DefaultEntryUrl, manifest.EntryUrl);
        Assert.Contains("index.html", manifest.PresentFiles);
        Assert.Contains("host-bridge.js", manifest.PresentFiles);
        Assert.Contains("assets/core/index.js", manifest.PresentFiles);
        Assert.Contains("assets/theme/tokens.css", manifest.PresentFiles);
        Assert.Contains("assets/plugin-sdk/index.js", manifest.PresentFiles);
        Assert.Contains("assets/collab/index.js", manifest.PresentFiles);

        string indexHtml = File.ReadAllText(Path.Combine(wwwrootDir, "index.html"));
        Assert.Contains("@rspreadsheet/core", indexHtml);
        Assert.Contains("@rspreadsheet/theme", indexHtml);
        Assert.Contains("@rspreadsheet/plugin-sdk", indexHtml);
        Assert.Contains("@rspreadsheet/collab", indexHtml);
        Assert.Contains("@rspreadsheet/wasm", indexHtml);
        Assert.Contains("/host-bridge.js", indexHtml);

        // Verify root repository README and dual licenses exist for NuGet packing
        string repoRoot = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", ".."));
        Assert.True(File.Exists(Path.Combine(repoRoot, "README.md")));
        Assert.True(File.Exists(Path.Combine(repoRoot, "LICENSE-MIT")));
        Assert.True(File.Exists(Path.Combine(repoRoot, "LICENSE-APACHE")));
    }

    [Fact]
    public void AssetResolver_DetectsDropInWasmWithoutCodeChanges()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), $"rs-asset-test-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            foreach (string rel in RSpreadsheetAssetResolver.RequiredRelativePaths)
            {
                string path = Path.Combine(tempDir, rel.Replace('/', Path.DirectorySeparatorChar));
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                File.WriteAllText(path, "// stub");
            }

            RSpreadsheetAssetManifest withoutWasm = RSpreadsheetAssetResolver.ValidateAssetDirectory(tempDir);
            Assert.True(withoutWasm.IsValid);
            Assert.False(withoutWasm.HasWasmBackend);
            Assert.False(withoutWasm.HasWasmXlsLazyModule);

            // Drop in Wave 4 WASM files
            foreach (string optRel in RSpreadsheetAssetResolver.OptionalWasmRelativePaths)
            {
                string path = Path.Combine(tempDir, optRel.Replace('/', Path.DirectorySeparatorChar));
                Directory.CreateDirectory(Path.GetDirectoryName(path)!);
                File.WriteAllText(path, "export {};");
            }

            RSpreadsheetAssetManifest withWasm = RSpreadsheetAssetResolver.ValidateAssetDirectory(tempDir);
            Assert.True(withWasm.IsValid);
            Assert.True(withWasm.HasWasmBackend);
            Assert.True(withWasm.HasWasmXlsLazyModule);
        }
        finally
        {
            if (Directory.Exists(tempDir))
            {
                Directory.Delete(tempDir, recursive: true);
            }
        }
    }
}
