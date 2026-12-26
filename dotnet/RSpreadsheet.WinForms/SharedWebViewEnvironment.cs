using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Web.WebView2.Core;

namespace RSpreadsheet.WinForms;

/// <summary>
/// Manages the single shared <see cref="CoreWebView2Environment"/> instance used by all
/// <see cref="RSpreadsheetControl"/> instances in the current process.
/// </summary>
/// <remarks>
/// <para>
/// Sharing one <see cref="CoreWebView2Environment"/> avoids spawning redundant WebView2
/// browser process trees when hosting multiple spreadsheets or tabs in the same WinForms app.
/// </para>
/// <para>
/// By default, the WebView2 <c>UserDataFolder</c> is placed under
/// <c>%LOCALAPPDATA%\RSpreadsheet\WebView2</c>. Temporary directories (<c>%TEMP%</c>) are
/// explicitly rejected to prevent OS cleanup from corrupting active user profiles.
/// </para>
/// </remarks>
public static class SharedWebViewEnvironment
{
    private static readonly object ConfigGate = new();

    private static string? _browserExecutableFolder;
    private static string? _configuredUserDataFolder;
    private static CoreWebView2EnvironmentOptions? _environmentOptions;
    private static readonly AsyncSingleton<CoreWebView2Environment> Singleton = new(CreateEnvironmentCoreAsync);

    /// <summary>
    /// Gets the default WebView2 user data folder (<c>%LOCALAPPDATA%\RSpreadsheet\WebView2</c>).
    /// </summary>
    public static string DefaultUserDataFolder
    {
        get
        {
            string localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (string.IsNullOrWhiteSpace(localAppData))
            {
                localAppData = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                    "AppData",
                    "Local");
            }

            return Path.Combine(localAppData, "RSpreadsheet", "WebView2");
        }
    }

    /// <summary>
    /// Gets the effective <c>UserDataFolder</c> that will be (or has been) used for the shared environment.
    /// </summary>
    public static string EffectiveUserDataFolder
    {
        get
        {
            lock (ConfigGate)
            {
                return ResolveUserDataFolder(_configuredUserDataFolder);
            }
        }
    }

    /// <summary>
    /// Gets a value indicating whether the shared <see cref="CoreWebView2Environment"/> has already completed initialization.
    /// </summary>
    public static bool IsInitialized => Singleton.IsCreated;

    /// <summary>
    /// Configures optional environment settings before the first <see cref="RSpreadsheetControl"/> initializes.
    /// </summary>
    /// <param name="browserExecutableFolder">Optional fixed-version WebView2 Runtime folder.</param>
    /// <param name="userDataFolder">
    /// Optional persistent user data folder. Must NOT be located inside <see cref="Path.GetTempPath()"/>.
    /// </param>
    /// <param name="options">Optional <see cref="CoreWebView2EnvironmentOptions"/>.</param>
    /// <exception cref="InvalidOperationException">
    /// Thrown if the shared environment has already been initialized or is currently initializing.
    /// </exception>
    /// <exception cref="ArgumentException">
    /// Thrown if <paramref name="userDataFolder"/> resolves inside the system temporary directory.
    /// </exception>
    public static void Configure(
        string? browserExecutableFolder = null,
        string? userDataFolder = null,
        CoreWebView2EnvironmentOptions? options = null)
    {
        string validatedFolder = ResolveUserDataFolder(userDataFolder);

        lock (ConfigGate)
        {
            if (Singleton.IsCreatedOrInFlight)
            {
                throw new InvalidOperationException(
                    "SharedWebViewEnvironment has already been created and cannot be reconfigured.");
            }

            _browserExecutableFolder = string.IsNullOrWhiteSpace(browserExecutableFolder)
                ? null
                : browserExecutableFolder;
            _configuredUserDataFolder = string.IsNullOrWhiteSpace(userDataFolder)
                ? null
                : validatedFolder;
            _environmentOptions = options;
        }
    }

    /// <summary>
    /// Resolves and validates the persistent WebView2 user data directory.
    /// Explicitly rejects any directory under <see cref="Path.GetTempPath()"/>.
    /// </summary>
    /// <param name="customUserDataFolder">Optional custom path; null or whitespace uses <see cref="DefaultUserDataFolder"/>.</param>
    /// <returns>The normalized absolute directory path.</returns>
    /// <exception cref="ArgumentException">Thrown when the resolved path resides under <c>%TEMP%</c>.</exception>
    public static string ResolveUserDataFolder(string? customUserDataFolder = null)
    {
        string candidate = string.IsNullOrWhiteSpace(customUserDataFolder)
            ? DefaultUserDataFolder
            : customUserDataFolder.Trim();

        string normalized = Path.GetFullPath(candidate);
        if (IsInsideTempDirectory(normalized))
        {
            throw new ArgumentException(
                $"WebView2 UserDataFolder must not be placed under the temporary directory ('{Path.GetTempPath()}'). Use '%LOCALAPPDATA%\\RSpreadsheet\\WebView2' or another persistent location.",
                nameof(customUserDataFolder));
        }

        return normalized;
    }

    /// <summary>
    /// Returns the single process-wide <see cref="CoreWebView2Environment"/>, creating it
    /// on first demand in a thread-safe manner while preserving the caller's STA/UI synchronization context.
    /// </summary>
    /// <param name="cancellationToken">Cancellation token for awaiting initialization.</param>
    /// <returns>The shared <see cref="CoreWebView2Environment"/>.</returns>
    public static Task<CoreWebView2Environment> GetOrCreateAsync(
        CancellationToken cancellationToken = default) =>
        Singleton.GetOrCreateAsync(cancellationToken);

    private static Task<CoreWebView2Environment> CreateEnvironmentCoreAsync(CancellationToken _)
    {
        string? browserFolder;
        string? configuredUserDataFolder;
        CoreWebView2EnvironmentOptions? options;

        lock (ConfigGate)
        {
            browserFolder = _browserExecutableFolder;
            configuredUserDataFolder = _configuredUserDataFolder;
            options = _environmentOptions;
        }

        string userDataFolder = ResolveUserDataFolder(configuredUserDataFolder);
        Directory.CreateDirectory(userDataFolder);
        return CoreWebView2Environment.CreateAsync(browserFolder, userDataFolder, options);
    }

    internal static bool IsInsideTempDirectory(string fullPath)
    {
        string tempRoot = NormalizeLongFullPath(Path.GetTempPath())
            .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        string candidate = NormalizeLongFullPath(fullPath)
            .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);

        if (string.Equals(candidate, tempRoot, StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        return candidate.StartsWith(tempRoot + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Expands Windows 8.3 short path segments (e.g. <c>USERNA~1</c>) to canonical long paths,
    /// walking up to the deepest existing ancestor when the target leaf directory does not yet exist.
    /// </summary>
    internal static string NormalizeLongFullPath(string path)
    {
        string full = Path.GetFullPath(path);
        if (!OperatingSystem.IsWindows())
        {
            return full;
        }

        if (TryGetLongPathName(full, out string? expanded))
        {
            return expanded;
        }

        var missingSegments = new Stack<string>();
        string? probe = full.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);

        while (!string.IsNullOrEmpty(probe))
        {
            if (Directory.Exists(probe) || File.Exists(probe))
            {
                string canonicalBase = TryGetLongPathName(probe, out string? longBase)
                    ? longBase
                    : probe;
                while (missingSegments.Count > 0)
                {
                    canonicalBase = Path.Combine(canonicalBase, missingSegments.Pop());
                }

                return canonicalBase;
            }

            string? parent = Path.GetDirectoryName(probe);
            if (string.IsNullOrEmpty(parent) || string.Equals(parent, probe, StringComparison.Ordinal))
            {
                break;
            }

            string leaf = Path.GetFileName(probe);
            if (!string.IsNullOrEmpty(leaf))
            {
                missingSegments.Push(leaf);
            }

            probe = parent;
        }

        return full;
    }

    private static bool TryGetLongPathName(string path, out string longPath)
    {
        longPath = path;
        uint required = GetLongPathNameW(path, null, 0);
        if (required == 0)
        {
            return false;
        }

        var buffer = new StringBuilder(checked((int)required));
        uint written = GetLongPathNameW(path, buffer, required);
        if (written == 0 || written >= required)
        {
            return false;
        }

        longPath = buffer.ToString();
        return true;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint GetLongPathNameW(string lpszShortPath, StringBuilder? lpszLongPath, uint cchBuffer);
}

/// <summary>
/// Thread-safe async singleton coordinator used to guarantee single-creation semantics with retry on failure
/// while preserving the caller's <see cref="SynchronizationContext"/> (STA/UI thread affinity).
/// </summary>
internal sealed class AsyncSingleton<T> where T : class
{
    private readonly SemaphoreSlim _gate = new(1, 1);
    private readonly Func<CancellationToken, Task<T>> _factory;
    private Task<T>? _cachedTask;

    public AsyncSingleton(Func<CancellationToken, Task<T>> factory)
    {
        _factory = factory ?? throw new ArgumentNullException(nameof(factory));
    }

    public bool IsCreated => Volatile.Read(ref _cachedTask) is { IsCompletedSuccessfully: true };

    public bool IsCreatedOrInFlight
    {
        get
        {
            Task<T>? current = Volatile.Read(ref _cachedTask);
            return current is not null && !current.IsFaulted && !current.IsCanceled;
        }
    }

    public async Task<T> GetOrCreateAsync(CancellationToken cancellationToken = default)
    {
        Task<T>? existing = Volatile.Read(ref _cachedTask);
        if (existing is { IsCompletedSuccessfully: true })
        {
            return existing.Result;
        }

        // Preserve SynchronizationContext (no ConfigureAwait(false)) so COM/STA factories
        // such as CoreWebView2Environment.CreateAsync always execute on the caller's STA thread.
        await _gate.WaitAsync(cancellationToken);
        Task<T> task;
        try
        {
            Task<T>? current = Volatile.Read(ref _cachedTask);
            if (current is null || current.IsFaulted || current.IsCanceled)
            {
                current = _factory(CancellationToken.None);
                Volatile.Write(ref _cachedTask, current);
            }

            task = current;
        }
        finally
        {
            _gate.Release();
        }

        try
        {
            return await task.WaitAsync(cancellationToken);
        }
        catch
        {
            if (task.IsFaulted || task.IsCanceled)
            {
                _ = Interlocked.CompareExchange(ref _cachedTask, null, task);
            }

            throw;
        }
    }
}
