namespace RSpreadsheet.WinForms;

/// <summary>
/// Describes the verified web asset layout mapped to the WebView2 virtual host.
/// </summary>
public sealed class RSpreadsheetAssetManifest
{
    /// <summary>
    /// Initializes a new instance of <see cref="RSpreadsheetAssetManifest"/>.
    /// </summary>
    public RSpreadsheetAssetManifest(
        string rootDirectory,
        string virtualHostName,
        string entryUrl,
        IReadOnlyList<string> missingRequiredFiles,
        IReadOnlyList<string> presentFiles,
        bool hasWasmBackend,
        bool hasWasmXlsLazyModule)
    {
        RootDirectory = rootDirectory;
        VirtualHostName = virtualHostName;
        EntryUrl = entryUrl;
        MissingRequiredFiles = missingRequiredFiles;
        PresentFiles = presentFiles;
        HasWasmBackend = hasWasmBackend;
        HasWasmXlsLazyModule = hasWasmXlsLazyModule;
    }

    /// <summary>Gets the resolved local directory mapped to <see cref="VirtualHostName"/>.</summary>
    public string RootDirectory { get; }

    /// <summary>Gets the virtual host name (default: <c>rspreadsheet.local</c>).</summary>
    public string VirtualHostName { get; }

    /// <summary>Gets the HTTPS entry URL navigated by WebView2.</summary>
    public string EntryUrl { get; }

    /// <summary>Gets any required relative asset paths missing from <see cref="RootDirectory"/>.</summary>
    public IReadOnlyList<string> MissingRequiredFiles { get; }

    /// <summary>Gets the relative paths of required/optional manifest entries found on disk.</summary>
    public IReadOnlyList<string> PresentFiles { get; }

    /// <summary>Gets a value indicating whether all required assets exist and the entry URL is valid.</summary>
    public bool IsValid => MissingRequiredFiles.Count == 0;

    /// <summary>Gets a value indicating whether drop-in Wave 4 <c>@rspreadsheet/wasm</c> assets are present.</summary>
    public bool HasWasmBackend { get; }

    /// <summary>Gets a value indicating whether lazy <c>@rspreadsheet/wasm-xls</c> assets are present.</summary>
    public bool HasWasmXlsLazyModule { get; }
}

/// <summary>
/// Resolves and validates the local <c>wwwroot</c> directory mapped to the
/// <c>https://rspreadsheet.local/</c> WebView2 virtual host.
/// </summary>
public static class RSpreadsheetAssetResolver
{
    /// <summary>Default virtual host name mapped via <c>SetVirtualHostNameToFolderMapping</c>.</summary>
    public const string DefaultVirtualHostName = "rspreadsheet.local";

    /// <summary>Default HTTPS entry document URL (never <c>file://</c>).</summary>
    public const string DefaultEntryUrl = "https://rspreadsheet.local/index.html";

    /// <summary>Required relative asset paths that must exist in the mapped <c>wwwroot</c> directory.</summary>
    public static IReadOnlyList<string> RequiredRelativePaths { get; } =
    [
        "index.html",
        "host-bridge.js",
        "assets/theme/index.js",
        "assets/theme/tokens.css",
        "assets/plugin-sdk/index.js",
        "assets/collab/index.js",
        "assets/core/index.js",
        "assets/core/element.js",
        "assets/core/print-dialog.js",
    ];

    /// <summary>Optional Wave 4 drop-in WASM asset entry points detected automatically at runtime.</summary>
    public static IReadOnlyList<string> OptionalWasmRelativePaths { get; } =
    [
        "assets/wasm/index.js",
        "assets/wasm-xls/index.js",
    ];

    /// <summary>
    /// Builds an HTTPS virtual-host URL and rejects <c>file://</c> or non-HTTPS schemes so ES modules and WASM load cleanly.
    /// </summary>
    public static string BuildVirtualHostEntryUrl(string virtualHostName = DefaultVirtualHostName)
    {
        if (string.IsNullOrWhiteSpace(virtualHostName))
        {
            throw new ArgumentException("Virtual host name must not be empty.", nameof(virtualHostName));
        }

        string trimmed = virtualHostName.Trim();
        if (trimmed.Contains("://", StringComparison.Ordinal) ||
            trimmed.StartsWith("file:", StringComparison.OrdinalIgnoreCase) ||
            trimmed.Contains('/') ||
            trimmed.Contains('\\'))
        {
            throw new ArgumentException(
                $"Virtual host name '{virtualHostName}' must be a bare host name (e.g. '{DefaultVirtualHostName}'), never a file:// URI or path.",
                nameof(virtualHostName));
        }

        return $"https://{trimmed}/index.html";
    }

    /// <summary>
    /// Resolves the <c>wwwroot</c> directory by checking an explicit override first, then standard output locations.
    /// </summary>
    /// <param name="explicitDirectory">Optional caller-specified directory containing <c>index.html</c> and <c>assets/</c>.</param>
    /// <returns>The resolved absolute directory path.</returns>
    /// <exception cref="DirectoryNotFoundException">Thrown if no valid <c>wwwroot</c> directory can be located.</exception>
    public static string ResolveAssetDirectory(string? explicitDirectory = null)
    {
        if (!string.IsNullOrWhiteSpace(explicitDirectory))
        {
            string fullExplicit = Path.GetFullPath(explicitDirectory.Trim());
            if (!Directory.Exists(fullExplicit))
            {
                throw new DirectoryNotFoundException(
                    $"Configured RSpreadsheet asset directory does not exist: '{fullExplicit}'.");
            }

            return fullExplicit;
        }

        var candidates = new List<string>();
        string baseDir = AppContext.BaseDirectory;
        if (!string.IsNullOrWhiteSpace(baseDir))
        {
            candidates.Add(Path.Combine(baseDir, "wwwroot"));
            candidates.Add(Path.Combine(baseDir, "contentFiles", "any", "any", "wwwroot"));
        }

        string? assemblyDir = Path.GetDirectoryName(typeof(RSpreadsheetAssetResolver).Assembly.Location);
        if (!string.IsNullOrWhiteSpace(assemblyDir))
        {
            candidates.Add(Path.Combine(assemblyDir, "wwwroot"));
        }

        foreach (string candidate in candidates.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (Directory.Exists(candidate) && File.Exists(Path.Combine(candidate, "index.html")))
            {
                return Path.GetFullPath(candidate);
            }
        }

        throw new DirectoryNotFoundException(
            $"Unable to locate RSpreadsheet web assets ('wwwroot/index.html'). Checked: {string.Join(", ", candidates)}.");
    }

    /// <summary>
    /// Validates all required and optional asset files in the given directory.
    /// </summary>
    public static RSpreadsheetAssetManifest ValidateAssetDirectory(
        string directory,
        string virtualHostName = DefaultVirtualHostName)
    {
        if (string.IsNullOrWhiteSpace(directory))
        {
            throw new ArgumentException("Asset directory must not be empty.", nameof(directory));
        }

        string fullRoot = Path.GetFullPath(directory);
        string entryUrl = BuildVirtualHostEntryUrl(virtualHostName);

        var missing = new List<string>();
        var present = new List<string>();

        foreach (string relPath in RequiredRelativePaths)
        {
            string fullPath = Path.Combine(fullRoot, relPath.Replace('/', Path.DirectorySeparatorChar));
            if (File.Exists(fullPath))
            {
                present.Add(relPath);
            }
            else
            {
                missing.Add(relPath);
            }
        }

        bool hasWasm = false;
        bool hasWasmXls = false;

        foreach (string optRelPath in OptionalWasmRelativePaths)
        {
            string fullPath = Path.Combine(fullRoot, optRelPath.Replace('/', Path.DirectorySeparatorChar));
            if (File.Exists(fullPath))
            {
                present.Add(optRelPath);
                if (optRelPath.Contains("wasm-xls", StringComparison.Ordinal))
                {
                    hasWasmXls = true;
                }
                else
                {
                    hasWasm = true;
                }
            }
        }

        return new RSpreadsheetAssetManifest(
            fullRoot,
            virtualHostName,
            entryUrl,
            missing,
            present,
            hasWasm,
            hasWasmXls);
    }
}
