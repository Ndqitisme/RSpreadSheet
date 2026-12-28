using System.Reflection;
using System.Runtime.InteropServices;

namespace RSpreadsheet.Headless;

internal static class NativeLibraryLoader
{
    private const string LibraryName = "rspreadsheet_ffi";
    private static int _registered;

    internal static void EnsureRegistered()
    {
        if (Interlocked.Exchange(ref _registered, 1) == 0)
        {
            NativeLibrary.SetDllImportResolver(typeof(NativeLibraryLoader).Assembly, Resolve);
        }
    }

    private static IntPtr Resolve(string libraryName, Assembly assembly, DllImportSearchPath? searchPath)
    {
        if (!string.Equals(libraryName, LibraryName, StringComparison.Ordinal))
        {
            return IntPtr.Zero;
        }

        foreach (string candidate in EnumerateCandidatePaths())
        {
            if (File.Exists(candidate) && NativeLibrary.TryLoad(candidate, out IntPtr handle))
            {
                return handle;
            }
        }

        return NativeLibrary.TryLoad(libraryName, assembly, searchPath, out IntPtr fallback)
            ? fallback
            : IntPtr.Zero;
    }

    private static IEnumerable<string> EnumerateCandidatePaths()
    {
        string? envPath = Environment.GetEnvironmentVariable("RSPREADSHEET_FFI_PATH");
        if (!string.IsNullOrWhiteSpace(envPath))
        {
            yield return envPath.Trim();
        }

        string fileName = PlatformFileName();
        yield return Path.Combine(AppContext.BaseDirectory, fileName);

        foreach (string startDir in new[] { AppContext.BaseDirectory, Directory.GetCurrentDirectory() })
        {
            DirectoryInfo? current = new(startDir);
            for (int depth = 0; depth < 8 && current is not null; depth++)
            {
                string ffiTarget = Path.Combine(current.FullName, "bindings", "ffi", "target");
                yield return Path.Combine(ffiTarget, "release", fileName);
                yield return Path.Combine(ffiTarget, "debug", fileName);
                current = current.Parent;
            }
        }
    }

    private static string PlatformFileName()
    {
        if (OperatingSystem.IsWindows())
        {
            return "rspreadsheet_ffi.dll";
        }
        if (OperatingSystem.IsMacOS())
        {
            return "librspreadsheet_ffi.dylib";
        }
        return "librspreadsheet_ffi.so";
    }
}
