using System.Diagnostics;
using System.Globalization;

namespace RSpreadsheet.WinForms;

/// <summary>
/// Crash-safe atomic file writer using a sibling temporary file + OS disk flush + atomic move.
/// Ensures power loss, disk-full, or sharing violations never truncate or corrupt an existing file.
/// </summary>
internal static class AtomicFileWriter
{
    private const int DefaultBufferBytes = 81920;
    private const int MaxMoveAttempts = 4;

    /// <summary>
    /// Atomically writes <paramref name="bytes"/> to <paramref name="targetPath"/> via a same-directory
    /// temporary file flushed to disk before replacing the target. If any step fails, the temporary file
    /// is removed best-effort and the original target file remains intact.
    /// </summary>
    internal static void WriteAllBytesAtomic(
        string targetPath,
        byte[] bytes,
        Action<string>? beforeReplaceHook = null)
    {
        if (string.IsNullOrWhiteSpace(targetPath))
        {
            throw new ArgumentException("Target path must not be empty.", nameof(targetPath));
        }

        ArgumentNullException.ThrowIfNull(bytes);

        string fullPath = Path.GetFullPath(targetPath);
        string dir = Path.GetDirectoryName(fullPath) ?? Environment.CurrentDirectory;
        if (string.IsNullOrEmpty(dir))
        {
            dir = Environment.CurrentDirectory;
        }

        Directory.CreateDirectory(dir);

        // Keep sibling temp filename strictly 15 chars (`~rsXXXXXXXX.tmp`) so long valid target
        // filenames or paths near MAX_PATH / 255-char NTFS limits never hit PathTooLongException.
        string shortId = Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture)[..8];
        string tempPath = Path.Combine(
            dir,
            string.Create(CultureInfo.InvariantCulture, $"~rs{shortId}.tmp"));

        try
        {
            using (var stream = new FileStream(
                       tempPath,
                       FileMode.CreateNew,
                       FileAccess.Write,
                       FileShare.None,
                       DefaultBufferBytes,
                       FileOptions.WriteThrough))
            {
                if (bytes.Length > 0)
                {
                    stream.Write(bytes, 0, bytes.Length);
                }

                stream.Flush(flushToDisk: true);
            }

            beforeReplaceHook?.Invoke(tempPath);
            MoveWithRetry(tempPath, fullPath);
        }
        catch
        {
            TryDeleteTempFile(tempPath);
            throw;
        }
    }

    private static void MoveWithRetry(string tempPath, string fullPath)
    {
        for (int attempt = 0; attempt < MaxMoveAttempts; attempt++)
        {
            try
            {
                if (File.Exists(fullPath))
                {
                    try
                    {
                        // Preserves target ACLs, creation timestamp, and works cleanly on Hidden files.
                        File.Replace(tempPath, fullPath, destinationBackupFileName: null, ignoreMetadataErrors: true);
                        return;
                    }
                    catch (FileNotFoundException)
                    {
                        File.Move(tempPath, fullPath, overwrite: true);
                        return;
                    }
                    catch (IOException)
                    {
                        // Cross-volume symlinks/reparse points or network shares without ReplaceFileW:
                        // fall back to atomic overwrite move (transient sharing violations still bubble
                        // into the outer retry loop cleanly).
                        File.Move(tempPath, fullPath, overwrite: true);
                        return;
                    }
                }

                File.Move(tempPath, fullPath, overwrite: true);
                return;
            }
            catch (Exception ex) when (
                attempt < MaxMoveAttempts - 1 &&
                (ex is IOException || ex is UnauthorizedAccessException))
            {
                Thread.Sleep(25 * (attempt + 1));
            }
        }
    }

    private static void TryDeleteTempFile(string tempPath)
    {
        try
        {
            if (File.Exists(tempPath))
            {
                File.Delete(tempPath);
            }
        }
        catch (IOException ex)
        {
            Debug.WriteLine($"[AtomicFileWriter] Failed to remove temporary file '{tempPath}': {ex.Message}");
        }
        catch (UnauthorizedAccessException ex)
        {
            Debug.WriteLine($"[AtomicFileWriter] Access denied removing temporary file '{tempPath}': {ex.Message}");
        }
    }
}
