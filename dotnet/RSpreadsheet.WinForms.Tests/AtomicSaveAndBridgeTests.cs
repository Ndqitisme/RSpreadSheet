using System.Text;
using Xunit;

namespace RSpreadsheet.WinForms.Tests;

public sealed class AtomicSaveAndBridgeTests
{
    [Fact]
    public void AtomicWrite_CreatesNewFileAndOverwritesExisting_WithoutLeavingTempFiles()
    {
        string tempDir = Path.Combine(
            Path.GetTempPath(),
            $"rs-winforms-atomic-{Environment.ProcessId}-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);

        try
        {
            string targetPath = Path.Combine(tempDir, "report.xlsx");
            byte[] initialBytes = Encoding.UTF8.GetBytes("PK\x03\x04-initial-version");
            byte[] updatedBytes = Encoding.UTF8.GetBytes("PK\x03\x04-updated-version-longer-payload");

            AtomicFileWriter.WriteAllBytesAtomic(targetPath, initialBytes);
            Assert.Equal(initialBytes, File.ReadAllBytes(targetPath));
            Assert.Empty(Directory.GetFiles(tempDir, "*.rs_tmp"));

            AtomicFileWriter.WriteAllBytesAtomic(targetPath, updatedBytes);
            Assert.Equal(updatedBytes, File.ReadAllBytes(targetPath));
            Assert.Empty(Directory.GetFiles(tempDir, "*.rs_tmp"));
        }
        finally
        {
            TryDeleteDirectory(tempDir);
        }
    }

    [Fact]
    public void AtomicWrite_PreservesOriginalFileAndCleansTempFile_OnLockedTargetOrPreReplaceFailure()
    {
        string tempDir = Path.Combine(
            Path.GetTempPath(),
            $"rs-winforms-atomic-fail-{Environment.ProcessId}-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);

        try
        {
            string targetPath = Path.Combine(tempDir, "precious.xlsx");
            byte[] originalBytes = Encoding.UTF8.GetBytes("PK\x03\x04-original-intact-content");
            byte[] replacementBytes = Encoding.UTF8.GetBytes("PK\x03\x04-new-content-must-not-corrupt");
            File.WriteAllBytes(targetPath, originalBytes);

            // 1. Mid-save failure after temp write, before atomic move
            Assert.Throws<IOException>(() =>
                AtomicFileWriter.WriteAllBytesAtomic(
                    targetPath,
                    replacementBytes,
                    beforeReplaceHook: _ => throw new IOException("Simulated disk/network failure")));

            Assert.Equal(originalBytes, File.ReadAllBytes(targetPath));
            Assert.Empty(Directory.GetFiles(tempDir, "*.rs_tmp"));

            // 2. Exclusive lock held on target file prevents replacement without truncating original
            using (new FileStream(targetPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                Exception? lockEx = Record.Exception(() =>
                    AtomicFileWriter.WriteAllBytesAtomic(targetPath, replacementBytes));
                Assert.NotNull(lockEx);
                Assert.True(
                    lockEx is IOException or UnauthorizedAccessException,
                    $"Expected IOException or UnauthorizedAccessException, got {lockEx!.GetType().Name}");
            }

            Assert.Equal(originalBytes, File.ReadAllBytes(targetPath));
            Assert.Empty(Directory.GetFiles(tempDir, "*.rs_tmp"));
        }
        finally
        {
            TryDeleteDirectory(tempDir);
        }
    }

    [Fact]
    public void LocalizedStrings_LocalizeSaveDialogAndFallbackErrorAcrossViEnZhCultures()
    {
        // vi-VN (default): must use "Bảng tính" (never "Sổ tính")
        string viFilter = RSpreadsheetLocalizedStrings.GetSaveFileDialogFilter("vi-VN", "xlsx");
        string viCsvFilter = RSpreadsheetLocalizedStrings.GetSaveFileDialogFilter("vi-VN", "csv");
        string viTitle = RSpreadsheetLocalizedStrings.GetSaveFileDialogTitle("vi-VN", saveAs: false);
        string viSaveAsTitle = RSpreadsheetLocalizedStrings.GetSaveFileDialogTitle("vi-VN", saveAs: true);
        string viErr = RSpreadsheetLocalizedStrings.GetUnexpectedErrorMessage("vi-VN");
        Assert.Contains("Bảng tính Excel (*.xlsx)", viFilter);
        Assert.DoesNotContain("Sổ tính", viFilter);
        Assert.Contains("Tệp CSV (*.csv)", viCsvFilter);
        Assert.Equal("Lưu bảng tính", viTitle);
        Assert.Equal("Lưu thành...", viSaveAsTitle);
        Assert.Contains("lỗi bảng tính", viErr);

        // en-US
        Assert.Contains("Excel Workbook (*.xlsx)", RSpreadsheetLocalizedStrings.GetSaveFileDialogFilter("en-US", "xlsx"));
        Assert.Contains("CSV File (*.csv)", RSpreadsheetLocalizedStrings.GetSaveFileDialogFilter("en-US", "csv"));
        Assert.Equal("Save Workbook", RSpreadsheetLocalizedStrings.GetSaveFileDialogTitle("en-US", saveAs: false));
        Assert.Equal("Save As", RSpreadsheetLocalizedStrings.GetSaveFileDialogTitle("en-US", saveAs: true));
        Assert.Contains("unexpected spreadsheet error", RSpreadsheetLocalizedStrings.GetUnexpectedErrorMessage("en-US"));

        // zh-CN
        Assert.Contains("Excel 工作簿 (*.xlsx)", RSpreadsheetLocalizedStrings.GetSaveFileDialogFilter("zh-CN", "xlsx"));
        Assert.Contains("CSV 文件 (*.csv)", RSpreadsheetLocalizedStrings.GetSaveFileDialogFilter("zh-CN", "csv"));
        Assert.Equal("保存工作簿", RSpreadsheetLocalizedStrings.GetSaveFileDialogTitle("zh-CN", saveAs: false));
        Assert.Equal("另存为", RSpreadsheetLocalizedStrings.GetSaveFileDialogTitle("zh-CN", saveAs: true));
        Assert.Contains("表格错误", RSpreadsheetLocalizedStrings.GetUnexpectedErrorMessage("zh-CN"));
    }

    [Fact]
    public void AtomicFileWriter_HandlesLongTargetFilenameAndHiddenTargetFile()
    {
        string tempDir = Path.Combine(Path.GetTempPath(), $"rs-atomic-long-{Guid.NewGuid():N}");
        Directory.CreateDirectory(tempDir);
        try
        {
            // 1. Long valid NTFS filename (>205 chars) would overflow a +52 char temp suffix;
            //    short 15-char sibling temp name succeeds without PathTooLongException.
            string longName = new string('a', 190) + "_report.xlsx";
            string longTarget = Path.Combine(tempDir, longName);
            byte[] payload = "long-filename-ok"u8.ToArray();
            AtomicFileWriter.WriteAllBytesAtomic(longTarget, payload);
            Assert.Equal(payload, File.ReadAllBytes(longTarget));
            Assert.Single(Directory.GetFiles(tempDir));

            // 2. Existing Hidden target file is replaced atomically via File.Replace without error.
            string hiddenTarget = Path.Combine(tempDir, "hidden-book.xlsx");
            File.WriteAllBytes(hiddenTarget, "old-hidden"u8.ToArray());
            File.SetAttributes(hiddenTarget, File.GetAttributes(hiddenTarget) | FileAttributes.Hidden);
            byte[] updated = "new-hidden-v2"u8.ToArray();
            AtomicFileWriter.WriteAllBytesAtomic(hiddenTarget, updated);
            Assert.Equal(updated, File.ReadAllBytes(hiddenTarget));
        }
        finally
        {
            TryDeleteDirectory(tempDir);
        }
    }

    private static void TryDeleteDirectory(string path)
    {
        for (int i = 0; i < 5; i++)
        {
            try
            {
                if (Directory.Exists(path))
                {
                    Directory.Delete(path, recursive: true);
                }

                return;
            }
            catch (IOException)
            {
                Thread.Sleep(50);
            }
            catch (UnauthorizedAccessException)
            {
                Thread.Sleep(50);
            }
        }
    }
}
