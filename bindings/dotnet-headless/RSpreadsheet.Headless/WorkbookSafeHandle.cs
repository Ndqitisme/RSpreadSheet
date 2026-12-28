using Microsoft.Win32.SafeHandles;

namespace RSpreadsheet.Headless;

/// <summary>
/// SafeHandle owning a native <c>RsWorkbook*</c> pointer allocated by <c>rspreadsheet_ffi</c>.
/// </summary>
internal sealed class WorkbookSafeHandle : SafeHandleZeroOrMinusOneIsInvalid
{
    public WorkbookSafeHandle()
        : base(ownsHandle: true)
    {
    }

    public WorkbookSafeHandle(IntPtr existingHandle)
        : base(ownsHandle: true)
    {
        SetHandle(existingHandle);
    }

    protected override bool ReleaseHandle()
    {
        NativeMethods.rs_workbook_free(handle);
        return true;
    }
}
