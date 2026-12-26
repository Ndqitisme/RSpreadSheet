# Runs a program on its own Windows desktop, so its windows do not appear on the user's screen.
# It ends with this script's input: closing it stops the program and everything it started.
param([string]$Command)
Add-Type @'
using System;
using System.Runtime.InteropServices;
public static class Hidden {
  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
  struct Startup { public int cb; public string r, desktop, title; public int x, y, w, h, cx, cy, fill, flags; public short show, r2; public IntPtr r3, i, o, e; }
  [StructLayout(LayoutKind.Sequential)] public struct Info { public IntPtr process, thread; public int pid, tid; }
  [StructLayout(LayoutKind.Sequential)] struct Limits { public long a, b; public uint flags; public UIntPtr c, d; public uint e; public UIntPtr f; public uint g, h; public ulong i1, i2, i3, i4, i5, i6; public UIntPtr j, k, l, m; }
  [DllImport("user32", SetLastError = true, CharSet = CharSet.Unicode)] static extern IntPtr CreateDesktop(string name, IntPtr d, IntPtr m, int f, uint access, IntPtr s);
  [DllImport("kernel32", SetLastError = true, CharSet = CharSet.Unicode)] static extern bool CreateProcess(string app, string cmd, IntPtr p, IntPtr t, bool inherit, int flags, IntPtr env, string dir, ref Startup s, out Info i);
  [DllImport("kernel32")] static extern IntPtr CreateJobObject(IntPtr s, string n);
  [DllImport("kernel32")] static extern bool SetInformationJobObject(IntPtr job, int kind, ref Limits l, int size);
  [DllImport("kernel32")] static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);
  [DllImport("kernel32")] static extern int ResumeThread(IntPtr t);
  public static void Start(string cmd) {
    string name = "rs-e2e-" + System.Diagnostics.Process.GetCurrentProcess().Id;
    if (CreateDesktop(name, IntPtr.Zero, IntPtr.Zero, 0, 0x10000000, IntPtr.Zero) == IntPtr.Zero) throw new System.ComponentModel.Win32Exception();
    IntPtr job = CreateJobObject(IntPtr.Zero, null);
    var l = new Limits { flags = 0x2000 }; // kill on close
    SetInformationJobObject(job, 9, ref l, Marshal.SizeOf(l));
    var s = new Startup { desktop = name }; s.cb = Marshal.SizeOf(s);
    Info i;
    if (!CreateProcess(null, cmd, IntPtr.Zero, IntPtr.Zero, false, 4, IntPtr.Zero, null, ref s, out i)) throw new System.ComponentModel.Win32Exception();
    AssignProcessToJobObject(job, i.process);
    ResumeThread(i.thread);
  }
}
'@
[Hidden]::Start($Command)
[Console]::In.ReadToEnd() | Out-Null
