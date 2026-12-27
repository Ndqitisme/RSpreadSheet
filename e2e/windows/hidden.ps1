# Runs a program on its own Windows desktop (or the current desktop with -CurrentDesktop)
# inside a Win32 Job Object (JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE) for orphan-free cleanup.
# Closing this script's stdin stops the program and everything it started; if the program
# exits first, this script exits immediately with the program's exit code.
param([string]$Command, [switch]$CurrentDesktop)

if ($args -and $args.Count -gt 0) {
  $parts = @()
  if ($Command -and $Command -ne '--') {
    $parts += $Command
  }
  foreach ($arg in $args) {
    if ($parts.Count -eq 0 -and $arg -eq '--') { continue }
    if ($arg -match '\s' -and -not ($arg.StartsWith('"') -and $arg.EndsWith('"'))) {
      $parts += '"' + ($arg -replace '"', '\"') + '"'
    } else {
      $parts += $arg
    }
  }
  $resolvedCommand = ($parts -join ' ').Trim()
} else {
  $resolvedCommand = if ($Command) { $Command.Trim() } else { '' }
}

if ([string]::IsNullOrWhiteSpace($resolvedCommand)) {
  throw 'Usage: hidden.ps1 [-CurrentDesktop] -Command <command-line> | [-- <exe> [args...]]'
}

Add-Type @'
using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;

public static class Hidden {
  [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
  struct Startup { public int cb; public string r, desktop, title; public int x, y, w, h, cx, cy, fill, flags; public short show, r2; public IntPtr r3, i, o, e; }
  [StructLayout(LayoutKind.Sequential)] public struct Info { public IntPtr process, thread; public int pid, tid; }
  [StructLayout(LayoutKind.Sequential)] struct Limits { public long a, b; public uint flags; public UIntPtr c, d; public uint e; public UIntPtr f; public uint g, h; public ulong i1, i2, i3, i4, i5, i6; public UIntPtr j, k, l, m; }
  [StructLayout(LayoutKind.Sequential)] struct BasicAccounting { public long totalUser, totalKernel, periodUser, periodKernel; public uint pageFaults, totalProcs, activeProcs, terminatedProcs; }
  [DllImport("user32", SetLastError = true, CharSet = CharSet.Unicode)] static extern IntPtr CreateDesktop(string name, IntPtr d, IntPtr m, int f, uint access, IntPtr s);
  [DllImport("user32", SetLastError = true)] static extern bool CloseDesktop(IntPtr hDesktop);
  [DllImport("kernel32", SetLastError = true, CharSet = CharSet.Unicode)] static extern bool CreateProcess(string app, string cmd, IntPtr p, IntPtr t, bool inherit, int flags, IntPtr env, string dir, ref Startup s, out Info i);
  [DllImport("kernel32", SetLastError = true)] static extern IntPtr CreateJobObject(IntPtr s, string n);
  [DllImport("kernel32", SetLastError = true)] static extern bool SetInformationJobObject(IntPtr job, int kind, ref Limits l, int size);
  [DllImport("kernel32", SetLastError = true)] static extern bool QueryInformationJobObject(IntPtr job, int kind, out BasicAccounting info, int size, out uint returned);
  [DllImport("kernel32", SetLastError = true)] static extern bool TerminateJobObject(IntPtr job, uint exitCode);
  [DllImport("kernel32", SetLastError = true)] static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);
  [DllImport("kernel32", SetLastError = true)] static extern int ResumeThread(IntPtr t);
  [DllImport("kernel32", SetLastError = true)] static extern uint WaitForSingleObject(IntPtr handle, uint ms);
  [DllImport("kernel32", SetLastError = true)] static extern bool GetExitCodeProcess(IntPtr process, out uint exitCode);
  [DllImport("kernel32", SetLastError = true)] static extern bool TerminateProcess(IntPtr process, uint exitCode);
  [DllImport("kernel32", SetLastError = true)] static extern bool CloseHandle(IntPtr handle);
  [DllImport("kernel32")] static extern IntPtr GetStdHandle(int nStdHandle);
  [DllImport("kernel32")] static extern uint GetFileType(IntPtr hFile);
  [DllImport("kernel32", SetLastError = true)] static extern bool SetHandleInformation(IntPtr hObject, uint dwMask, uint dwFlags);

  public static int Run(string cmd, bool currentDesktop) {
    IntPtr desktop = IntPtr.Zero;
    IntPtr job = IntPtr.Zero;
    Info i = default(Info);
    try {
      string desktopName = null;
      if (!currentDesktop) {
        desktopName = "rs-e2e-" + Process.GetCurrentProcess().Id;
        desktop = CreateDesktop(desktopName, IntPtr.Zero, IntPtr.Zero, 0, 0x10000000, IntPtr.Zero);
        if (desktop == IntPtr.Zero) throw new Win32Exception();
      }
      job = CreateJobObject(IntPtr.Zero, null);
      if (job == IntPtr.Zero) throw new Win32Exception();
      var l = new Limits { flags = 0x2000 }; // JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
      if (!SetInformationJobObject(job, 9, ref l, Marshal.SizeOf(l))) throw new Win32Exception();

      IntPtr stdIn = GetStdHandle(-10);
      IntPtr stdOut = GetStdHandle(-11);
      IntPtr stdErr = GetStdHandle(-12);
      bool hasValidOut = stdOut != IntPtr.Zero && stdOut != new IntPtr(-1);
      bool hasValidErr = stdErr != IntPtr.Zero && stdErr != new IntPtr(-1);
      bool inheritStd = hasValidOut || hasValidErr;

      var s = new Startup { desktop = desktopName };
      s.cb = Marshal.SizeOf(s);
      if (inheritStd) {
        if (stdIn != IntPtr.Zero && stdIn != new IntPtr(-1)) SetHandleInformation(stdIn, 1, 0);
        if (hasValidOut) SetHandleInformation(stdOut, 1, 1);
        if (hasValidErr) SetHandleInformation(stdErr, 1, 1);
        s.flags = 0x100; // STARTF_USESTDHANDLES
        s.i = IntPtr.Zero;
        s.o = hasValidOut ? stdOut : IntPtr.Zero;
        s.e = hasValidErr ? stdErr : IntPtr.Zero;
      }

      if (!CreateProcess(null, cmd, IntPtr.Zero, IntPtr.Zero, inheritStd, 4, IntPtr.Zero, null, ref s, out i))
        throw new Win32Exception();
      if (!AssignProcessToJobObject(job, i.process)) {
        int err = Marshal.GetLastWin32Error();
        TerminateProcess(i.process, 1);
        throw new Win32Exception(err);
      }
      if (ResumeThread(i.thread) < 0) {
        int err = Marshal.GetLastWin32Error();
        TerminateProcess(i.process, 1);
        throw new Win32Exception(err);
      }

      uint stdinType = (stdIn != IntPtr.Zero && stdIn != new IntPtr(-1)) ? GetFileType(stdIn) : 0;
      bool watchStdin = (stdinType == 3) || (!Console.IsInputRedirected && stdinType == 2);
      int stdinClosed = 0;
      if (watchStdin) {
        var reader = new Thread(() => {
          try { Console.In.ReadToEnd(); } catch { }
          Interlocked.Exchange(ref stdinClosed, 1);
        }) { IsBackground = true };
        reader.Start();
      }

      while (Interlocked.CompareExchange(ref stdinClosed, 0, 0) == 0) {
        uint wait = WaitForSingleObject(i.process, 25);
        if (wait == 0) {
          uint code;
          return GetExitCodeProcess(i.process, out code) ? (int)code : 0;
        }
      }
      return 0;
    } finally {
      if (job != IntPtr.Zero) {
        TerminateJobObject(job, 1);
        if (i.process != IntPtr.Zero) WaitForSingleObject(i.process, 5000);
        var sw = Stopwatch.StartNew();
        BasicAccounting acct;
        uint ret;
        int acctSize = Marshal.SizeOf(typeof(BasicAccounting));
        while (sw.ElapsedMilliseconds < 5000 &&
               QueryInformationJobObject(job, 1, out acct, acctSize, out ret) &&
               acct.activeProcs > 0) {
          Thread.Sleep(25);
        }
        CloseHandle(job);
      }
      if (i.thread != IntPtr.Zero) CloseHandle(i.thread);
      if (i.process != IntPtr.Zero) CloseHandle(i.process);
      if (desktop != IntPtr.Zero) CloseDesktop(desktop);
    }
  }
}
'@
exit ([Hidden]::Run($resolvedCommand, $CurrentDesktop.IsPresent))
