using System.Text;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using Xunit;

namespace RSpreadsheet.WinForms.Tests;

public sealed class SharedBufferTransferTests
{
    private sealed class FakeSharedBufferHandle : ISharedBufferHandle
    {
        private readonly byte[] _backing;
        private int _closeCount;
        private int _disposeCount;

        public FakeSharedBufferHandle(ulong size)
        {
            Size = size;
            _backing = new byte[checked((int)size)];
        }

        public ulong Size { get; }
        public int CloseCount => Volatile.Read(ref _closeCount);
        public int DisposeCount => Volatile.Read(ref _disposeCount);
        public byte[] WrittenBytes => _backing;

        public Stream OpenStream() => new MemoryStream(_backing, writable: true);

        public void Close() => Interlocked.Increment(ref _closeCount);

        public void Dispose() => Interlocked.Increment(ref _disposeCount);
    }

    private sealed class FakeSharedBufferHost : ISharedBufferHost
    {
        public List<FakeSharedBufferHandle> CreatedHandles { get; } = [];
        public CoreWebView2SharedBufferAccess? LastAccess { get; private set; }
        public string? LastAdditionalDataJson { get; private set; }
        public Action<FakeSharedBufferHandle, string>? OnPosted { get; set; }

        public ISharedBufferHandle CreateBuffer(ulong size)
        {
            var handle = new FakeSharedBufferHandle(size);
            CreatedHandles.Add(handle);
            return handle;
        }

        public void PostBufferToScript(
            ISharedBufferHandle buffer,
            CoreWebView2SharedBufferAccess access,
            string additionalDataJson)
        {
            LastAccess = access;
            LastAdditionalDataJson = additionalDataJson;
            OnPosted?.Invoke((FakeSharedBufferHandle)buffer, additionalDataJson);
        }
    }

    [Fact]
    public async Task TransferAndAwaitAckAsync_CopiesBytesAndClosesHandleExactlyOnceOnAck()
    {
        var host = new FakeSharedBufferHost();
        using var rpc = new RSpreadsheetRpcChannel(_ => { });
        using var transfer = new SharedBufferTransfer(host, rpc, maxBufferBytes: 1024 * 1024);

        host.OnPosted = (_, metaJson) =>
        {
            using JsonDocument doc = JsonDocument.Parse(metaJson);
            string transferId = doc.RootElement.GetProperty("transferId").GetString()!;
            rpc.HandleIncomingMessage($$$"""{"type":"response","requestId":"{{{transferId}}}","ok":true,"result":{"activeSheetIndex":0,"byteLength":19}}""");
        };

        byte[] payload = Encoding.UTF8.GetBytes("col1,col2\n100,200\n");
        JsonElement? ack = await transfer.TransferAndAwaitAckAsync(payload, "sales.csv");

        Assert.NotNull(ack);
        Assert.Equal(0, transfer.ActiveBufferCount);
        Assert.Equal(0, rpc.PendingRequestCount);
        Assert.Single(host.CreatedHandles);

        FakeSharedBufferHandle handle = host.CreatedHandles[0];
        Assert.Equal(payload, handle.WrittenBytes);
        Assert.Equal(CoreWebView2SharedBufferAccess.ReadOnly, host.LastAccess);
        Assert.Equal(1, handle.CloseCount);
        Assert.Equal(1, handle.DisposeCount);
    }

    [Fact]
    public async Task TransferAndAwaitAckAsync_ClosesHandleExactlyOnceOnTimeout()
    {
        var host = new FakeSharedBufferHost();
        using var rpc = new RSpreadsheetRpcChannel(_ => { });
        using var transfer = new SharedBufferTransfer(host, rpc);

        byte[] payload = [1, 2, 3, 4];

        await Assert.ThrowsAsync<TimeoutException>(() =>
            transfer.TransferAndAwaitAckAsync(payload, "slow.xlsx", timeout: TimeSpan.FromMilliseconds(60)));

        Assert.Equal(0, transfer.ActiveBufferCount);
        Assert.Equal(0, rpc.PendingRequestCount);
        Assert.Single(host.CreatedHandles);
        Assert.Equal(1, host.CreatedHandles[0].CloseCount);
        Assert.Equal(1, host.CreatedHandles[0].DisposeCount);
    }

    [Fact]
    public async Task TransferAndAwaitAckAsync_ClosesHandleExactlyOnceOnCancellation()
    {
        var host = new FakeSharedBufferHost();
        using var rpc = new RSpreadsheetRpcChannel(_ => { });
        using var transfer = new SharedBufferTransfer(host, rpc);
        using var cts = new CancellationTokenSource();

        byte[] payload = [0x50, 0x4B, 0x03, 0x04];
        Task<JsonElement?> task = transfer.TransferAndAwaitAckAsync(
            payload,
            "cancel.xlsx",
            timeout: TimeSpan.FromSeconds(10),
            cancellationToken: cts.Token);

        Assert.Equal(1, transfer.ActiveBufferCount);
        cts.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => task);
        Assert.Equal(0, transfer.ActiveBufferCount);
        Assert.Single(host.CreatedHandles);
        Assert.Equal(1, host.CreatedHandles[0].CloseCount);
        Assert.Equal(1, host.CreatedHandles[0].DisposeCount);
    }

    [Fact]
    public async Task TransferAndAwaitAckAsync_ClosesHandleExactlyOnceWhenPostThrows()
    {
        var host = new FakeSharedBufferHost
        {
            OnPosted = (_, _) => throw new InvalidOperationException("Simulated COM failure"),
        };
        using var rpc = new RSpreadsheetRpcChannel(_ => { });
        using var transfer = new SharedBufferTransfer(host, rpc);

        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            transfer.TransferAndAwaitAckAsync(new byte[] { 10, 20, 30 }, "broken.xlsx"));

        Assert.Equal(0, transfer.ActiveBufferCount);
        Assert.Equal(0, rpc.PendingRequestCount);
        Assert.Single(host.CreatedHandles);
        Assert.Equal(1, host.CreatedHandles[0].CloseCount);
        Assert.Equal(1, host.CreatedHandles[0].DisposeCount);
    }

    [Fact]
    public async Task TransferAndAwaitAckAsync_ClosesHandleExactlyOnceOnRemoteErrorAck()
    {
        var host = new FakeSharedBufferHost();
        using var rpc = new RSpreadsheetRpcChannel(_ => { });
        using var transfer = new SharedBufferTransfer(host, rpc);

        host.OnPosted = (_, metaJson) =>
        {
            using JsonDocument doc = JsonDocument.Parse(metaJson);
            string transferId = doc.RootElement.GetProperty("transferId").GetString()!;
            rpc.HandleIncomingMessage($$$"""{"type":"response","requestId":"{{{transferId}}}","ok":false,"error":{"code":"CORRUPT_ZIP","message":"Invalid archive","source":"data"}}""");
        };

        RSpreadsheetBridgeException ex = await Assert.ThrowsAsync<RSpreadsheetBridgeException>(() =>
            transfer.TransferAndAwaitAckAsync(new byte[] { 1, 2, 3 }, "corrupt.xlsx"));

        Assert.Equal("CORRUPT_ZIP", ex.ErrorCode);
        Assert.Equal(0, transfer.ActiveBufferCount);
        Assert.Single(host.CreatedHandles);
        Assert.Equal(1, host.CreatedHandles[0].CloseCount);
        Assert.Equal(1, host.CreatedHandles[0].DisposeCount);
    }

    [Fact]
    public async Task Dispose_ClosesInFlightBuffersImmediatelyWithoutDoubleClose()
    {
        var host = new FakeSharedBufferHost();
        var rpc = new RSpreadsheetRpcChannel(_ => { });
        var transfer = new SharedBufferTransfer(host, rpc);

        Task<JsonElement?> inFlight = transfer.TransferAndAwaitAckAsync(
            new byte[] { 7, 8, 9 },
            "inflight.xlsx",
            timeout: TimeSpan.FromSeconds(30));

        Assert.Equal(1, transfer.ActiveBufferCount);

        transfer.Dispose();
        rpc.Dispose();

        await Assert.ThrowsAsync<ObjectDisposedException>(() => inFlight);
        Assert.Equal(0, transfer.ActiveBufferCount);
        Assert.Single(host.CreatedHandles);
        Assert.Equal(1, host.CreatedHandles[0].CloseCount);
        Assert.Equal(1, host.CreatedHandles[0].DisposeCount);
    }

    [Fact]
    public async Task TransferAndAwaitAckAsync_RejectsOversizedPayloadBeforeAllocatingBuffer()
    {
        var host = new FakeSharedBufferHost();
        using var rpc = new RSpreadsheetRpcChannel(_ => { });
        using var transfer = new SharedBufferTransfer(host, rpc, maxBufferBytes: 16);

        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() =>
            transfer.TransferAndAwaitAckAsync(new byte[17], "too-large.xlsx"));

        Assert.Empty(host.CreatedHandles);
        Assert.Equal(0, transfer.ActiveBufferCount);
    }

    [Fact]
    public async Task TransferAndAwaitAckAsync_RejectsEmptyPayload()
    {
        var host = new FakeSharedBufferHost();
        using var rpc = new RSpreadsheetRpcChannel(_ => { });
        using var transfer = new SharedBufferTransfer(host, rpc);

        await Assert.ThrowsAsync<ArgumentException>(() =>
            transfer.TransferAndAwaitAckAsync(ReadOnlyMemory<byte>.Empty, "empty.csv"));

        Assert.Empty(host.CreatedHandles);
    }

    [Fact]
    public async Task TransferAndAwaitAckAsync_MarshalsAllHandleAndHostCallsToStaThreadWhenCalledFromMta()
    {
        using var staDispatcher = new DedicatedStaInvoker();
        var observedThreads = new System.Collections.Concurrent.ConcurrentQueue<(string Op, int ThreadId, ApartmentState Apt)>();

        var host = new ThreadTrackingSharedBufferHost(observedThreads);
        using var rpc = new RSpreadsheetRpcChannel(_ => { });
        using var transfer = new SharedBufferTransfer(host, rpc, () => 1024 * 1024, staDispatcher);

        host.OnPosted = (handle, metaJson) =>
        {
            using JsonDocument doc = JsonDocument.Parse(metaJson);
            string transferId = doc.RootElement.GetProperty("transferId").GetString()!;
            // Simulate WebView2 ACK arriving from a background thread
            _ = Task.Run(async () =>
            {
                await Task.Delay(20);
                rpc.HandleIncomingMessage($$$"""{"type":"response","requestId":"{{{transferId}}}","ok":true,"result":{"activeSheetIndex":0,"byteLength":4}}""");
            });
        };

        // Call TransferAndAwaitAckAsync from a ThreadPool (MTA) thread
        await Task.Run(() => transfer.TransferAndAwaitAckAsync(new byte[] { 1, 2, 3, 4 }, "mta-test.xlsx"));

        Assert.Equal(0, transfer.ActiveBufferCount);
        Assert.NotEmpty(observedThreads);
        Assert.All(observedThreads, entry =>
        {
            Assert.Equal(staDispatcher.StaThreadId, entry.ThreadId);
            Assert.Equal(ApartmentState.STA, entry.Apt);
        });
        Assert.Contains(observedThreads, e => e.Op == "CreateBuffer");
        Assert.Contains(observedThreads, e => e.Op == "OpenStream");
        Assert.Contains(observedThreads, e => e.Op == "PostBufferToScript");
        Assert.Contains(observedThreads, e => e.Op == "Close");
        Assert.Contains(observedThreads, e => e.Op == "Dispose");
    }

    [Fact]
    public async Task TransferAndAwaitAckAsync_MarshalsCleanupToStaThreadOnTimeout()
    {
        using var staDispatcher = new DedicatedStaInvoker();
        var observedThreads = new System.Collections.Concurrent.ConcurrentQueue<(string Op, int ThreadId, ApartmentState Apt)>();
        var host = new ThreadTrackingSharedBufferHost(observedThreads);
        using var rpc = new RSpreadsheetRpcChannel(_ => { });
        using var transfer = new SharedBufferTransfer(host, rpc, () => 1024 * 1024, staDispatcher);

        await Assert.ThrowsAsync<TimeoutException>(() =>
            Task.Run(() => transfer.TransferAndAwaitAckAsync(new byte[] { 9, 8, 7 }, "timeout.xlsx", timeout: TimeSpan.FromMilliseconds(50))));

        Assert.Contains(observedThreads, e => e.Op == "Close" && e.ThreadId == staDispatcher.StaThreadId && e.Apt == ApartmentState.STA);
        Assert.Contains(observedThreads, e => e.Op == "Dispose" && e.ThreadId == staDispatcher.StaThreadId && e.Apt == ApartmentState.STA);
    }

    private sealed class ThreadTrackingSharedBufferHost : ISharedBufferHost
    {
        private readonly System.Collections.Concurrent.ConcurrentQueue<(string Op, int ThreadId, ApartmentState Apt)> _log;

        public ThreadTrackingSharedBufferHost(System.Collections.Concurrent.ConcurrentQueue<(string Op, int ThreadId, ApartmentState Apt)> log)
        {
            _log = log;
        }

        public Action<ISharedBufferHandle, string>? OnPosted { get; set; }

        public ISharedBufferHandle CreateBuffer(ulong size)
        {
            _log.Enqueue(("CreateBuffer", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
            return new TrackingHandle(size, _log);
        }

        public void PostBufferToScript(ISharedBufferHandle buffer, CoreWebView2SharedBufferAccess access, string additionalDataJson)
        {
            _log.Enqueue(("PostBufferToScript", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
            OnPosted?.Invoke(buffer, additionalDataJson);
        }

        private sealed class TrackingHandle : ISharedBufferHandle
        {
            private readonly byte[] _backing;
            private readonly System.Collections.Concurrent.ConcurrentQueue<(string Op, int ThreadId, ApartmentState Apt)> _log;

            public TrackingHandle(ulong size, System.Collections.Concurrent.ConcurrentQueue<(string Op, int ThreadId, ApartmentState Apt)> log)
            {
                Size = size;
                _backing = new byte[checked((int)size)];
                _log = log;
            }

            public ulong Size { get; }

            public Stream OpenStream()
            {
                _log.Enqueue(("OpenStream", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
                return new MemoryStream(_backing, writable: true);
            }

            public void Close() => _log.Enqueue(("Close", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));

            public void Dispose() => _log.Enqueue(("Dispose", Environment.CurrentManagedThreadId, Thread.CurrentThread.GetApartmentState()));
        }
    }

    private sealed class DedicatedStaInvoker : IUiThreadInvoker, IDisposable
    {
        private readonly System.Collections.Concurrent.BlockingCollection<Action> _queue = new();
        private readonly Thread _thread;

        public DedicatedStaInvoker()
        {
            var ready = new ManualResetEventSlim();
            _thread = new Thread(() =>
            {
                StaThreadId = Environment.CurrentManagedThreadId;
                ready.Set();
                foreach (Action work in _queue.GetConsumingEnumerable())
                {
                    work();
                }
            });
            _thread.SetApartmentState(ApartmentState.STA);
            _thread.Start();
            ready.Wait();
        }

        public int StaThreadId { get; private set; }

        public void Invoke(Action action)
        {
            if (Environment.CurrentManagedThreadId == StaThreadId)
            {
                action();
                return;
            }

            Exception? err = null;
            using var done = new ManualResetEventSlim();
            _queue.Add(() =>
            {
                try { action(); }
                catch (Exception ex) { err = ex; }
                finally { done.Set(); }
            });
            done.Wait();
            if (err is not null)
            {
                System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(err).Throw();
            }
        }

        public T Invoke<T>(Func<T> func)
        {
            T result = default!;
            Invoke(() => result = func());
            return result;
        }

        public void InvokeForCleanup(Action action) => Invoke(action);

        public void Dispose()
        {
            _queue.CompleteAdding();
            _thread.Join(TimeSpan.FromSeconds(5));
            _queue.Dispose();
        }
    }
}
