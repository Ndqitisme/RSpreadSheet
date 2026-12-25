using System.Collections.Concurrent;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;

namespace RSpreadsheet.WinForms;

/// <summary>
/// Internal abstraction for marshaling STA-bound WebView2 COM calls onto the owning WinForms UI thread.
/// </summary>
internal interface IUiThreadInvoker
{
    /// <summary>Executes <paramref name="action"/> synchronously on the UI/STA thread.</summary>
    void Invoke(Action action);

    /// <summary>Executes <paramref name="func"/> synchronously on the UI/STA thread and returns its value.</summary>
    T Invoke<T>(Func<T> func);

    /// <summary>
    /// Executes <paramref name="action"/> on the UI/STA thread for best-effort cleanup (e.g. closing COM handles
    /// during disposal or background continuation <c>finally</c> blocks).
    /// </summary>
    void InvokeForCleanup(Action action);
}

/// <summary>
/// Abstraction over <see cref="CoreWebView2SharedBuffer"/> enabling leak-proof lifecycle
/// management and deterministic unit testing.
/// </summary>
public interface ISharedBufferHandle : IDisposable
{
    /// <summary>Gets the allocated shared memory buffer size in bytes.</summary>
    ulong Size { get; }

    /// <summary>Opens a writable <see cref="Stream"/> over the shared memory region.</summary>
    Stream OpenStream();

    /// <summary>Explicitly closes the OS shared memory handle.</summary>
    void Close();
}

/// <summary>
/// Abstraction over <see cref="CoreWebView2Environment.CreateSharedBuffer"/> and
/// <see cref="CoreWebView2.PostSharedBufferToScript"/>.
/// </summary>
public interface ISharedBufferHost
{
    /// <summary>Allocates a shared memory buffer of <paramref name="size"/> bytes.</summary>
    ISharedBufferHandle CreateBuffer(ulong size);

    /// <summary>Posts <paramref name="buffer"/> to script with JSON metadata.</summary>
    void PostBufferToScript(ISharedBufferHandle buffer, CoreWebView2SharedBufferAccess access, string additionalDataJson);
}

/// <summary>
/// Production <see cref="ISharedBufferHandle"/> wrapping <see cref="CoreWebView2SharedBuffer"/>.
/// Guarantees <see cref="CoreWebView2SharedBuffer.Close"/> and <see cref="CoreWebView2SharedBuffer.Dispose()"/>
/// are invoked at most once and always marshaled onto the owning STA UI thread.
/// </summary>
internal sealed class WebView2SharedBufferHandle : ISharedBufferHandle
{
    private readonly IUiThreadInvoker _uiInvoker;
    private int _closed;

    public WebView2SharedBufferHandle(CoreWebView2SharedBuffer inner, IUiThreadInvoker uiInvoker)
    {
        Inner = inner ?? throw new ArgumentNullException(nameof(inner));
        _uiInvoker = uiInvoker ?? throw new ArgumentNullException(nameof(uiInvoker));
    }

    public CoreWebView2SharedBuffer Inner { get; }

    public ulong Size => _uiInvoker.Invoke(() => Inner.Size);

    public Stream OpenStream() => _uiInvoker.Invoke(() => Inner.OpenStream());

    public void Close()
    {
        if (Interlocked.Exchange(ref _closed, 1) != 0)
        {
            return;
        }

        _uiInvoker.InvokeForCleanup(() =>
        {
            try
            {
                Inner.Close();
            }
            finally
            {
                Inner.Dispose();
            }
        });
    }

    public void Dispose() => Close();
}

/// <summary>
/// Production <see cref="ISharedBufferHost"/> backed by live <see cref="CoreWebView2Environment"/> and <see cref="CoreWebView2"/>,
/// marshaling every COM call onto the owning STA UI thread.
/// </summary>
internal sealed class WebView2SharedBufferHost : ISharedBufferHost
{
    private readonly CoreWebView2Environment _environment;
    private readonly CoreWebView2 _webView;
    private readonly IUiThreadInvoker _uiInvoker;

    public WebView2SharedBufferHost(
        CoreWebView2Environment environment,
        CoreWebView2 webView,
        IUiThreadInvoker uiInvoker)
    {
        _environment = environment ?? throw new ArgumentNullException(nameof(environment));
        _webView = webView ?? throw new ArgumentNullException(nameof(webView));
        _uiInvoker = uiInvoker ?? throw new ArgumentNullException(nameof(uiInvoker));
    }

    public ISharedBufferHandle CreateBuffer(ulong size) =>
        _uiInvoker.Invoke(() =>
        {
            CoreWebView2SharedBuffer native = _environment.CreateSharedBuffer(size);
            return (ISharedBufferHandle)new WebView2SharedBufferHandle(native, _uiInvoker);
        });

    public void PostBufferToScript(
        ISharedBufferHandle buffer,
        CoreWebView2SharedBufferAccess access,
        string additionalDataJson)
    {
        if (buffer is not WebView2SharedBufferHandle wrapped)
        {
            throw new ArgumentException("Buffer must be created by WebView2SharedBufferHost.", nameof(buffer));
        }

        _uiInvoker.Invoke(() => _webView.PostSharedBufferToScript(wrapped.Inner, access, additionalDataJson));
    }
}

/// <summary>
/// Manages zero-copy <see cref="CoreWebView2SharedBuffer"/> transfers to script with strict
/// <c>try/finally</c> cleanup so shared memory handles never leak on ACK, timeout, cancellation,
/// host errors, or control disposal, while respecting STA/UI thread affinity for COM handles.
/// </summary>
public sealed class SharedBufferTransfer : IDisposable
{
    private readonly ISharedBufferHost _host;
    private readonly RSpreadsheetRpcChannel _rpcChannel;
    private readonly IUiThreadInvoker? _uiInvoker;
    private readonly Func<int> _getMaxBufferBytes;
    private readonly ConcurrentDictionary<string, ActiveBufferEntry> _activeBuffers = new(StringComparer.Ordinal);
    private long _nextTransferId;
    private int _disposed;

    /// <summary>
    /// Initializes a new instance of <see cref="SharedBufferTransfer"/>.
    /// </summary>
    /// <param name="host">Shared buffer allocator and poster.</param>
    /// <param name="rpcChannel">Correlated RPC channel receiving script ACK responses.</param>
    /// <param name="maxBufferBytes">Maximum permitted transfer payload in bytes (anti-OOM guard).</param>
    public SharedBufferTransfer(
        ISharedBufferHost host,
        RSpreadsheetRpcChannel rpcChannel,
        int maxBufferBytes = RSpreadsheetBridgeProtocol.DefaultMaxBufferBytes)
        : this(host, rpcChannel, () => maxBufferBytes, uiInvoker: null)
    {
        if (maxBufferBytes <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(maxBufferBytes), maxBufferBytes, "maxBufferBytes must be > 0.");
        }
    }

    internal SharedBufferTransfer(
        ISharedBufferHost host,
        RSpreadsheetRpcChannel rpcChannel,
        Func<int> getMaxBufferBytes,
        IUiThreadInvoker? uiInvoker)
    {
        _host = host ?? throw new ArgumentNullException(nameof(host));
        _rpcChannel = rpcChannel ?? throw new ArgumentNullException(nameof(rpcChannel));
        _getMaxBufferBytes = getMaxBufferBytes ?? throw new ArgumentNullException(nameof(getMaxBufferBytes));
        _uiInvoker = uiInvoker;
    }

    /// <summary>Gets the count of shared memory buffers currently open and awaiting ACK/release.</summary>
    public int ActiveBufferCount => _activeBuffers.Count;

    /// <summary>Gets a value indicating whether this transfer manager has been disposed.</summary>
    public bool IsDisposed => Volatile.Read(ref _disposed) != 0;

    /// <summary>
    /// Copies <paramref name="payload"/> into a <see cref="CoreWebView2SharedBuffer"/>, posts it to JS,
    /// awaits the correlated ACK response, and deterministically closes and disposes the buffer in <c>finally</c>.
    /// </summary>
    public async Task<JsonElement?> TransferAndAwaitAckAsync(
        ReadOnlyMemory<byte> payload,
        string fileName,
        bool recalculate = false,
        TimeSpan? timeout = null,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(IsDisposed, this);

        if (payload.Length == 0)
        {
            throw new ArgumentException("SharedBufferTransfer requires a non-empty payload.", nameof(payload));
        }

        RSpreadsheetBridgeProtocol.ValidateBufferSize(payload.Length, _getMaxBufferBytes());
        cancellationToken.ThrowIfCancellationRequested();

        TimeSpan effectiveTimeout = timeout ?? RSpreadsheetBridgeProtocol.DefaultRequestTimeout;
        if (effectiveTimeout <= TimeSpan.Zero)
        {
            throw new ArgumentOutOfRangeException(nameof(timeout), effectiveTimeout, "Transfer timeout must be > 0.");
        }

        string transferId = $"sb-{Interlocked.Increment(ref _nextTransferId)}";
        TaskCompletionSource<JsonElement?> ackTcs = _rpcChannel.RegisterExternalWaiter(transferId);

        ISharedBufferHandle? buffer = null;
        ActiveBufferEntry? entry = null;

        try
        {
            string additionalDataJson = JsonSerializer.Serialize(
                new
                {
                    transferId,
                    kind = "load-bytes",
                    fileName = string.IsNullOrWhiteSpace(fileName) ? "workbook.xlsx" : fileName,
                    byteLength = payload.Length,
                    recalculate,
                },
                RSpreadsheetBridgeProtocol.JsonOptions);

            void AllocateWriteAndPost()
            {
                buffer = _host.CreateBuffer((ulong)payload.Length);
                entry = new ActiveBufferEntry(buffer, _uiInvoker);

                if (!_activeBuffers.TryAdd(transferId, entry))
                {
                    entry.CloseOnce();
                    throw new InvalidOperationException($"Duplicate shared buffer transfer ID '{transferId}'.");
                }

                if (IsDisposed)
                {
                    throw new ObjectDisposedException(nameof(SharedBufferTransfer));
                }

                using (Stream stream = buffer.OpenStream())
                {
                    stream.Write(payload.Span);
                    stream.Flush();
                }

                _host.PostBufferToScript(buffer, CoreWebView2SharedBufferAccess.ReadOnly, additionalDataJson);
            }

            if (_uiInvoker is not null)
            {
                _uiInvoker.Invoke(AllocateWriteAndPost);
            }
            else
            {
                AllocateWriteAndPost();
            }

            return await _rpcChannel.AwaitCorrelatedAsync(
                transferId,
                $"SharedBufferTransfer({fileName})",
                ackTcs,
                effectiveTimeout,
                cancellationToken);
        }
        finally
        {
            _rpcChannel.RemoveExternalWaiter(transferId);

            if (_activeBuffers.TryRemove(transferId, out ActiveBufferEntry? removed))
            {
                removed.CloseOnce();
            }
            else if (entry is not null)
            {
                entry.CloseOnce();
            }
            else if (buffer is not null)
            {
                CloseHandleSafely(buffer, _uiInvoker);
            }
        }
    }

    /// <summary>
    /// Immediately closes and disposes all active shared memory handles and rejects new transfers.
    /// </summary>
    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0)
        {
            return;
        }

        foreach (KeyValuePair<string, ActiveBufferEntry> pair in _activeBuffers)
        {
            if (_activeBuffers.TryRemove(pair.Key, out ActiveBufferEntry? entry))
            {
                entry.CloseOnce();
            }
        }
    }

    private static void CloseHandleSafely(ISharedBufferHandle handle, IUiThreadInvoker? uiInvoker)
    {
        void DoClose()
        {
            try
            {
                handle.Close();
            }
            finally
            {
                handle.Dispose();
            }
        }

        if (uiInvoker is not null)
        {
            uiInvoker.InvokeForCleanup(DoClose);
        }
        else
        {
            DoClose();
        }
    }

    private sealed class ActiveBufferEntry
    {
        private readonly ISharedBufferHandle _handle;
        private readonly IUiThreadInvoker? _uiInvoker;
        private int _closed;

        public ActiveBufferEntry(ISharedBufferHandle handle, IUiThreadInvoker? uiInvoker)
        {
            _handle = handle;
            _uiInvoker = uiInvoker;
        }

        public void CloseOnce()
        {
            if (Interlocked.Exchange(ref _closed, 1) != 0)
            {
                return;
            }

            CloseHandleSafely(_handle, _uiInvoker);
        }
    }
}
