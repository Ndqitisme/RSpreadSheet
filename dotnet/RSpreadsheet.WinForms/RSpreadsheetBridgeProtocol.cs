using System.Collections.Concurrent;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace RSpreadsheet.WinForms;

/// <summary>
/// Strongly-typed JSON-RPC message contracts and safety constants shared between
/// <see cref="RSpreadsheetControl"/> and <c>wwwroot/host-bridge.js</c>.
/// </summary>
public static class RSpreadsheetBridgeProtocol
{
    /// <summary>Default per-request timeout for JSON-RPC bridge calls.</summary>
    public static readonly TimeSpan DefaultRequestTimeout = TimeSpan.FromSeconds(30);

    /// <summary>Default maximum binary transfer size (512 MiB, the largest file RSpreadsheet opens) enforced to prevent OutOfMemoryException.</summary>
    public const int DefaultMaxBufferBytes = 512 * 1024 * 1024;

    /// <summary>Shared JSON serializer options (camelCase, ignore null properties).</summary>
    public static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    };

    /// <summary>
    /// Validates that a binary payload size is non-negative and within <paramref name="maxBufferBytes"/>.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">Thrown when <paramref name="byteLength"/> is negative or exceeds the limit.</exception>
    public static void ValidateBufferSize(long byteLength, long maxBufferBytes = DefaultMaxBufferBytes)
    {
        if (maxBufferBytes <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(maxBufferBytes), maxBufferBytes, "Maximum buffer size must be > 0.");
        }

        if (byteLength < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(byteLength), byteLength, "Buffer length cannot be negative.");
        }

        if (byteLength > maxBufferBytes)
        {
            throw new ArgumentOutOfRangeException(
                nameof(byteLength),
                byteLength,
                $"Payload size ({byteLength:N0} bytes) exceeds the configured safety limit ({maxBufferBytes:N0} bytes).");
        }
    }

    /// <summary>Parses a collaboration state string from JS into <see cref="RSpreadsheetCollabState"/>.</summary>
    public static RSpreadsheetCollabState ParseCollabState(string? state) =>
        state?.Trim().ToLowerInvariant() switch
        {
            "connecting" => RSpreadsheetCollabState.Connecting,
            "connected" => RSpreadsheetCollabState.Connected,
            "reconnecting" => RSpreadsheetCollabState.Reconnecting,
            "error" => RSpreadsheetCollabState.Error,
            _ => RSpreadsheetCollabState.Disconnected,
        };

    /// <summary>Maps a <see cref="RSpreadsheetTheme"/> enum to the HTML <c>theme</c> attribute string.</summary>
    public static string ToProtocolTheme(RSpreadsheetTheme theme) =>
        theme switch
        {
            RSpreadsheetTheme.Dark => "dark",
            RSpreadsheetTheme.Auto => "auto",
            _ => "light",
        };

    /// <summary>Maps a <see cref="RSpreadsheetDisplayMode"/> enum to the HTML <c>mode</c> attribute string.</summary>
    public static string ToProtocolDisplayMode(RSpreadsheetDisplayMode mode) =>
        mode switch
        {
            RSpreadsheetDisplayMode.Table => "table",
            RSpreadsheetDisplayMode.Viewer => "viewer",
            _ => "sheet",
        };

    /// <summary>Maps a <see cref="RSpreadsheetPrintFitMode"/> enum to the JS <c>PrintFitMode</c> literal.</summary>
    public static string ToProtocolFitMode(RSpreadsheetPrintFitMode fitMode) =>
        fitMode switch
        {
            RSpreadsheetPrintFitMode.FitColumns => "fit-columns",
            RSpreadsheetPrintFitMode.FitSheet => "fit-sheet",
            _ => "actual",
        };

    /// <summary>Maps a <see cref="RSpreadsheetCollabAuthKind"/> enum to the JS <c>SyncAuthConfig.kind</c> literal.</summary>
    public static string ToProtocolAuthKind(RSpreadsheetCollabAuthKind authKind) =>
        authKind switch
        {
            RSpreadsheetCollabAuthKind.Pin => "pin",
            RSpreadsheetCollabAuthKind.Bearer => "bearer",
            RSpreadsheetCollabAuthKind.Custom => "custom",
            _ => "none",
        };
}

/// <summary>Outgoing JSON-RPC request envelope posted from C# to JS.</summary>
public sealed class BridgeRequestEnvelope
{
    /// <summary>Gets the envelope discriminator (<c>request</c>).</summary>
    [JsonPropertyName("type")]
    public string Type { get; init; } = "request";

    /// <summary>Gets the unique request correlation identifier.</summary>
    [JsonPropertyName("requestId")]
    public string RequestId { get; init; } = string.Empty;

    /// <summary>Gets the RPC method name.</summary>
    [JsonPropertyName("method")]
    public string Method { get; init; } = string.Empty;

    /// <summary>Gets the optional RPC method parameters.</summary>
    [JsonPropertyName("params")]
    public object? Params { get; init; }
}

/// <summary>Structured error object returned by JS on RPC failure.</summary>
public sealed class BridgeErrorPayload
{
    /// <summary>Gets the error code.</summary>
    [JsonPropertyName("code")]
    public string? Code { get; init; }

    /// <summary>Gets the human-readable error message.</summary>
    [JsonPropertyName("message")]
    public string Message { get; init; } = "Unknown bridge error";

    /// <summary>Gets the subsystem source.</summary>
    [JsonPropertyName("source")]
    public string? Source { get; init; }

    /// <summary>Gets a value indicating whether the operation is retryable.</summary>
    [JsonPropertyName("retryable")]
    public bool Retryable { get; init; }
}

/// <summary>Incoming message envelope received from WebView2 script.</summary>
internal sealed class BridgeIncomingEnvelope
{
    [JsonPropertyName("type")]
    public string? Type { get; init; }

    [JsonPropertyName("requestId")]
    public string? RequestId { get; init; }

    [JsonPropertyName("ok")]
    public bool Ok { get; init; }

    [JsonPropertyName("result")]
    public JsonElement? Result { get; init; }

    [JsonPropertyName("error")]
    public BridgeErrorPayload? Error { get; init; }

    [JsonPropertyName("event")]
    public string? Event { get; init; }

    [JsonPropertyName("payload")]
    public JsonElement? Payload { get; init; }
}

/// <summary>
/// Correlates bidirectional JSON-RPC requests, responses, timeouts, cancellations,
/// events, and disposal cleanup for the WebView2 host bridge.
/// </summary>
public sealed class RSpreadsheetRpcChannel : IDisposable
{
    private readonly Action<string> _postJsonMessage;
    private readonly Action<string, JsonElement?>? _onEventReceived;
    private readonly Action<RSpreadsheetErrorEventArgs>? _onProtocolError;
    private readonly TimeSpan _defaultTimeout;
    private readonly ConcurrentDictionary<string, TaskCompletionSource<JsonElement?>> _pending = new(StringComparer.Ordinal);
    private long _nextRequestId;
    private int _disposed;

    /// <summary>
    /// Initializes a new instance of <see cref="RSpreadsheetRpcChannel"/>.
    /// </summary>
    /// <param name="postJsonMessage">Transport delegate that delivers a serialized JSON string to JS.</param>
    /// <param name="onEventReceived">Optional callback invoked for incoming <c>type="event"</c> messages.</param>
    /// <param name="onProtocolError">Optional callback invoked when an incoming message is malformed.</param>
    /// <param name="defaultTimeout">Optional default timeout when callers omit a specific timeout.</param>
    public RSpreadsheetRpcChannel(
        Action<string> postJsonMessage,
        Action<string, JsonElement?>? onEventReceived = null,
        Action<RSpreadsheetErrorEventArgs>? onProtocolError = null,
        TimeSpan? defaultTimeout = null)
    {
        _postJsonMessage = postJsonMessage ?? throw new ArgumentNullException(nameof(postJsonMessage));
        _onEventReceived = onEventReceived;
        _onProtocolError = onProtocolError;
        _defaultTimeout = defaultTimeout ?? RSpreadsheetBridgeProtocol.DefaultRequestTimeout;

        if (_defaultTimeout <= TimeSpan.Zero)
        {
            throw new ArgumentOutOfRangeException(nameof(defaultTimeout), _defaultTimeout, "Default timeout must be > 0.");
        }
    }

    /// <summary>Gets the number of currently in-flight correlated requests.</summary>
    public int PendingRequestCount => _pending.Count;

    /// <summary>Gets a value indicating whether this channel has been disposed.</summary>
    public bool IsDisposed => Volatile.Read(ref _disposed) != 0;

    /// <summary>
    /// Registers an external waiter (such as a <c>SharedBuffer</c> ACK) that will be resolved
    /// when a matching <c>type="response"</c> arrives for <paramref name="correlationId"/>.
    /// </summary>
    public TaskCompletionSource<JsonElement?> RegisterExternalWaiter(string correlationId)
    {
        ObjectDisposedException.ThrowIf(IsDisposed, this);

        if (string.IsNullOrWhiteSpace(correlationId))
        {
            throw new ArgumentException("Correlation ID must not be empty.", nameof(correlationId));
        }

        var tcs = new TaskCompletionSource<JsonElement?>(TaskCreationOptions.RunContinuationsAsynchronously);
        if (!_pending.TryAdd(correlationId, tcs))
        {
            throw new InvalidOperationException($"Duplicate pending correlation ID '{correlationId}'.");
        }

        // Handle race where Dispose() ran concurrently right after TryAdd.
        if (IsDisposed && _pending.TryRemove(correlationId, out TaskCompletionSource<JsonElement?>? removed))
        {
            removed.TrySetException(new ObjectDisposedException(nameof(RSpreadsheetRpcChannel)));
            throw new ObjectDisposedException(nameof(RSpreadsheetRpcChannel));
        }

        return tcs;
    }

    /// <summary>
    /// Removes a previously registered external waiter without faulting callers if already settled.
    /// </summary>
    public void RemoveExternalWaiter(string correlationId)
    {
        if (!string.IsNullOrEmpty(correlationId))
        {
            _pending.TryRemove(correlationId, out _);
        }
    }

    /// <summary>
    /// Sends a JSON-RPC request and awaits the correlated deserialized response.
    /// </summary>
    public async Task<TResult> SendRequestAsync<TResult>(
        string method,
        object? parameters = null,
        TimeSpan? timeout = null,
        CancellationToken cancellationToken = default)
    {
        JsonElement? element = await SendRequestRawAsync(method, parameters, timeout, cancellationToken).ConfigureAwait(false);
        if (element is null || element.Value.ValueKind is JsonValueKind.Null or JsonValueKind.Undefined)
        {
            throw new RSpreadsheetBridgeException(
                $"Bridge method '{method}' returned an empty result where '{typeof(TResult).Name}' was expected.",
                errorCode: "EMPTY_RESULT",
                sourceArea: "bridge");
        }

        TResult? deserialized = element.Value.Deserialize<TResult>(RSpreadsheetBridgeProtocol.JsonOptions);
        if (deserialized is null)
        {
            throw new RSpreadsheetBridgeException(
                $"Bridge method '{method}' returned a payload that could not be deserialized as '{typeof(TResult).Name}'.",
                errorCode: "DESERIALIZATION_FAILED",
                sourceArea: "bridge");
        }

        return deserialized;
    }

    /// <summary>
    /// Sends a JSON-RPC request and awaits the raw <see cref="JsonElement"/> response.
    /// </summary>
    public async Task<JsonElement?> SendRequestRawAsync(
        string method,
        object? parameters = null,
        TimeSpan? timeout = null,
        CancellationToken cancellationToken = default)
    {
        ObjectDisposedException.ThrowIf(IsDisposed, this);

        if (string.IsNullOrWhiteSpace(method))
        {
            throw new ArgumentException("Method name must not be empty.", nameof(method));
        }

        TimeSpan effectiveTimeout = timeout ?? _defaultTimeout;
        if (effectiveTimeout <= TimeSpan.Zero)
        {
            throw new ArgumentOutOfRangeException(nameof(timeout), effectiveTimeout, "Request timeout must be > 0.");
        }

        cancellationToken.ThrowIfCancellationRequested();

        string requestId = $"req-{Interlocked.Increment(ref _nextRequestId)}";
        TaskCompletionSource<JsonElement?> tcs = RegisterExternalWaiter(requestId);

        var envelope = new BridgeRequestEnvelope
        {
            RequestId = requestId,
            Method = method,
            Params = parameters,
        };

        string json = JsonSerializer.Serialize(envelope, RSpreadsheetBridgeProtocol.JsonOptions);

        try
        {
            _postJsonMessage(json);
        }
        catch (Exception ex)
        {
            _pending.TryRemove(requestId, out _);
            tcs.TrySetException(ex);
            throw;
        }

        return await AwaitCorrelatedAsync(requestId, method, tcs, effectiveTimeout, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Awaits a registered correlation waiter with deterministic timeout and cancellation cleanup.
    /// </summary>
    internal async Task<JsonElement?> AwaitCorrelatedAsync(
        string correlationId,
        string operationName,
        TaskCompletionSource<JsonElement?> tcs,
        TimeSpan timeout,
        CancellationToken cancellationToken)
    {
        using var timeoutCts = new CancellationTokenSource(timeout);
        using var linkedCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, timeoutCts.Token);

        using CancellationTokenRegistration registration = linkedCts.Token.Register(() =>
        {
            if (!_pending.TryRemove(correlationId, out TaskCompletionSource<JsonElement?>? removed))
            {
                return;
            }

            if (cancellationToken.IsCancellationRequested)
            {
                removed.TrySetCanceled(cancellationToken);
            }
            else
            {
                removed.TrySetException(
                    new TimeoutException(
                        $"RSpreadsheet bridge operation '{operationName}' (id={correlationId}) timed out after {timeout.TotalMilliseconds:F0} ms."));
            }
        });

        try
        {
            return await tcs.Task.ConfigureAwait(false);
        }
        finally
        {
            _pending.TryRemove(correlationId, out _);
        }
    }

    /// <summary>
    /// Processes an incoming JSON message received from <c>CoreWebView2.WebMessageReceived</c>.
    /// </summary>
    public void HandleIncomingMessage(string rawJson)
    {
        if (IsDisposed)
        {
            return;
        }

        if (string.IsNullOrWhiteSpace(rawJson))
        {
            _onProtocolError?.Invoke(new RSpreadsheetErrorEventArgs(
                "bridge",
                "EMPTY_MESSAGE",
                "Received empty message from WebView2 host bridge."));
            return;
        }

        BridgeIncomingEnvelope? envelope;
        try
        {
            envelope = JsonSerializer.Deserialize<BridgeIncomingEnvelope>(rawJson, RSpreadsheetBridgeProtocol.JsonOptions);
        }
        catch (JsonException ex)
        {
            _onProtocolError?.Invoke(new RSpreadsheetErrorEventArgs(
                "bridge",
                "INVALID_JSON",
                $"Failed to parse JSON message from host bridge: {ex.Message}",
                retryable: false,
                exception: ex));
            return;
        }

        if (envelope is null || string.IsNullOrWhiteSpace(envelope.Type))
        {
            _onProtocolError?.Invoke(new RSpreadsheetErrorEventArgs(
                "bridge",
                "MALFORMED_ENVELOPE",
                "Incoming bridge message is missing required 'type' property."));
            return;
        }

        if (string.Equals(envelope.Type, "response", StringComparison.Ordinal))
        {
            if (string.IsNullOrWhiteSpace(envelope.RequestId))
            {
                _onProtocolError?.Invoke(new RSpreadsheetErrorEventArgs(
                    "bridge",
                    "MISSING_REQUEST_ID",
                    "Incoming bridge response is missing 'requestId'."));
                return;
            }

            if (!_pending.TryRemove(envelope.RequestId, out TaskCompletionSource<JsonElement?>? tcs))
            {
                return;
            }

            if (envelope.Ok)
            {
                JsonElement? cloned = envelope.Result.HasValue ? envelope.Result.Value.Clone() : null;
                tcs.TrySetResult(cloned);
            }
            else
            {
                BridgeErrorPayload? err = envelope.Error;
                tcs.TrySetException(new RSpreadsheetBridgeException(
                    err?.Message ?? "Remote bridge request failed.",
                    errorCode: err?.Code,
                    sourceArea: err?.Source ?? "bridge",
                    retryable: err?.Retryable ?? false));
            }

            return;
        }

        if (string.Equals(envelope.Type, "event", StringComparison.Ordinal))
        {
            if (string.IsNullOrWhiteSpace(envelope.Event))
            {
                _onProtocolError?.Invoke(new RSpreadsheetErrorEventArgs(
                    "bridge",
                    "MISSING_EVENT_NAME",
                    "Incoming bridge event is missing 'event' name."));
                return;
            }

            JsonElement? clonedPayload = envelope.Payload.HasValue ? envelope.Payload.Value.Clone() : null;
            _onEventReceived?.Invoke(envelope.Event, clonedPayload);
            return;
        }

        _onProtocolError?.Invoke(new RSpreadsheetErrorEventArgs(
            "bridge",
            "UNKNOWN_ENVELOPE_TYPE",
            $"Unsupported bridge message type '{envelope.Type}'."));
    }

    /// <summary>
    /// Cancels and faults all pending requests and prevents subsequent sends.
    /// </summary>
    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0)
        {
            return;
        }

        foreach (KeyValuePair<string, TaskCompletionSource<JsonElement?>> entry in _pending)
        {
            if (_pending.TryRemove(entry.Key, out TaskCompletionSource<JsonElement?>? tcs))
            {
                tcs.TrySetException(new ObjectDisposedException(nameof(RSpreadsheetRpcChannel)));
            }
        }
    }
}
