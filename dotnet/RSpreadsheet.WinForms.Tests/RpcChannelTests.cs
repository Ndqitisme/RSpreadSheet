using System.Text.Json;
using Xunit;

namespace RSpreadsheet.WinForms.Tests;

public sealed class RpcChannelTests
{
    [Fact]
    public async Task SendRequestAsync_CorrelatesOutOfOrderResponses()
    {
        var sentIds = new List<string>();
        using var channel = new RSpreadsheetRpcChannel(json =>
        {
            using JsonDocument doc = JsonDocument.Parse(json);
            sentIds.Add(doc.RootElement.GetProperty("requestId").GetString()!);
        });

        Task<JsonElement?> t1 = channel.SendRequestRawAsync("op1");
        Task<JsonElement?> t2 = channel.SendRequestRawAsync("op2");
        Task<JsonElement?> t3 = channel.SendRequestRawAsync("op3");

        Assert.Equal(3, sentIds.Count);
        Assert.Equal(3, channel.PendingRequestCount);

        // Complete out of order: 3 -> 1 -> 2
        channel.HandleIncomingMessage($$$"""{"type":"response","requestId":"{{{sentIds[2]}}}","ok":true,"result":{"n":30}}""");
        channel.HandleIncomingMessage($$$"""{"type":"response","requestId":"{{{sentIds[0]}}}","ok":true,"result":{"n":10}}""");
        channel.HandleIncomingMessage($$$"""{"type":"response","requestId":"{{{sentIds[1]}}}","ok":true,"result":{"n":20}}""");

        JsonElement? r1 = await t1;
        JsonElement? r2 = await t2;
        JsonElement? r3 = await t3;

        Assert.Equal(10, r1!.Value.GetProperty("n").GetInt32());
        Assert.Equal(20, r2!.Value.GetProperty("n").GetInt32());
        Assert.Equal(30, r3!.Value.GetProperty("n").GetInt32());
        Assert.Equal(0, channel.PendingRequestCount);
    }

    [Fact]
    public async Task SendRequestAsync_MapsRemoteErrorToBridgeException()
    {
        string? capturedId = null;
        using var channel = new RSpreadsheetRpcChannel(json =>
        {
            using JsonDocument doc = JsonDocument.Parse(json);
            capturedId = doc.RootElement.GetProperty("requestId").GetString();
        });

        Task<RSpreadsheetCellSnapshot> task = channel.SendRequestAsync<RSpreadsheetCellSnapshot>("getCellSnapshot");
        Assert.NotNull(capturedId);

        channel.HandleIncomingMessage($$"""
        {
          "type": "response",
          "requestId": "{{capturedId}}",
          "ok": false,
          "error": {
            "code": "INVALID_COORD",
            "message": "Row index out of bounds",
            "source": "data",
            "retryable": false
          }
        }
        """);

        RSpreadsheetBridgeException ex = await Assert.ThrowsAsync<RSpreadsheetBridgeException>(() => task);
        Assert.Equal("INVALID_COORD", ex.ErrorCode);
        Assert.Equal("data", ex.SourceArea);
        Assert.False(ex.Retryable);
        Assert.Contains("Row index out of bounds", ex.Message);
        Assert.Equal(0, channel.PendingRequestCount);
    }

    [Fact]
    public async Task SendRequestAsync_TimesOutAndCleansPendingEntry()
    {
        using var channel = new RSpreadsheetRpcChannel(_ => { });

        await Assert.ThrowsAsync<TimeoutException>(() =>
            channel.SendRequestRawAsync("slowOp", timeout: TimeSpan.FromMilliseconds(60)));

        Assert.Equal(0, channel.PendingRequestCount);
    }

    [Fact]
    public async Task SendRequestAsync_CancelsPromptlyAndCleansPendingEntry()
    {
        using var channel = new RSpreadsheetRpcChannel(_ => { });
        using var cts = new CancellationTokenSource();

        Task<JsonElement?> task = channel.SendRequestRawAsync(
            "cancellableOp",
            timeout: TimeSpan.FromSeconds(10),
            cancellationToken: cts.Token);

        Assert.Equal(1, channel.PendingRequestCount);
        cts.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => task);
        Assert.Equal(0, channel.PendingRequestCount);
    }

    [Fact]
    public async Task Dispose_FaultsAllPendingRequestsAndRejectsFurtherSends()
    {
        var channel = new RSpreadsheetRpcChannel(_ => { });
        Task<JsonElement?> pending1 = channel.SendRequestRawAsync("op1", timeout: TimeSpan.FromSeconds(30));
        Task<JsonElement?> pending2 = channel.SendRequestRawAsync("op2", timeout: TimeSpan.FromSeconds(30));

        Assert.Equal(2, channel.PendingRequestCount);

        channel.Dispose();

        await Assert.ThrowsAsync<ObjectDisposedException>(() => pending1);
        await Assert.ThrowsAsync<ObjectDisposedException>(() => pending2);
        Assert.Equal(0, channel.PendingRequestCount);
        Assert.True(channel.IsDisposed);

        await Assert.ThrowsAsync<ObjectDisposedException>(() => channel.SendRequestRawAsync("afterDispose"));
    }

    [Fact]
    public void HandleIncomingMessage_RoutesEventsAndReportsMalformedJson()
    {
        var events = new List<(string Name, string? Kind)>();
        var errors = new List<RSpreadsheetErrorEventArgs>();

        using var channel = new RSpreadsheetRpcChannel(
            _ => { },
            onEventReceived: (name, payload) =>
            {
                string? kind = payload.HasValue && payload.Value.TryGetProperty("kind", out JsonElement k)
                    ? k.GetString()
                    : null;
                events.Add((name, kind));
            },
            onProtocolError: err => errors.Add(err));

        channel.HandleIncomingMessage("""{"type":"event","event":"rs-cell-change","payload":{"kind":"cell-input","sheetIndex":0}}""");
        channel.HandleIncomingMessage("""{"type":"event","event":"rs-sheet-change","payload":{"kind":"add","activeSheetIndex":1}}""");
        channel.HandleIncomingMessage("{not-valid-json");
        channel.HandleIncomingMessage("");

        Assert.Equal(2, events.Count);
        Assert.Equal(("rs-cell-change", "cell-input"), events[0]);
        Assert.Equal(("rs-sheet-change", "add"), events[1]);

        Assert.Equal(2, errors.Count);
        Assert.Equal("INVALID_JSON", errors[0].Code);
        Assert.Equal("EMPTY_MESSAGE", errors[1].Code);
    }

    [Theory]
    [InlineData(-1, 1024)]
    [InlineData(1025, 1024)]
    [InlineData(512 * 1024 * 1024 + 1, RSpreadsheetBridgeProtocol.DefaultMaxBufferBytes)]
    public void ValidateBufferSize_RejectsNegativeAndOversizedPayloads(long length, long limit)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => RSpreadsheetBridgeProtocol.ValidateBufferSize(length, limit));
    }

    [Theory]
    [InlineData(0, 1024)]
    [InlineData(1024, 1024)]
    [InlineData(512 * 1024 * 1024, RSpreadsheetBridgeProtocol.DefaultMaxBufferBytes)]
    public void ValidateBufferSize_AllowsWithinBounds(long length, long limit)
    {
        RSpreadsheetBridgeProtocol.ValidateBufferSize(length, limit);
    }
}
