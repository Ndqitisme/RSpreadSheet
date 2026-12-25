using Xunit;

namespace RSpreadsheet.WinForms.Tests;

public sealed class PrintAndCollabOptionsTests
{
    [Fact]
    public void PrintOptions_DefaultsToLightPaperAndValidBounds()
    {
        var opts = new RSpreadsheetPrintOptions();

        Assert.True(opts.ForceLightTheme);
        Assert.True(opts.ShouldPrintBackgrounds);
        Assert.True(opts.ShowGridlines);
        Assert.Equal(1.0, opts.ScaleFactor);
        Assert.Equal(RSpreadsheetPaperSize.A4, opts.PaperSize);
        Assert.Equal(RSpreadsheetPrintOrientation.Portrait, opts.Orientation);
        Assert.Equal(RSpreadsheetPrintFitMode.Actual, opts.FitMode);

        opts.Validate();
    }

    [Theory]
    [InlineData(0.0)]
    [InlineData(-0.5)]
    [InlineData(-1.0)]
    [InlineData(0.05)]
    [InlineData(4.01)]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    [InlineData(double.NegativeInfinity)]
    public void PrintOptions_RejectsInvalidScaleFactor(double scale)
    {
        var opts = new RSpreadsheetPrintOptions { ScaleFactor = scale };
        Assert.Throws<ArgumentOutOfRangeException>(() => opts.Validate());
    }

    [Theory]
    [InlineData("top")]
    [InlineData("right")]
    [InlineData("bottom")]
    [InlineData("left")]
    [InlineData("header")]
    [InlineData("footer")]
    public void PrintOptions_RejectsNegativeMargins(string side)
    {
        var opts = new RSpreadsheetPrintOptions();
        switch (side)
        {
            case "top": opts.MarginTopMm = -0.1; break;
            case "right": opts.MarginRightMm = -1.0; break;
            case "bottom": opts.MarginBottomMm = -2.0; break;
            case "left": opts.MarginLeftMm = -0.01; break;
            case "header": opts.MarginHeaderMm = -5.0; break;
            case "footer": opts.MarginFooterMm = -3.0; break;
        }

        Assert.Throws<ArgumentOutOfRangeException>(() => opts.Validate());
    }

    [Fact]
    public void PrintOptions_RejectsMarginsExceedingPaperDimensions()
    {
        var wideMargins = new RSpreadsheetPrintOptions
        {
            PaperSize = RSpreadsheetPaperSize.A4,
            Orientation = RSpreadsheetPrintOrientation.Portrait,
            MarginLeftMm = 110,
            MarginRightMm = 110,
        };
        Assert.Throws<ArgumentOutOfRangeException>(() => wideMargins.Validate());

        var tallMargins = new RSpreadsheetPrintOptions
        {
            PaperSize = RSpreadsheetPaperSize.A4,
            Orientation = RSpreadsheetPrintOrientation.Landscape,
            MarginTopMm = 120,
            MarginBottomMm = 100,
        };
        Assert.Throws<ArgumentOutOfRangeException>(() => tallMargins.Validate());
    }

    [Fact]
    public void PrintOptions_RejectsNegativeRepeatHeaders()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new RSpreadsheetPrintOptions { RepeatHeaderRows = -1 }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new RSpreadsheetPrintOptions { RepeatHeaderCols = -1 }.Validate());
    }

    [Fact]
    public void PrintOptions_ResolvesPortraitAndLandscapePaperDimensions()
    {
        var portraitA4 = new RSpreadsheetPrintOptions
        {
            PaperSize = RSpreadsheetPaperSize.A4,
            Orientation = RSpreadsheetPrintOrientation.Portrait,
        };
        Assert.Equal((210.0, 297.0), portraitA4.ResolvePaperSizeMm());

        var landscapeA4 = new RSpreadsheetPrintOptions
        {
            PaperSize = RSpreadsheetPaperSize.A4,
            Orientation = RSpreadsheetPrintOrientation.Landscape,
        };
        Assert.Equal((297.0, 210.0), landscapeA4.ResolvePaperSizeMm());

        var letter = new RSpreadsheetPrintOptions { PaperSize = RSpreadsheetPaperSize.Letter };
        Assert.Equal((215.9, 279.4), letter.ResolvePaperSizeMm());
    }

    [Fact]
    public void CollabOptions_ValidatesEndpointRoomAuthAndTimeout()
    {
        var valid = new RSpreadsheetCollabOptions
        {
            EndpointUrl = "ws://192.168.1.25:8080/ws",
            RoomId = "budget-q4",
            DisplayName = "Nguyễn Văn A",
            AuthKind = RSpreadsheetCollabAuthKind.Pin,
            AuthToken = "123456",
        };
        valid.Validate();

        Assert.Throws<ArgumentException>(() =>
            new RSpreadsheetCollabOptions { EndpointUrl = "http://localhost:8080", RoomId = "r", DisplayName = "u" }.Validate());
        Assert.Throws<ArgumentException>(() =>
            new RSpreadsheetCollabOptions { EndpointUrl = "wss://host/ws", RoomId = "", DisplayName = "u" }.Validate());
        Assert.Throws<ArgumentException>(() =>
            new RSpreadsheetCollabOptions { EndpointUrl = "wss://host/ws", RoomId = "r", DisplayName = "" }.Validate());
        Assert.Throws<ArgumentException>(() =>
            new RSpreadsheetCollabOptions
            {
                EndpointUrl = "wss://host/ws",
                RoomId = "r",
                DisplayName = "u",
                AuthKind = RSpreadsheetCollabAuthKind.Pin,
                AuthToken = null,
            }.Validate());
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            new RSpreadsheetCollabOptions
            {
                EndpointUrl = "wss://host/ws",
                RoomId = "r",
                DisplayName = "u",
                HandshakeTimeoutMs = 0,
            }.Validate());
    }
}
