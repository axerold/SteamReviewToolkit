using System;
using SteamReviewToolkit.Core;
using Xunit;

namespace SteamReviewToolkit.Tests;

public class BbCodeWriterTests
{
    [Theory]
    [InlineData(TextStyle.None, "Игра 🎮")]
    [InlineData(TextStyle.Bold, "[b]Игра 🎮[/b]")]
    [InlineData(TextStyle.Italic, "[i]Игра 🎮[/i]")]
    [InlineData(TextStyle.Underline, "[u]Игра 🎮[/u]")]
    [InlineData(TextStyle.Strikethrough, "[strike]Игра 🎮[/strike]")]
    public void WritesEachSupportedStyle(TextStyle style, string expected)
    {
        Assert.Equal(expected, BbCodeWriter.Write(new[] { new TextRun("Игра 🎮", style) }));
    }

    [Fact]
    public void NestsMixedFormattingInsideBold()
    {
        var runs = new[]
        {
            new TextRun("Очень ", TextStyle.Bold),
            new TextRun("сильный", TextStyle.Bold | TextStyle.Italic),
            new TextRun(" финал", TextStyle.Bold),
            new TextRun(".")
        };

        Assert.Equal("[b]Очень [i]сильный[/i] финал[/b].", BbCodeWriter.Write(runs));
    }

    [Fact]
    public void ReopensAnInnerTagWhenTheOuterStyleEnds()
    {
        var runs = new[]
        {
            new TextRun("A", TextStyle.Bold | TextStyle.Italic | TextStyle.Underline | TextStyle.Strikethrough),
            new TextRun("B", TextStyle.Italic | TextStyle.Underline | TextStyle.Strikethrough)
        };

        Assert.Equal("[b][i][u][strike]A[/strike][/u][/i][/b][i][u][strike]B[/strike][/u][/i]", BbCodeWriter.Write(runs));
    }

    [Fact]
    public void KeepsAdjacentEqualStylesTogetherAndSkipsEmptyRuns()
    {
        var runs = new[]
        {
            new TextRun("A", TextStyle.Bold),
            new TextRun("", TextStyle.Italic),
            new TextRun("B", TextStyle.Bold)
        };

        Assert.Equal("[b]AB[/b]", BbCodeWriter.Write(runs));
    }

    [Fact]
    public void PreservesLineBreaksAndSpaces()
    {
        var runs = new[] { new TextRun("A", TextStyle.Bold), new TextRun("\n\n  B\n C") };

        Assert.Equal("[b]A[/b]\n\n  B\n C", BbCodeWriter.Write(runs));
    }

    [Fact]
    public void WritesEmptyInputAsEmptyText()
    {
        Assert.Equal("", BbCodeWriter.Write(Array.Empty<TextRun>()));
    }
}
