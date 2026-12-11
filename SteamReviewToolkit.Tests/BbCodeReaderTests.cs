using System;
using System.Linq;
using SteamReviewToolkit.Core;
using Xunit;

namespace SteamReviewToolkit.Tests;

public sealed class BbCodeReaderTests
{
    [Fact]
    public void ImportsHeadingsAndNestedInlineFormatting()
    {
        var import = BbCodeReader.Read("[H1]Обзор[/H1]\r\nОткрыто [spoiler][b]тайна[/b][/spoiler].");

        Assert.Equal("Обзор\rОткрыто тайна.", import.Text);
        Assert.Equal(ParagraphKind.Heading1, import.Paragraphs[0].Kind);
        Assert.Equal(TextStyle.Spoiler | TextStyle.Bold, import.Paragraphs[1].Runs.ElementAt(1).Style);
        Assert.True(import.HasConvertedTags);
        Assert.False(import.HasUnconvertedTags);
    }

    [Theory]
    [InlineData("First\nSecond")]
    [InlineData("First\r\n[unknown]Second[/unknown]")]
    [InlineData("[b]Unclosed")]
    public void DoesNotReportConvertibleTagsForPlainTextOrUnsupportedMarkup(string text)
    {
        Assert.False(BbCodeReader.Read(text).HasConvertedTags);
    }

    [Fact]
    public void ImportsNativeListItemsAndNestingWithoutLayoutBreaks()
    {
        var import = BbCodeReader.Read("[olist]\n[*]Alpha\n[list]\n[*]nested\n[/list]\n[*]Beta\n[/olist]\nEnd");

        Assert.Equal("Alpha\rnested\rBeta\rEnd", import.Text);
        Assert.Collection(import.Paragraphs,
            row => Assert.Equal((ParagraphKind.Number, 1, true), (row.Kind, row.ListLevel, row.StartsList)),
            row => Assert.Equal((ParagraphKind.Bullet, 2, true), (row.Kind, row.ListLevel, row.StartsList)),
            row => Assert.Equal((ParagraphKind.Number, 1, false), (row.Kind, row.ListLevel, row.StartsList)),
            row => Assert.Equal(ParagraphKind.Text, row.Kind));
    }

    [Fact]
    public void KeepsCodeLiteralAndPreservesUnsupportedOrMalformedTags()
    {
        var import = BbCodeReader.Read("[code][b]x[/b][/code]\n[hr][/hr]\n[table]value[/table] [b]unfinished");

        Assert.Equal("[b]x[/b]\r\r[table]value[/table] [b]unfinished", import.Text);
        Assert.Equal(ParagraphKind.Code, import.Paragraphs[0].Kind);
        Assert.Equal(ParagraphKind.Divider, import.Paragraphs[1].Kind);
        Assert.True(import.HasUnconvertedTags);
    }

    [Theory]
    [InlineData("first\r[h2]Head[/h2]\r[spoiler]😺[/spoiler]\rlast")]
    [InlineData("[list]\n[*]one\n[*][b]two[/b]\n[/list]")]
    [InlineData("A [h3]Header[/h3] B")]
    [InlineData("[hr][/hr]")]
    public void CleanupEditsProduceTheImportedTextWithoutReplacingSurvivingText(string raw)
    {
        var import = BbCodeReader.Read(raw);
        var result = raw;
        foreach (var edit in import.Edits.Reverse())
            result = result.Substring(0, edit.Start) + edit.Text + result.Substring(edit.End);

        Assert.Equal(import.Text, result);
        Assert.DoesNotContain(import.Edits, edit => edit.Text.Any(character => character != '\r' && character != '\v'));
    }

    [Fact]
    public void ImportsSafeLinksAndLeavesOtherProtocolsLiteral()
    {
        var import = BbCodeReader.Read("[url=https://example.com]site[/url] [url]https://example.org[/url] [url=file:///x]file[/url]");

        Assert.Equal("site https://example.org [url=file:///x]file[/url]", import.Text);
        Assert.Equal("https://example.com/", import.Paragraphs[0].Runs.First().Link);
        Assert.Equal("https://example.org/", import.Paragraphs[0].Runs.ElementAt(2).Link);
        Assert.True(import.HasUnconvertedTags);
    }
}
