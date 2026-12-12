using SteamReviewToolkit.Core;
using Xunit;

namespace SteamReviewToolkit.Tests;

public class ReviewFormattingTests
{
    [Fact]
    public void WarnsAboutLiteralTagsSplitAcrossRunsWithoutFlaggingCodeSamples()
    {
        var plain = new ReviewParagraph(new[] { new TextRun("Example ["), new TextRun("B]", TextStyle.Bold) });
        Assert.Equal((2, "[B]"), BbCodeWriter.FindLiteralTag(new[] { Paragraph("Code [b] sample", ParagraphKind.Code), plain }));
        Assert.Null(BbCodeWriter.FindLiteralTag(new[] { Paragraph("Code [b] sample", ParagraphKind.Code), Paragraph("[Chapter]") }));
        Assert.Equal((1, "[/code]"), BbCodeWriter.FindLiteralTag(new[] { Paragraph("Code [/code] sample", ParagraphKind.Code) }));
    }

    [Theory]
    [InlineData(PreviewStyle.StorePage)]
    [InlineData(PreviewStyle.FullReview)]
    public void PreviewNestsMixedListsAndHonorsRestarts(PreviewStyle style)
    {
        var paragraphs = new[]
        {
            Paragraph("Outer", ParagraphKind.Bullet),
            new ReviewParagraph(new[] { new TextRun("Inner") }, ParagraphKind.Number, 2),
            new ReviewParagraph(new[] { new TextRun("Restarted") }, ParagraphKind.Number, 2, true),
            Paragraph("Next", ParagraphKind.Bullet),
            Paragraph("After")
        };
        var html = HtmlPreviewWriter.WriteDocument(paragraphs, style);
        Assert.Contains("<ul><li>Outer<ol><li>Inner</li></ol><ol><li>Restarted</li></ol></li><li>Next</li></ul><p>After</p>", html);
    }

    [Theory]
    [InlineData(ParagraphKind.Heading1, "h1")]
    [InlineData(ParagraphKind.Heading2, "h2")]
    [InlineData(ParagraphKind.Heading3, "h3")]
    public void WritesHeadingWithInlineFormatting(ParagraphKind kind, string tag)
    {
        var heading = new ReviewParagraph(new[] { new TextRun("Title "), new TextRun("one", TextStyle.Bold) }, kind);
        Assert.Equal($"[{tag}]Title [b]one[/b][/{tag}]", BbCodeWriter.WriteDocument(new[] { heading }));
    }

    [Fact]
    public void KeepsMultiParagraphQuoteTogetherIncludingBlankLines()
    {
        var paragraphs = new[]
        {
            Paragraph("First", ParagraphKind.Quote, TextStyle.Italic),
            Paragraph("", ParagraphKind.Quote),
            Paragraph("Last\nline", ParagraphKind.Quote),
            Paragraph("Outside")
        };

        Assert.Equal("[quote][i]First[/i]\n\nLast\nline[/quote]\nOutside", BbCodeWriter.WriteDocument(paragraphs));
    }

    [Fact]
    public void KeepsEachLinkTogetherAcrossStyleChangesAndEscapesItsTarget()
    {
        const string link = "https://example.com/a[b] c";
        var text = new[]
        {
            new TextRun("before ", TextStyle.Spoiler),
            new TextRun("bold ", TextStyle.Spoiler | TextStyle.Bold, link),
            new TextRun("plain", TextStyle.Spoiler, link),
            new TextRun(" after", TextStyle.Spoiler)
        };

        Assert.Equal("[spoiler]before [url=https://example.com/a%5Bb%5D%20c][b]bold [/b]plain[/url] after[/spoiler]", BbCodeWriter.Write(text));
    }

    [Fact]
    public void ClosesAndReopensCrossingSpoilerAndEmphasisRanges()
    {
        var text = new[]
        {
            new TextRun("one ", TextStyle.Bold),
            new TextRun("two ", TextStyle.Bold | TextStyle.Spoiler),
            new TextRun("three", TextStyle.Spoiler)
        };
        Assert.Equal("[b]one [/b][spoiler][b]two [/b]three[/spoiler]", BbCodeWriter.Write(text));
    }

    [Fact]
    public void WritesDividerAndPreservesWhitespaceInMonospacedBlock()
    {
        var paragraphs = new[]
        {
            Paragraph("Before"),
            Paragraph("", ParagraphKind.Divider),
            Paragraph("  x\ty", ParagraphKind.Code, TextStyle.Bold),
            Paragraph("  z", ParagraphKind.Code)
        };

        Assert.Equal("Before\n[hr][/hr]\n[code]  x\ty\n  z[/code]", BbCodeWriter.WriteDocument(paragraphs));
    }

    [Fact]
    public void NestsListsAndSeparatesRestartedNumbering()
    {
        var paragraphs = new[]
        {
            Paragraph("one", ParagraphKind.Number, startsList: true),
            Paragraph("nested", ParagraphKind.Bullet, listLevel: 2),
            Paragraph("two", ParagraphKind.Number),
            Paragraph("restart", ParagraphKind.Number, startsList: true),
            Paragraph("")
        };

        Assert.Equal("[olist]\n[*]one\n[list]\n[*]nested\n[/list]\n[*]two\n[/olist]\n[olist]\n[*]restart\n[/olist]\n",
            BbCodeWriter.WriteDocument(paragraphs));
    }

    [Fact]
    public void WritesAListSelectionStartingInsideANestedItem()
    {
        var paragraphs = new[]
        {
            Paragraph("fragment", ParagraphKind.Bullet, listLevel: 2),
            Paragraph("sibling", ParagraphKind.Bullet, listLevel: 2)
        };
        Assert.Equal("[list]\n[*]fragment\n[*]sibling\n[/list]", BbCodeWriter.WriteDocument(paragraphs));
    }

    [Theory]
    [InlineData(7999, false, "7 999 / 8 000")]
    [InlineData(8000, false, "8 000 / 8 000")]
    [InlineData(8001, true, "8 001 / 8 000")]
    public void CountsExportedTagsAndBreaksAtTheLimit(int expected, bool exceedsLimit, string label)
    {
        var bbCode = BbCodeWriter.WriteDocument(new[]
        {
            Paragraph(new string('a', expected - 29)),
            Paragraph("🎮", ParagraphKind.Heading3),
            Paragraph("y", ParagraphKind.Quote)
        });
        var count = new BbCodeCount(bbCode);
        Assert.Equal(expected, count.Length);
        Assert.Equal(exceedsLimit, count.ExceedsLimit);
        Assert.Equal(label, count.ToString());
    }

    private static ReviewParagraph Paragraph(string text, ParagraphKind kind = ParagraphKind.Text,
        TextStyle style = TextStyle.None, int listLevel = 1, bool startsList = false) =>
        new(new[] { new TextRun(text, style) }, kind, listLevel, startsList);
}
