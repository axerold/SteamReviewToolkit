using System;
using System.Linq;
using SteamReviewToolkit.Core;
using Xunit;

namespace SteamReviewToolkit.Tests;

public class ReviewAnalysisTests
{
    [Fact]
    public void CountsTheExactExportAndAssignsClosingTagsToThePreviousSection()
    {
        var paragraphs = new[]
        {
            Paragraph("🎮"),
            Paragraph("Combat", ParagraphKind.Heading1),
            Paragraph("first", ParagraphKind.Quote),
            Paragraph("last", ParagraphKind.Quote),
            Paragraph("Boss", ParagraphKind.Heading3),
            Paragraph("move", ParagraphKind.Bullet),
            Paragraph("Weapons", ParagraphKind.Heading2),
            Paragraph("func", ParagraphKind.Code),
            Paragraph("Verdict", ParagraphKind.Heading1),
            Paragraph("", ParagraphKind.Divider)
        };

        var intro = "🎮";
        var combat = "\n[h1]Combat[/h1]\n[quote]first\nlast[/quote]";
        var boss = "\n[h3]Boss[/h3]\n[list]\n[*]move\n[/list]";
        var weapons = "\n[h2]Weapons[/h2]\n[code]func[/code]";
        var verdict = "\n[h1]Verdict[/h1]\n[hr][/hr]";
        var result = ReviewAnalysis.Create(paragraphs);

        Assert.Equal(intro + combat + boss + weapons + verdict, result.BbCode);
        Assert.Equal(BbCodeWriter.WriteDocument(paragraphs), result.BbCode);
        Assert.Equal(result.BbCode.Length, result.Sections.Sum(section => section.OwnLength));
        Assert.Collection(result.Sections,
            row => Assert.Equal((0, -1, 0, intro.Length, intro.Length), Shape(row)),
            row => Assert.Equal((1, -1, 1, combat.Length, combat.Length + boss.Length + weapons.Length), Shape(row)),
            row => Assert.Equal((3, 1, 4, boss.Length, boss.Length), Shape(row)),
            row => Assert.Equal((2, 1, 6, weapons.Length, weapons.Length), Shape(row)),
            row => Assert.Equal((1, -1, 8, verdict.Length, verdict.Length), Shape(row)));
    }

    [Fact]
    public void UsesAPlainTitleEvenWhenHeadingRunsIncludeLinksAndMarkup()
    {
        var heading = new ReviewParagraph(
            new[] { new TextRun("Boss ", TextStyle.Bold), new TextRun("guide", link: "https://example.org/") },
            ParagraphKind.Heading2);

        var result = ReviewAnalysis.Create(new[] { heading, Paragraph("🎮", ParagraphKind.Heading3) });

        Assert.Equal("Boss guide", result.Sections[0].Title);
        Assert.Equal(0, result.Sections[1].ParentIndex);
        Assert.Equal(result.BbCode.Length, result.Sections[0].TotalLength);
        Assert.Contains("[url=https://example.org/]", result.BbCode);
    }

    [Fact]
    public void HandlesDocumentsWithoutHeadingsAndEmptyScopes()
    {
        var body = ReviewAnalysis.Create(new[] { Paragraph("Body"), Paragraph(""), Paragraph("End") });
        Assert.Equal(body.BbCode.Length, Assert.Single(body.Sections).OwnLength);
        Assert.Empty(ReviewAnalysis.Create(Array.Empty<ReviewParagraph>()).Sections);
    }

    private static (int Level, int Parent, int Paragraph, int Own, int Total) Shape(ReviewSection section) =>
        (section.Level, section.ParentIndex, section.ParagraphIndex, section.OwnLength, section.TotalLength);

    private static ReviewParagraph Paragraph(string text, ParagraphKind kind = ParagraphKind.Text) =>
        new(new[] { new TextRun(text) }, kind);
}
