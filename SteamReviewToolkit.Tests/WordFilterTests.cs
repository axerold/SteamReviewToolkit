using System.Linq;
using System.Net;
using SteamReviewToolkit.Core;
using Xunit;

namespace SteamReviewToolkit.Tests;

public sealed class WordFilterTests
{
    [Theory]
    [InlineData("Сука", "С*ка", "Сyка")]
    [InlineData("БЛЯДЬ", "БЛ*ДЬ", "БLЯДЬ")]
    [InlineData("пизды", "п*зды", "пiзды")]
    [InlineData("ёбёт", "ёб*т", "eбёт")]
    [InlineData("заебал", "з*ебал", "зaебал")]
    [InlineData("хуйня", "х*йня", "хyйня")]
    public void ReplacesOneLetterAndDoesNotSuggestFilteringItAgain(string original, string stars, string latin)
    {
        foreach (var (mode, expected) in new[] { (WordFilterMode.Stars, stars), (WordFilterMode.Latin, latin) })
        {
            const string prefix = "🎮 Слово «";
            var suggestion = Assert.Single(WordFilter.Suggest(prefix + original + "»!", mode, 100));

            Assert.Equal(100 + prefix.Length, suggestion.Start);
            Assert.Equal(original, suggestion.Before);
            Assert.Equal(expected, suggestion.After);
            Assert.Contains(original, suggestion.Context);
            var edit = Assert.Single(suggestion.Edits);
            Assert.Single(edit.Before);
            Assert.Single(edit.After);
            var relativeIndex = edit.Start - suggestion.Start;
            Assert.Equal(edit.Before, original.Substring(relativeIndex, 1));
            Assert.Equal(expected, original.Remove(relativeIndex, 1).Insert(relativeIndex, edit.After));
            Assert.Empty(WordFilter.Suggest(expected, mode));
        }
    }

    [Theory]
    [InlineData("Бляха, страхуй, хлебать, употреблять, рубля, мебель, сук, насука.")]
    [InlineData("с*ка, з*ебал, еб*ть, хyй, пiзды, _блядь_, блядь123")]
    [InlineData("https://example.com/хуй, www.example.com/сука, сука@example.ru")]
    [InlineData("`сука`; [url=https://example.com/сука]ссылка[/url]; [code]сука[/code]")]
    public void LeavesOrdinaryWordsAndProtectedTextUntouched(string text)
    {
        Assert.Empty(WordFilter.Suggest(text, WordFilterMode.Stars));
    }

    [Fact]
    public void ReturnsIndividualOccurrencesInSourceOrder()
    {
        var rows = WordFilter.Suggest("Сука, сука! Охуенно.", WordFilterMode.Stars);
        Assert.Equal(new[] { 0, 6, 12 }, rows.Select(row => row.Start));
        Assert.Equal(new[] { "С*ка", "с*ка", "Ох*енно" }, rows.Select(row => row.After));
    }

    [Theory]
    [InlineData(PreviewStyle.StorePage)]
    [InlineData(PreviewStyle.FullReview)]
    public void MasksAWordAcrossFormattingRunsInPreviewOnly(PreviewStyle style)
    {
        var document = new[]
        {
            new ReviewParagraph(new[]
            {
                new TextRun("су", TextStyle.Bold),
                new TextRun("ка", TextStyle.Italic | TextStyle.Spoiler),
                new TextRun(" с*ка, сyка")
            }, ParagraphKind.Quote)
        };
        var bbCode = BbCodeWriter.WriteDocument(document);

        var preview = WebUtility.HtmlDecode(HtmlPreviewWriter.WriteDocument(document, style));

        Assert.Contains("<strong>♥♥</strong><span class=\"spoiler\"><em>♥♥</em></span> с*ка, сyка", preview);
        Assert.Contains("[b]су[/b]", bbCode);
        Assert.DoesNotContain("♥", bbCode);
        Assert.Equal(bbCode, BbCodeWriter.WriteDocument(document));
    }

    [Fact]
    public void LeavesLinksAndCodeIntactInPreview()
    {
        var document = new[]
        {
            new ReviewParagraph(new[]
            {
                new TextRun("Сука", TextStyle.None, "https://example.com/"),
                new TextRun(" https://example.com/сука `сука`")
            }),
            new ReviewParagraph(new[] { new TextRun("сука") }, ParagraphKind.Code),
            new ReviewParagraph(new[] { new TextRun("сука") }, ParagraphKind.Bullet)
        };

        var preview = WebUtility.HtmlDecode(HtmlPreviewWriter.WriteDocument(document, PreviewStyle.StorePage));

        Assert.Contains(">Сука</a> https://example.com/сука `сука`", preview);
        Assert.Contains("<pre>сука</pre>", preview);
        Assert.Contains(">♥♥♥♥</li>", preview);
    }
}
