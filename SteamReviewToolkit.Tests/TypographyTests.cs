using System.Linq;
using SteamReviewToolkit.Core;
using Xunit;

namespace SteamReviewToolkit.Tests;

public sealed class TypographyTests
{
    private static readonly TypographyOptions Defaults = new TypographyOptions(TypographyDash.Em, true, true, true);

    [Fact]
    public void NormalizesRussianProseWithoutChangingLineBreaks()
    {
        const string text = "Это  тест , а не \"черновик\" - готово.\r\nДальше -- текст .";

        Assert.Equal("Это тест, а не «черновик» — готово.\r\nДальше — текст.", Apply(text, Defaults));
    }

    [Theory]
    [InlineData(TypographyDash.Keep, "Слова - слова — слова -- слова")]
    [InlineData(TypographyDash.Em, "Слова — слова — слова — слова")]
    [InlineData(TypographyDash.En, "Слова – слова – слова – слова")]
    public void RespectsDashPreference(TypographyDash style, string expected)
    {
        Assert.Equal(expected, Apply("Слова - слова — слова -- слова", new TypographyOptions(style, false, false, false)));
    }

    [Theory]
    [InlineData("10 - 5, -3 и 10–15, кино-игра и 2025-01-01")]
    [InlineData("https://example.com/a--b?query=x, https://example.com:8080/path")]
    [InlineData("www.example.com; mail+tag@example.org; `a  - b , \"x\"`")]
    [InlineData("[url=https://example.com/a--b]текст[/url]")]
    [InlineData("[code]const x = \"a\" ;[/code]")]
    [InlineData("Размер 10\". Непарная \"кавычка\rследующий абзац")]
    [InlineData("  отступ\tстолбец\u00a0;  ")]
    public void LeavesProtectedOrAmbiguousTextAlone(string text)
    {
        Assert.Equal(text, Apply(text, Defaults));
    }

    [Fact]
    public void QuotesUseAGroupOfTwoOriginalOffsets()
    {
        const string text = "A “цитата” и  текст";
        var suggestions = Typography.Suggest(text, Defaults, 50);

        Assert.Equal(2, suggestions.Count);
        var quote = suggestions[0];
        Assert.Equal("“цитата”", quote.Before);
        Assert.Equal("«цитата»", quote.After);
        Assert.Equal(new[] { 52, 59 }, quote.Edits.Select(edit => edit.Start));
        Assert.Equal("A «цитата» и  текст", Apply(text, quote.Edits, 50));
    }

    [Fact]
    public void NormalizesOnlyEnabledRules()
    {
        const string text = "слово  и   слово , а \"цитата\" - здесь";

        Assert.Equal("слово и слово , а \"цитата\" - здесь",
            Apply(text, new TypographyOptions(TypographyDash.Keep, true, false, false)));
        Assert.Equal("слово  и   слово, а \"цитата\" - здесь",
            Apply(text, new TypographyOptions(TypographyDash.Keep, false, true, false)));
    }

    [Theory]
    [InlineData("«Встречайте \"цитату\"»", "«Встречайте „цитату“»")]
    [InlineData("\"Встречайте “цитату”\"", "«Встречайте „цитату“»")]
    [InlineData("«Один» - «два»", "«Один» — «два»")]
    [InlineData("Открытая «фраза с \"цитатой\"", "Открытая «фраза с \"цитатой\"")]
    public void NormalizesConfirmedQuotationPairs(string input, string expected)
    {
        Assert.Equal(expected, Apply(input, Defaults));
        Assert.Empty(Typography.Suggest(expected, Defaults));
    }

    private static string Apply(string text, TypographyOptions options) =>
        Apply(text, Typography.Suggest(text, options).SelectMany(suggestion => suggestion.Edits), 0);

    private static string Apply(string text, System.Collections.Generic.IEnumerable<TextEdit> edits, int start)
    {
        foreach (var edit in edits.OrderByDescending(edit => edit.Start))
        {
            Assert.Equal(edit.Before, text.Substring(edit.Start - start, edit.Before.Length));
            text = text.Remove(edit.Start - start, edit.Before.Length).Insert(edit.Start - start, edit.After);
        }
        return text;
    }
}
