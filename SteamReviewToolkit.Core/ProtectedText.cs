using System.Text.RegularExpressions;

namespace SteamReviewToolkit.Core
{
    internal static class ProtectedText
    {
        private static readonly Regex Patterns = new Regex(
            @"(?i)(?:\[(?<literal>code|noparse)\][^\r\n]*?\[/\k<literal>\]|\b(?:https?://|ftp://|www\.)[^\s<>""«»]+|\b[\w.+-]+@[\w.-]+\.[\p{L}]{2,}|\b[a-z]:[\\/][^\s<>""«»]+|\x60[^\x60\r\n]*\x60|\[[^\[\]\r\n]+\])",
            RegexOptions.CultureInvariant);

        public static MatchCollection Find(string text) => Patterns.Matches(text);
    }
}
