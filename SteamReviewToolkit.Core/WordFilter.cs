using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace SteamReviewToolkit.Core
{
    public enum WordFilterMode { Stars, Latin }

    public static class WordFilter
    {
        private static readonly Regex Words = new Regex(@"[\p{L}\p{M}\p{N}_]+(?:\*+[\p{L}\p{M}\p{N}_]+)*");

        // Keep the local dictionary conservative. Each alternative matches an entire word.
        private static readonly Regex RussianProfanity = new Regex(
            @"\A(?:" +
            @"бл(?:я|ять|яд(?:ь|и|ью|ей|ям|ями|ях|к[а-яё]+|ск[а-яё]+))|" +
            @"(?:ни|по|на|до|о|а|у|за|вы|от|про|пере|при|под|с|не)?ху(?:й|я|ю|и|ли|е(?:м|ть|л[аио]?|в[а-яё]*|нн[а-яё]*)?|ё[вн][а-яё]*|йн[а-яё]+|йл[аоя]|яч[а-яё]+|изм[а-яё]*)|" +
            @"(?:по|на|до|о|у|за|вы|от|про|пере|при|под|с|рас|раз|в)?пизд(?:а|ы|е|у|ой|ою|ец|еца|ецом|ецу|[её]ж[а-яё]*|[её]н[а-яё]*|ат[а-яё]*|ан[а-яё]*|ел[а-яё]*|ет[а-яё]*|ил[а-яё]*|ит[а-яё]*|ишь|юк[а-яё]*)|" +
            @"(?:по|на|до|о[бт]ъ?|у|за|вы|про|пере|при|подъ?|съ?|въ?|разъ?|изъ?)?[её]б(?:ать|ал[аио]?|а[нт][а-яё]*|ись|и|ите|у|ут|[её]т[е]?|[её]шь|уч[а-яё]+|л[а-яё]+)|" +
            @"(?:долбо[её]б|пидор|пидар|пидорас|у[её]бок)(?:а|у|ом|е|ы|ов|ам|ами|ах)?|" +
            @"(?:су(?:ка|ки|ке|ку|кой|кою|кам|ками|ках|чка|чки)|муда(?:к|ка|ки|ку|ке|ком|кам|ками|ках)|гандон[а-яё]*|говн(?:о|а|у|ом|е))" +
            @")\z", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        private const string CyrillicLookalikes = "аеорсухАЕОРСУХКМТВН";
        private const string LatinLookalikes = "aeopcyxAEOPCYXKMTBH";
        private static readonly char[] Lookalikes = CyrillicLookalikes.ToCharArray();
        private const string CyrillicFallback = "лЛиИёЁ";
        private const string LatinFallback = "lLiIeE";
        private static readonly char[] Fallback = CyrillicFallback.ToCharArray();

        public static IReadOnlyList<TextSuggestion> Suggest(string text, WordFilterMode mode, int sourceStart = 0)
        {
            var suggestions = new List<TextSuggestion>();
            foreach (var match in Find(text))
            {
                var word = match.Value;
                var (index, replacement) = Replacement(word, mode);
                if (index < 0)
                    continue;
                var character = word[index];
                var after = word.Substring(0, index) + replacement + word.Substring(index + 1);
                var edit = new TextEdit(sourceStart + match.Index + index, character.ToString(), replacement.ToString());
                suggestions.Add(new TextSuggestion(sourceStart + match.Index, word, after,
                    TextSuggestion.Excerpt(text, match.Index, match.Length), edit));
            }
            return suggestions;
        }

        internal static IReadOnlyList<TextRun> MaskForPreview(IEnumerable<TextRun> runs)
        {
            var parts = runs as IReadOnlyList<TextRun> ?? runs.ToArray();
            if (parts.Count == 0)
                return parts;

            var text = new StringBuilder();
            var links = new List<(int Start, int End)>();
            foreach (var run in parts)
            {
                if (!string.IsNullOrEmpty(run.Link))
                    links.Add((text.Length, text.Length + run.Text.Length));
                text.Append(run.Text);
            }

            var original = text.ToString();
            char[] masked = null;
            foreach (var match in Find(original))
            {
                if (links.Any(link => match.Index < link.End && match.Index + match.Length > link.Start))
                    continue;
                if (masked == null)
                    masked = original.ToCharArray();
                for (var index = match.Index; index < match.Index + match.Length; index++)
                    masked[index] = '♥';
            }
            if (masked == null)
                return parts;

            var offset = 0;
            var result = new List<TextRun>(parts.Count);
            foreach (var run in parts)
            {
                var value = new string(masked, offset, run.Text.Length);
                result.Add(value == run.Text ? run : new TextRun(value, run.Style, run.Link));
                offset += run.Text.Length;
            }
            return result;
        }

        private static IEnumerable<Match> Find(string text)
        {
            MatchCollection protectedSpans = null;
            var nextSpan = 0;
            foreach (Match word in Words.Matches(text))
            {
                if (!RussianProfanity.IsMatch(word.Value))
                    continue;
                if (protectedSpans == null)
                    protectedSpans = ProtectedText.Find(text);
                while (nextSpan < protectedSpans.Count &&
                    protectedSpans[nextSpan].Index + protectedSpans[nextSpan].Length <= word.Index)
                    nextSpan++;
                if (nextSpan == protectedSpans.Count || protectedSpans[nextSpan].Index >= word.Index + word.Length)
                    yield return word;
            }
        }

        private static (int Index, char Value) Replacement(string word, WordFilterMode mode)
        {
            if (mode == WordFilterMode.Stars)
            {
                for (var index = 1; index < word.Length - 1; index++)
                    if ("аеёиоуыэюяАЕЁИОУЫЭЮЯ".IndexOf(word[index]) >= 0)
                        return (index, '*');
                return (word.Length / 2, '*');
            }

            var lookalike = word.IndexOfAny(Lookalikes, 1);
            if (lookalike < 0)
                lookalike = word.IndexOfAny(Lookalikes);
            if (lookalike >= 0)
                return (lookalike, LatinLookalikes[CyrillicLookalikes.IndexOf(word[lookalike])]);

            // Fall back to transliteration for words without a lookalike.
            var fallback = word.IndexOfAny(Fallback);
            return fallback >= 0 ? (fallback, LatinFallback[CyrillicFallback.IndexOf(word[fallback])]) : (-1, '\0');
        }
    }
}
