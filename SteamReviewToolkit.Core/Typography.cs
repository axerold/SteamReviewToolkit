using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace SteamReviewToolkit.Core
{
    public enum TypographyDash { Keep, Em, En }

    public sealed class TypographyOptions
    {
        public TypographyOptions(TypographyDash dash, bool repeatedSpaces, bool punctuationSpacing, bool quotes)
        {
            Dash = dash;
            RepeatedSpaces = repeatedSpaces;
            PunctuationSpacing = punctuationSpacing;
            Quotes = quotes;
        }

        public TypographyDash Dash { get; }
        public bool RepeatedSpaces { get; }
        public bool PunctuationSpacing { get; }
        public bool Quotes { get; }
    }

    public static class Typography
    {
        private static readonly Regex Dashes = new Regex(@"(?<left>\S) +(?<dash>--?|[–—]) +(?=\S)");
        private static readonly Regex DoubleSpaces = new Regex(@"(?<=[^\s]) {2,}(?=[^\s])");
        private static readonly Regex Punctuation = new Regex(@"(?<=[^\s]) +(?=[,.;:!?…])");

        public static IReadOnlyList<TextSuggestion> Suggest(string text, TypographyOptions options, int sourceStart = 0)
        {
            if (text == null) throw new ArgumentNullException(nameof(text));
            if (options == null) throw new ArgumentNullException(nameof(options));

            var results = new List<TextSuggestion>();
            var reserved = new bool[text.Length];
            foreach (Match match in ProtectedText.Find(text))
                Mark(reserved, match.Index, match.Length);

            void Add(int start, int length, string replacement, params TextEdit[] edits)
            {
                var before = text.Substring(start, length);
                if (before == replacement)
                    return;

                if (edits.Length == 0)
                    edits = new[] { new TextEdit(sourceStart + start, before, replacement) };
                foreach (var edit in edits)
                {
                    var index = edit.Start - sourceStart;
                    for (var offset = 0; offset < edit.Before.Length; offset++)
                    {
                        if (reserved[index + offset])
                            return;
                    }
                }
                foreach (var edit in edits)
                    Mark(reserved, edit.Start - sourceStart, edit.Before.Length);

                results.Add(new TextSuggestion(sourceStart + start, before, replacement, TextSuggestion.Excerpt(text, start, length), edits));
            }

            if (options.Dash != TypographyDash.Keep)
            {
                foreach (Match match in Dashes.Matches(text))
                {
                    var left = match.Groups["left"].Value[0];
                    var right = text[match.Index + match.Length];
                    if (!char.IsLetter(left) && !char.IsLetter(right) &&
                        !("»”\"".IndexOf(left) >= 0 && "«“\"".IndexOf(right) >= 0))
                        continue; // Numeric ranges, expressions and minus signs keep their meaning.
                    var dash = match.Groups["dash"];
                    Add(dash.Index, dash.Length, options.Dash == TypographyDash.Em ? "—" : "–");
                }
            }

            if (options.PunctuationSpacing)
            {
                foreach (Match match in Punctuation.Matches(text))
                    Add(match.Index, match.Length, "");
            }

            if (options.RepeatedSpaces)
            {
                foreach (Match match in DoubleSpaces.Matches(text))
                    Add(match.Index, match.Length, " ");
            }

            if (options.Quotes)
            {
                var openings = new Stack<(int Index, int Outer, char Quote)>();
                var confirmedOuter = new HashSet<int>();
                var pairs = new List<(int Start, int End, int Outer)>();
                for (var index = 0; index < text.Length; index++)
                {
                    var quote = text[index];
                    if (reserved[index])
                        continue;
                    if (quote == '\r' || quote == '\n' || quote == '\v')
                    {
                        openings.Clear();
                        continue;
                    }
                    if (quote != '"' && quote != '“' && quote != '”' && quote != '«' && quote != '»')
                        continue;

                    if (openings.Count > 0 && CanClose(text, index) && Closes(openings.Peek().Quote, quote))
                    {
                        var opening = openings.Pop();
                        if (opening.Outer == opening.Index)
                            confirmedOuter.Add(opening.Index);
                        if (opening.Quote != '«' && index > opening.Index + 1)
                            pairs.Add((opening.Index, index, opening.Outer));
                    }
                    else if ((quote == '"' || quote == '“' || quote == '«') && CanOpen(text, index))
                    {
                        openings.Push((index, openings.Count > 0 ? openings.Peek().Outer : index, quote));
                    }
                }
                foreach (var pair in pairs)
                {
                    if (!confirmedOuter.Contains(pair.Outer))
                        continue;
                    var nested = pair.Start != pair.Outer;
                    var first = nested ? "„" : "«";
                    var last = nested ? "“" : "»";
                    Add(pair.Start, pair.End - pair.Start + 1,
                        first + text.Substring(pair.Start + 1, pair.End - pair.Start - 1) + last,
                        new TextEdit(sourceStart + pair.Start, text[pair.Start].ToString(), first),
                        new TextEdit(sourceStart + pair.End, text[pair.End].ToString(), last));
                }
            }

            return results.OrderBy(result => result.Edits[0].Start).ToArray();
        }

        private static void Mark(bool[] reserved, int start, int length)
        {
            for (var index = start; index < start + length; index++)
                reserved[index] = true;
        }

        private static bool Closes(char opening, char closing) =>
            (opening == '"' && closing == '"') || (opening == '“' && closing == '”') || (opening == '«' && closing == '»');

        private static bool CanOpen(string text, int index) =>
            index + 1 < text.Length && !char.IsWhiteSpace(text[index + 1]) &&
            (index == 0 || char.IsWhiteSpace(text[index - 1]) || "([{«—–:".IndexOf(text[index - 1]) >= 0);

        private static bool CanClose(string text, int index) =>
            index > 0 && !char.IsWhiteSpace(text[index - 1]) &&
            (index + 1 == text.Length || char.IsWhiteSpace(text[index + 1]) || ".,;:!?…)]}»”\"—–".IndexOf(text[index + 1]) >= 0);
    }
}
