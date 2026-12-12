using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace SteamReviewToolkit.Core
{
    public sealed class BbCodeImport
    {
        internal BbCodeImport(string text, IReadOnlyList<ReviewParagraph> paragraphs,
            IReadOnlyList<(int Start, int End, string Text)> edits, bool hasConvertedTags, bool hasUnconvertedTags)
        {
            Text = text;
            Paragraphs = paragraphs;
            Edits = edits;
            HasConvertedTags = hasConvertedTags;
            HasUnconvertedTags = hasUnconvertedTags;
        }

        // Paragraph and manual line breaks use CR and VT, respectively.
        public string Text { get; }
        public IReadOnlyList<ReviewParagraph> Paragraphs { get; }
        public IReadOnlyList<(int Start, int End, string Text)> Edits { get; }
        public bool HasConvertedTags { get; }
        public bool HasUnconvertedTags { get; }
    }

    public static class BbCodeReader
    {
        private static readonly Regex TagPattern = new Regex(@"\[(/?)([a-zA-Z][a-zA-Z0-9]*|\*)(?:=([^\]\r\n]*))?\]",
            RegexOptions.CultureInvariant);

        internal static string FindLiteralTag(string text, bool code)
        {
            foreach (Match match in TagPattern.Matches(text))
            {
                var name = match.Groups[2].Value.ToLowerInvariant();
                if (code ? match.Groups[1].Length > 0 && name == "code" && !match.Groups[3].Success
                    : IsPaired(name) || name == "hr" || name == "*" || name == "table" ||
                      name == "tr" || name == "th" || name == "td")
                    return match.Value;
            }
            return null;
        }

        public static BbCodeImport Read(string source)
        {
            if (source == null)
                throw new ArgumentNullException(nameof(source));
            var tokens = PairTags(source);
            var builder = new ImportBuilder(source);
            foreach (var token in tokens)
            {
                if (!token.Convert)
                    continue;
                builder.AppendUntil(token.Start, token.Name);
                builder.Apply(token);
            }
            builder.AppendUntil(source.Length, null);
            return builder.Finish(tokens.Any(token => token.Convert), tokens.Any(token => !token.Convert && !token.Literal));
        }

        private static List<Token> PairTags(string source)
        {
            var tokens = new List<Token>();
            var stack = new Stack<Token>();
            foreach (Match match in TagPattern.Matches(source))
            {
                var token = new Token(match);
                tokens.Add(token);
                var parent = stack.Count == 0 ? null : stack.Peek();
                if (parent?.Name == "code" || parent?.Name == "noparse")
                {
                    if (!(token.Closing && token.Name == parent.Name && token.Argument == null))
                    {
                        token.Literal = true;
                        continue;
                    }
                }

                if (token.Argument != null && (token.Name != "url" || token.Closing || SafeLink(token.Argument) == null))
                    continue;

                if (token.Closing && parent?.Name == token.Name)
                {
                    stack.Pop();
                    if (parent.Name == "url")
                        parent.Link = SafeLink(parent.Argument ?? source.Substring(parent.End, token.Start - parent.End));
                    token.Convert = parent.Convert = parent.Name != "noparse" && (parent.Name != "url" || parent.Link != null);
                }
                else if (!token.Closing && IsPaired(token.Name))
                {
                    stack.Push(token);
                }
                else if (token.Name == "*" && !token.Closing)
                {
                    token.List = stack.FirstOrDefault(open => open.Name == "list" || open.Name == "olist");
                }
                else if (token.Name == "hr")
                {
                    token.Convert = !token.Closing;
                    if (token.Closing && tokens.Count >= 2)
                    {
                        var previous = tokens[tokens.Count - 2];
                        token.Convert = previous.Name == "hr" && previous.Convert && previous.End == token.Start;
                    }
                }
            }
            foreach (var token in tokens)
            {
                if (token.List != null)
                    token.Convert = token.List.Convert;
            }
            return tokens;
        }

        private static bool IsPaired(string name) => Style(name) != TextStyle.None || Kind(name) != ParagraphKind.Text ||
            name == "url" || name == "noparse";

        private static TextStyle Style(string name)
        {
            switch (name)
            {
                case "b": return TextStyle.Bold;
                case "i": return TextStyle.Italic;
                case "u": return TextStyle.Underline;
                case "strike": return TextStyle.Strikethrough;
                case "spoiler": return TextStyle.Spoiler;
                default: return TextStyle.None;
            }
        }

        private static ParagraphKind Kind(string name)
        {
            switch (name)
            {
                case "h1": return ParagraphKind.Heading1;
                case "h2": return ParagraphKind.Heading2;
                case "h3": return ParagraphKind.Heading3;
                case "quote": return ParagraphKind.Quote;
                case "code": return ParagraphKind.Code;
                case "list": return ParagraphKind.Bullet;
                case "olist": return ParagraphKind.Number;
                default: return ParagraphKind.Text;
            }
        }

        private static string SafeLink(string value)
        {
            if (value == null || !Uri.TryCreate(value.Trim(), UriKind.Absolute, out var uri))
                return null;
            return uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps ? uri.AbsoluteUri : null;
        }

        private sealed class Token
        {
            public Token(Match match)
            {
                Start = match.Index;
                End = match.Index + match.Length;
                Closing = match.Groups[1].Length != 0;
                Name = match.Groups[2].Value.ToLowerInvariant();
                Argument = match.Groups[3].Success ? match.Groups[3].Value : null;
            }

            public int Start { get; }
            public int End { get; }
            public string Name { get; }
            public string Argument { get; }
            public bool Closing { get; }
            public bool Convert { get; set; }
            public bool Literal { get; set; }
            public Token List { get; set; }
            public string Link { get; set; }
        }

        private sealed class ImportBuilder
        {
            private readonly string source;
            private readonly StringBuilder text = new StringBuilder();
            private readonly List<int> origins = new List<int>();
            private readonly List<ReviewParagraph> paragraphs = new List<ReviewParagraph>();
            private readonly List<TextRun> runs = new List<TextRun>();
            private readonly List<Token> inline = new List<Token>();
            private readonly Stack<Token> blocks = new Stack<Token>();
            private readonly HashSet<Token> startedLists = new HashSet<Token>();
            private readonly StringBuilder run = new StringBuilder();
            private TextStyle style;
            private string link;
            private int nextSource;
            private int separator = -1;
            private bool skipLineBreak;
            private bool item;

            public ImportBuilder(string source) => this.source = source;

            public void AppendUntil(int end, string nextTag)
            {
                // Steam puts layout line breaks between adjacent list delimiters and around block tags.
                var atListBoundary = nextTag == "*" || nextTag == "list" || nextTag == "olist";
                if (atListBoundary && (item || ListDepth() > 0))
                {
                    if (AllWhitespace(nextSource, end))
                        return;
                    var last = end - 1;
                    while (last >= nextSource && (source[last] == ' ' || source[last] == '\t'))
                        last--;
                    if (last >= nextSource && (source[last] == '\r' || source[last] == '\n'))
                    {
                        end = last;
                        if (source[last] == '\n' && last > nextSource && source[last - 1] == '\r')
                            end--;
                    }
                }

                while (nextSource < end)
                {
                    var origin = nextSource++;
                    var character = source[origin];
                    if (character == '\r' || character == '\n')
                    {
                        if (character == '\r' && nextSource < end && source[nextSource] == '\n')
                            nextSource++;
                        if (skipLineBreak)
                        {
                            skipLineBreak = false;
                            separator = origin;
                        }
                        else if (item)
                            Append('\v', origin);
                        else
                            FinishParagraph(origin, true);
                        continue;
                    }
                    skipLineBreak = false;
                    Append(character, origin);
                }
            }

            public void Apply(Token token)
            {
                nextSource = token.End;
                if (token.Name == "hr")
                {
                    if (!token.Closing)
                    {
                        FinishParagraph(-1);
                        FinishParagraph(-1, true, ParagraphKind.Divider);
                        skipLineBreak = true;
                    }
                    return;
                }
                if (token.Name == "*")
                {
                    FinishParagraph(-1);
                    item = true;
                    return;
                }

                var kind = Kind(token.Name);
                if (kind != ParagraphKind.Text)
                {
                    FinishParagraph(-1);
                    if (token.Closing)
                        blocks.Pop();
                    else
                        blocks.Push(token);
                    skipLineBreak = true;
                    return;
                }

                FlushRun();
                if (token.Closing)
                {
                    var opening = inline.FindLastIndex(open => open.Name == token.Name);
                    if (opening >= 0)
                        inline.RemoveAt(opening);
                }
                else
                    inline.Add(token);
                style = TextStyle.None;
                foreach (var open in inline)
                    style |= Style(open.Name);
                link = inline.LastOrDefault(open => open.Name == "url")?.Link;
            }

            private void Append(char character, int origin)
            {
                AddSeparator();
                run.Append(character);
                text.Append(character);
                origins.Add(origin);
            }

            private void AddSeparator()
            {
                if (paragraphs.Count > 0 && run.Length == 0 && runs.Count == 0)
                {
                    text.Append('\r');
                    origins.Add(separator);
                }
            }

            private void FlushRun()
            {
                if (run.Length == 0)
                    return;
                runs.Add(new TextRun(run.ToString(), style, link));
                run.Clear();
            }

            private void FinishParagraph(int nextSeparator, bool force = false, ParagraphKind? forcedKind = null)
            {
                if (run.Length == 0 && runs.Count == 0)
                {
                    if (!force && !item)
                        return;
                    AddSeparator();
                }
                FlushRun();
                var block = blocks.Count == 0 ? null : blocks.Peek();
                var list = item ? blocks.FirstOrDefault(open => open.Name == "list" || open.Name == "olist") : null;
                var kind = forcedKind ?? (list != null ? Kind(list.Name) : block == null ? ParagraphKind.Text : Kind(block.Name));
                // Empty wrapper lines are ordinary blank paragraphs, not list items.
                if (list == null && (kind == ParagraphKind.Bullet || kind == ParagraphKind.Number))
                    kind = ParagraphKind.Text;
                paragraphs.Add(new ReviewParagraph(runs.ToArray(), kind, list == null ? 1 : ListDepth(),
                    list != null && startedLists.Add(list)));
                runs.Clear();
                separator = nextSeparator;
                item = false;
            }

            private bool AllWhitespace(int start, int end)
            {
                for (var index = start; index < end; index++)
                {
                    if (!char.IsWhiteSpace(source[index]))
                        return false;
                }
                return true;
            }

            private int ListDepth() => blocks.Count(open => open.Name == "list" || open.Name == "olist");

            public BbCodeImport Finish(bool hasConvertedTags, bool hasUnconvertedTags)
            {
                FinishParagraph(-1, separator >= 0 && !skipLineBreak);
                var result = text.ToString();
                return new BbCodeImport(result, paragraphs, MakeEdits(result), hasConvertedTags, hasUnconvertedTags);
            }

            private IReadOnlyList<(int Start, int End, string Text)> MakeEdits(string result)
            {
                var edits = new List<(int Start, int End, string Text)>();
                var sourceStart = 0;
                var resultStart = 0;
                for (var index = 0; index <= origins.Count; index++)
                {
                    var original = index == origins.Count ? source.Length : origins[index];
                    if (original < 0 || (index < origins.Count && source[original] != result[index]))
                        continue;
                    if (sourceStart != original || resultStart != index)
                        edits.Add((sourceStart, original, result.Substring(resultStart, index - resultStart)));
                    sourceStart = original + 1;
                    resultStart = index + 1;
                }
                return edits;
            }
        }
    }
}
