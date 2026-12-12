using System;
using System.Collections.Generic;
using SteamReviewToolkit.Core;
using Interop = Microsoft.Office.Interop.Word;

namespace SteamReviewToolkit.Word
{
    public static class WordRangeReader
    {
        internal const string SpoilerStyle = "Steam Spoiler";
        internal const string CodeStyle = "Steam Code";
        internal const string DividerStyle = "Steam Divider";

        public static IEnumerable<ReviewParagraph> ReadDocument(Interop.Document document) => Read(document, document.Content, false);

        public static IEnumerable<ReviewParagraph> ReadSelection(Interop.Document document, Interop.Range selection) => Read(document, selection, true);

        public static IEnumerable<ReviewParagraph> ReadReviewArea(Interop.Document document, Interop.Range area) => Read(document, area, false);

        private static IEnumerable<ReviewParagraph> Read(Interop.Document document, Interop.Range range, bool isSelection)
        {
            if (range.Start == range.End)
                yield break;

            var styles = document.Styles;
            var heading1 = BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleHeading1).NameLocal;
            var heading2 = BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleHeading2).NameLocal;
            var heading3 = BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleHeading3).NameLocal;
            var quote = BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleQuote).NameLocal;
            var hasSpoilers = FindStyle(styles, SpoilerStyle) != null;
            var start = range.Start;
            var end = range.End;
            var appendTrailingBreak = false;
            var previousWasDivider = false;

            foreach (Interop.Paragraph paragraph in range.Paragraphs)
            {
                var paragraphRange = paragraph.Range;
                var paragraphStart = paragraphRange.Start;
                var paragraphEnd = paragraphRange.End;
                if (paragraphStart >= end)
                    break;

                var from = Math.Max(paragraphStart, start);
                var to = Math.Max(from, Math.Min(paragraphEnd - 1, end));
                var name = ((Interop.Style)(object)paragraph.get_Style()).NameLocal;
                // The empty paragraph after a final divider is where Word leaves the cursor.
                if (previousWasDivider && paragraphEnd == end && paragraphRange.Text == "\r" &&
                    name != DividerStyle)
                    break;

                var level = 1;
                var startsList = false;
                ParagraphKind kind;
                switch (name)
                {
                    case CodeStyle: kind = ParagraphKind.Code; break;
                    case DividerStyle when to == from: kind = ParagraphKind.Divider; break;
                    default:
                        if (name == heading1) kind = ParagraphKind.Heading1;
                        else if (name == heading2) kind = ParagraphKind.Heading2;
                        else if (name == heading3) kind = ParagraphKind.Heading3;
                        else if (name == quote) kind = ParagraphKind.Quote;
                        else kind = ReadListKind(paragraphRange.ListFormat, paragraphStart, out level, out startsList);
                        break;
                }

                paragraphRange.SetRange(from, to);
                yield return new ReviewParagraph(ReadRuns(paragraphRange, hasSpoilers), kind, level, startsList, from);
                previousWasDivider = kind == ParagraphKind.Divider;
                appendTrailingBreak = end == paragraphEnd && !previousWasDivider;
            }

            if (isSelection && appendTrailingBreak)
                yield return new ReviewParagraph(Array.Empty<TextRun>());
        }

        private static ParagraphKind ReadListKind(Interop.ListFormat list, int paragraphStart, out int level, out bool startsList)
        {
            level = 1;
            startsList = false;
            var type = list.ListType;
            if (type == Interop.WdListType.wdListNoNumbering || type == Interop.WdListType.wdListListNumOnly)
                return ParagraphKind.Text;

            level = list.ListLevelNumber;
            startsList = list.List.Range.Start == paragraphStart;
            if (type == Interop.WdListType.wdListBullet || type == Interop.WdListType.wdListPictureBullet)
                return ParagraphKind.Bullet;

            var style = list.ListTemplate.ListLevels[level].NumberStyle;
            if (style == Interop.WdListNumberStyle.wdListNumberStyleBullet)
                return ParagraphKind.Bullet;
            if (style == Interop.WdListNumberStyle.wdListNumberStyleNone)
                return ParagraphKind.Text;

            startsList |= list.ListValue == 1;
            return ParagraphKind.Number;
        }

        private static IEnumerable<TextRun> ReadRuns(Interop.Range range, bool hasSpoilers)
        {
            var start = range.Start;
            var end = range.End;
            if (start == end)
                yield break;

            var links = new List<(int Start, int End, string Address)>();
            var spoilers = new List<(int Start, int End)>();
            var fieldCodes = new List<(int Start, int End)>();
            var boundaries = new SortedSet<int> { start, end };
            var hyperlinks = range.Hyperlinks;
            if (hyperlinks.Count > 0)
            {
                // Splitting a hyperlink at formatting boundaries can expose its instruction as Word text.
                foreach (Interop.Field field in range.Paragraphs.First.Range.Fields)
                {
                    if (field.Type != Interop.WdFieldType.wdFieldHyperlink)
                        continue;
                    var result = field.Result;
                    AddHiddenFieldSpan(field.Code.Start - 1, result.Start);
                    AddHiddenFieldSpan(result.End, result.End + 1);
                }
            }

            void AddHiddenFieldSpan(int from, int to)
            {
                from = Math.Max(start, from);
                to = Math.Min(end, to);
                if (from >= to)
                    return;
                fieldCodes.Add((from, to));
                boundaries.Add(from);
                boundaries.Add(to);
            }

            foreach (Interop.Hyperlink link in hyperlinks)
            {
                if (string.IsNullOrWhiteSpace(link.Address))
                    continue;

                var linked = link.Range;
                var from = Math.Max(start, linked.Start);
                var to = Math.Min(end, linked.End);
                if (to <= from)
                    continue;

                var target = link.Address;
                if (!string.IsNullOrWhiteSpace(link.SubAddress))
                    target += "#" + link.SubAddress;
                links.Add((from, to, target));
                boundaries.Add(from);
                boundaries.Add(to);
            }

            if (hasSpoilers)
            {
                foreach (var span in FindSpoilers(range))
                {
                    spoilers.Add(span);
                    boundaries.Add(span.Start);
                    boundaries.Add(span.End);
                }
            }

            var cursor = start;
            var sample = range.Duplicate;
            sample.TextRetrievalMode.IncludeFieldCodes = false;
            foreach (var boundary in boundaries)
            {
                if (boundary == cursor)
                    continue;
                if (fieldCodes.Exists(span => span.Start <= cursor && cursor < span.End))
                {
                    cursor = boundary;
                    continue;
                }

                var link = links.Find(span => span.Start <= cursor && cursor < span.End).Address;
                var isSpoiler = spoilers.Exists(span => span.Start <= cursor && cursor < span.End);
                foreach (var run in ReadFormattedText(sample, cursor, boundary, link, isSpoiler))
                    yield return run;
                cursor = boundary;
            }
        }

        private static IEnumerable<TextRun> ReadFormattedText(Interop.Range sample, int from, int to, string link, bool spoiler,
            bool useWordBoundaries = true)
        {
            sample.SetRange(from, to);
            if (!ReadUniformStyle(sample.Font, out var style) && to - from > 1)
            {
                if (useWordBoundaries)
                {
                    foreach (var span in ReadCharacterFormattingRanges(sample))
                    {
                        foreach (var run in ReadFormattedText(sample, span.Start, span.End, link, spoiler, false))
                            yield return run;
                    }
                    yield break;
                }

                // Some fields report mixed fonts even within one Word formatting run.
                var middle = from + (to - from) / 2;
                foreach (var run in ReadFormattedText(sample, from, middle, link, spoiler, false))
                    yield return run;
                foreach (var run in ReadFormattedText(sample, middle, to, link, spoiler, false))
                    yield return run;
                yield break;
            }

            if (spoiler)
                style |= TextStyle.Spoiler;

            var text = NormalizeText(sample.Text);
            var lines = text.Split('\n');
            for (var index = 0; index < lines.Length; index++)
            {
                if (index > 0)
                    yield return new TextRun("\n", style & TextStyle.Spoiler, link);
                if (lines[index].Length > 0)
                    yield return new TextRun(lines[index], style, link);
            }
        }

        private static string NormalizeText(string text) => (text ?? "").Replace("\r\n", "\n")
            .Replace('\r', '\n').Replace('\v', '\n').Replace('\f', '\n')
            .Replace('\u001e', '\u2011').Replace("\u001f", "")
            .Replace("\a", "").Replace("\u0001", "").Replace("\u0002", "").Replace("\u0005", "").Replace("\u0008", "")
            .Replace("\u0013", "").Replace("\u0014", "").Replace("\u0015", "");

        private static bool ReadUniformStyle(Interop.Font font, out TextStyle style)
        {
            const int wordTrue = -1;
            const int undefined = (int)Interop.WdConstants.wdUndefined;
            var bold = font.Bold;
            var italic = font.Italic;
            var underline = (int)font.Underline;
            var strike = font.StrikeThrough;
            var doubleStrike = font.DoubleStrikeThrough;
            style = TextStyle.None;
            if (bold == wordTrue) style |= TextStyle.Bold;
            if (italic == wordTrue) style |= TextStyle.Italic;
            if (underline != (int)Interop.WdUnderline.wdUnderlineNone && underline != undefined) style |= TextStyle.Underline;
            if (strike == wordTrue || doubleStrike == wordTrue) style |= TextStyle.Strikethrough;
            return bold != undefined && italic != undefined && underline != undefined &&
                ((style & TextStyle.Strikethrough) != 0 || strike != undefined && doubleStrike != undefined);
        }

        internal static Interop.Style BuiltIn(Interop.Styles styles, Interop.WdBuiltinStyle id)
        {
            object key = id;
            return styles[ref key];
        }

        internal static Interop.Style FindStyle(Interop.Styles styles, string name)
        {
            object key = name;
            try { return styles[ref key]; }
            catch (System.Runtime.InteropServices.COMException exception) when (exception.ErrorCode == unchecked((int)0x800A1735))
            {
                return null; // Word error 5941: the style does not exist in this document.
            }
        }

        internal static IEnumerable<(int Start, int End)> FindSpoilers(Interop.Range scope)
        {
            var sample = scope.Duplicate;
            foreach (var span in ReadCharacterFormattingRanges(scope))
            {
                sample.SetRange(span.Start, span.Start + 1);
                var characterStyle = (Interop.Style)(object)sample.get_Style();
                if (IsSpoilerStyle(characterStyle.NameLocal))
                    yield return span;
            }
        }

        internal static bool IsSpoilerStyle(string name) =>
            name == SpoilerStyle || name.StartsWith(WordFormatting.SpoilerVariantPrefix, StringComparison.Ordinal);

        internal static IEnumerable<(int Start, int End)> ReadCharacterFormattingRanges(Interop.Range scope)
        {
            var sample = scope.Duplicate;
            var start = scope.Start;
            var end = scope.End;
            while (start < end)
            {
                // A formatting-only Find can miss matches. Walk Word's character formatting runs.
                sample.SetRange(start, start);
                sample.EndOf(Interop.WdUnits.wdCharacterFormatting, Interop.WdMovementType.wdExtend);
                var next = Math.Min(end, Math.Max(start + 1, sample.End));
                yield return (start, next);
                start = next;
            }
        }
    }
}
