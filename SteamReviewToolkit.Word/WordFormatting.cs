using System;
using System.Collections.Generic;
using Interop = Microsoft.Office.Interop.Word;

namespace SteamReviewToolkit.Word
{
    public enum SteamFormat
    {
        Heading1, Heading2, Heading3, Quote, Spoiler, Divider, Code
    }

    public static class WordFormatting
    {
        private const string ParagraphStyleMarker = "SteamReviewStyle";
        internal const string SpoilerVariantPrefix = "Steam Spoiler - ";

        public static void Apply(Interop.Application word, SteamFormat format)
        {
            var range = word.Selection.Range;
            var document = word.ActiveDocument;

            var undo = word.UndoRecord;
            undo.StartCustomRecord("Steam: " + format);
            try
            {
                ApplyFormat(document, range, format);
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }

        private static void ApplyFormat(Interop.Document document, Interop.Range range, SteamFormat format)
        {
            switch (format)
            {
                case SteamFormat.Heading1:
                    ToggleParagraphStyle(document, range, WordRangeReader.BuiltIn(document.Styles, Interop.WdBuiltinStyle.wdStyleHeading1));
                    break;
                case SteamFormat.Heading2:
                    ToggleParagraphStyle(document, range, WordRangeReader.BuiltIn(document.Styles, Interop.WdBuiltinStyle.wdStyleHeading2));
                    break;
                case SteamFormat.Heading3:
                    ToggleParagraphStyle(document, range, WordRangeReader.BuiltIn(document.Styles, Interop.WdBuiltinStyle.wdStyleHeading3));
                    break;
                case SteamFormat.Quote:
                    ToggleParagraphStyle(document, range, WordRangeReader.BuiltIn(document.Styles, Interop.WdBuiltinStyle.wdStyleQuote));
                    break;
                case SteamFormat.Code:
                    ToggleParagraphStyle(document, range, GetCodeStyle(document.Styles));
                    break;
                case SteamFormat.Spoiler:
                    ToggleSpoiler(document, range);
                    break;
                case SteamFormat.Divider:
                    ToggleDivider(document, range);
                    break;
            }
        }

        private static void ToggleParagraphStyle(Interop.Document document, Interop.Range range, Interop.Style style)
        {
            var name = style.NameLocal;
            var paragraphs = new List<Interop.Paragraph>();
            var allHaveStyle = true;
            foreach (Interop.Paragraph paragraph in range.Paragraphs)
            {
                paragraphs.Add(paragraph);
                allHaveStyle &= ((Interop.Style)(object)paragraph.get_Style()).NameLocal == name;
            }

            var originalStyles = new Dictionary<int, Interop.Bookmark>();
            foreach (Interop.Bookmark bookmark in document.Bookmarks)
            {
                if (bookmark.Name.StartsWith(ParagraphStyleMarker, StringComparison.Ordinal) &&
                    bookmark.Range.StoryType == range.StoryType)
                    originalStyles[bookmark.Range.Paragraphs.First.Range.Start] = bookmark;
            }

            foreach (var paragraph in paragraphs)
            {
                var mark = paragraph.Range;
                originalStyles.TryGetValue(mark.Start, out var bookmark);
                if (allHaveStyle)
                {
                    object original = bookmark == null ? null : bookmark.Name;
                    object target = original == null ? null :
                        WordRangeReader.FindStyle(document.Styles, document.Variables[ref original].Value);
                    target = target ?? WordRangeReader.BuiltIn(document.Styles, Interop.WdBuiltinStyle.wdStyleNormal);
                    paragraph.set_Style(ref target);
                    bookmark?.Delete();
                    continue;
                }

                var current = (Interop.Style)(object)paragraph.get_Style();
                if (bookmark == null && current.NameLocal != name)
                {
                    var key = ParagraphStyleMarker + Guid.NewGuid().ToString("N").Substring(0, 24);
                    object originalName = current.NameLocal;
                    document.Variables.Add(key, ref originalName);
                    mark.Collapse(Interop.WdCollapseDirection.wdCollapseStart);
                    object location = mark;
                    document.Bookmarks.Add(key, ref location);
                }
                object selected = style;
                paragraph.set_Style(ref selected);
            }
        }

        internal static Interop.Style GetCodeStyle(Interop.Styles styles)
        {
            var style = WordRangeReader.FindStyle(styles, WordRangeReader.CodeStyle);
            if (style != null)
                return style;

            style = styles.Add(WordRangeReader.CodeStyle, Interop.WdStyleType.wdStyleTypeParagraph);
            style.Font.Name = "Consolas";
            return style;
        }

        private static void ToggleSpoiler(Interop.Document document, Interop.Range range)
        {
            var scope = range.Start == range.End ? range.Paragraphs[1].Range : range;
            var parts = new List<Interop.Range>();
            foreach (Interop.Paragraph paragraph in scope.Paragraphs)
            {
                var content = paragraph.Range;
                var from = Math.Max(content.Start, scope.Start);
                var to = Math.Min(content.End - 1, scope.End);
                if (from < to)
                {
                    content.SetRange(from, to);
                    parts.Add(content);
                }
            }
            if (parts.Count == 0)
                return;

            var spoiler = GetSpoilerStyle(document.Styles);

            var remove = true;
            foreach (var part in parts)
            {
                var coveredEnd = part.Start;
                foreach (var span in WordRangeReader.FindSpoilers(part))
                {
                    if (span.Start > coveredEnd)
                        break;
                    coveredEnd = span.End;
                }
                remove &= coveredEnd == part.End;
            }

            foreach (var part in parts)
                SetSpoilerStyle(part, spoiler, remove);
        }

        internal static Interop.Style GetSpoilerStyle(Interop.Styles styles)
        {
            var style = WordRangeReader.FindStyle(styles, WordRangeReader.SpoilerStyle);
            if (style != null)
                return style;

            style = styles.Add(WordRangeReader.SpoilerStyle, Interop.WdStyleType.wdStyleTypeCharacter);
            style.Font.Shading.BackgroundPatternColor = Interop.WdColor.wdColorGray20;
            return style;
        }

        internal static void SetSpoilerStyle(Interop.Range part, Interop.Style spoiler, bool remove)
        {
            // Applying a character style can replace mixed inline formatting across the range.
            var formats = new List<(Interop.Range Range, Interop.Font Font, object Style)>();
            var spoilerColor = spoiler.Font.Shading.BackgroundPatternColor;
            const Interop.WdColor automatic = Interop.WdColor.wdColorAutomatic;
            foreach (var span in WordRangeReader.ReadCharacterFormattingRanges(part))
            {
                var run = part.Duplicate;
                run.SetRange(span.Start, span.End);
                var sample = run.Duplicate;
                sample.End = sample.Start + 1;
                var current = (Interop.Style)(object)sample.get_Style();
                var isSpoiler = WordRangeReader.IsSpoilerStyle(current.NameLocal);
                if (isSpoiler != remove)
                    continue;

                object target = spoiler;
                if (remove)
                    target = current.NameLocal == spoiler.NameLocal
                        ? (object)Interop.WdBuiltinStyle.wdStyleDefaultParagraphFont : current.get_BaseStyle();
                else if (current.Type == Interop.WdStyleType.wdStyleTypeCharacter &&
                    current.NameLocal != WordRangeReader.BuiltIn(part.Document.Styles, Interop.WdBuiltinStyle.wdStyleDefaultParagraphFont).NameLocal)
                {
                    var styles = part.Document.Styles;
                    var variantName = SpoilerVariantPrefix + current.NameLocal;
                    var variant = WordRangeReader.FindStyle(styles, variantName);
                    if (variant == null)
                    {
                        variant = styles.Add(variantName, Interop.WdStyleType.wdStyleTypeCharacter);
                        object parent = current;
                        variant.set_BaseStyle(ref parent);
                    }
                    target = variant;
                }

                var font = run.Font.Duplicate;
                var background = font.Shading.BackgroundPatternColor;
                if (remove && background == spoilerColor)
                    font.Shading.BackgroundPatternColor = automatic;
                else if (!remove && background == automatic)
                    font.Shading.BackgroundPatternColor = spoilerColor;
                formats.Add((run, font, target));
            }

            foreach (var format in formats)
            {
                var target = format.Style;
                format.Range.set_Style(ref target);
                format.Range.Font = format.Font;
            }
        }

        private static void ToggleDivider(Interop.Document document, Interop.Range range)
        {
            var paragraph = range.Paragraphs.Last;
            var content = paragraph.Range;
            var styles = document.Styles;
            object normal = WordRangeReader.BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleNormal);
            if (((Interop.Style)(object)paragraph.get_Style()).NameLocal == WordRangeReader.DividerStyle)
            {
                paragraph.set_Style(ref normal);
                return;
            }

            var dividerStart = content.Start;
            if (content.Text.TrimEnd('\r', '\a').Length > 0)
            {
                dividerStart = content.End;
                content.InsertParagraphAfter();
            }

            content.SetRange(dividerStart, dividerStart);
            paragraph = content.Paragraphs.First;
            var continuationStart = paragraph.Range.End;
            var needsContinuation = paragraph.Next() == null;
            if (needsContinuation)
                paragraph.Range.InsertParagraphAfter();

            // InsertParagraphAfter expands Word's range. Rebind both paragraphs at their saved positions.
            var caret = content.Duplicate;
            caret.SetRange(continuationStart, continuationStart);
            if (needsContinuation)
                caret.Paragraphs.First.set_Style(ref normal);

            object target = GetDividerStyle(styles);
            content.SetRange(dividerStart, dividerStart);
            content.Paragraphs.First.set_Style(ref target);
            caret.Select();
        }

        internal static Interop.Style GetDividerStyle(Interop.Styles styles)
        {
            var style = WordRangeReader.FindStyle(styles, WordRangeReader.DividerStyle);
            if (style == null)
                style = styles.Add(WordRangeReader.DividerStyle, Interop.WdStyleType.wdStyleTypeParagraph);

            var format = style.ParagraphFormat;
            format.SpaceBefore = 0;
            format.SpaceAfter = 3;
            format.LineSpacingRule = Interop.WdLineSpacing.wdLineSpaceExactly;
            format.LineSpacing = 6;
            format.Borders[Interop.WdBorderType.wdBorderBottom].LineStyle = Interop.WdLineStyle.wdLineStyleSingle;
            object normal = WordRangeReader.BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleNormal);
            style.set_NextParagraphStyle(ref normal);
            return style;
        }
    }
}
