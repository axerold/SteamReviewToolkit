using System;
using System.Collections.Generic;
using Interop = Microsoft.Office.Interop.Word;

namespace SteamReviewToolkit.Word
{
    public enum SteamFormat
    {
        Heading1, Heading2, Heading3, Bold, Italic, Underline, Strikethrough,
        Quote, Spoiler, Hyperlink, BulletList, NumberedList, Divider, Code
    }

    public static class WordFormatting
    {
        public static void Apply(Interop.Application word, SteamFormat format)
        {
            var selection = word.Selection;
            var range = selection.Range;
            var document = word.ActiveDocument;

            if (format == SteamFormat.Hyperlink)
            {
                word.Dialogs[Interop.WdWordDialog.wdDialogInsertHyperlink].Show();
                return;
            }

            var undo = word.UndoRecord;
            undo.StartCustomRecord("Steam: " + format);
            try
            {
                ApplyFormat(document, selection, range, format);
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }

        private static void ApplyFormat(Interop.Document document, Interop.Selection selection, Interop.Range range, SteamFormat format)
        {
            switch (format)
            {
                case SteamFormat.Bold:
                    selection.Font.Bold = selection.Font.Bold == -1 ? 0 : -1;
                    break;
                case SteamFormat.Italic:
                    selection.Font.Italic = selection.Font.Italic == -1 ? 0 : -1;
                    break;
                case SteamFormat.Underline:
                    var underline = selection.Font.Underline;
                    selection.Font.Underline = underline == Interop.WdUnderline.wdUnderlineNone ||
                        (int)underline == (int)Interop.WdConstants.wdUndefined
                        ? Interop.WdUnderline.wdUnderlineSingle : Interop.WdUnderline.wdUnderlineNone;
                    break;
                case SteamFormat.Strikethrough:
                    var strike = selection.Font;
                    var hadStrike = strike.StrikeThrough == -1 || strike.DoubleStrikeThrough == -1;
                    strike.DoubleStrikeThrough = 0;
                    strike.StrikeThrough = hadStrike ? 0 : -1;
                    break;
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
                case SteamFormat.BulletList:
                    range.ListFormat.ApplyBulletDefault();
                    break;
                case SteamFormat.NumberedList:
                    range.ListFormat.ApplyNumberDefault();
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

            object target = allHaveStyle ? WordRangeReader.BuiltIn(document.Styles, Interop.WdBuiltinStyle.wdStyleNormal) : style;
            foreach (var paragraph in paragraphs)
                paragraph.set_Style(ref target);
        }

        private static Interop.Style GetCodeStyle(Interop.Styles styles)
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

            var styles = document.Styles;
            var spoiler = WordRangeReader.FindStyle(styles, WordRangeReader.SpoilerStyle);
            if (spoiler == null)
            {
                spoiler = styles.Add(WordRangeReader.SpoilerStyle, Interop.WdStyleType.wdStyleTypeCharacter);
                spoiler.Font.Shading.BackgroundPatternColor = Interop.WdColor.wdColorGray20;
            }

            var remove = true;
            foreach (var part in parts)
            {
                var coveredEnd = part.Start;
                foreach (var span in WordRangeReader.FindSpoilers(part, spoiler))
                {
                    if (span.Start > coveredEnd)
                        break;
                    coveredEnd = span.End;
                }
                remove &= coveredEnd == part.End;
            }

            object target = remove ? (object)Interop.WdBuiltinStyle.wdStyleDefaultParagraphFont : spoiler;
            foreach (var part in parts)
                part.set_Style(ref target);
        }

        private static void ToggleDivider(Interop.Document document, Interop.Range range)
        {
            var paragraph = range.Paragraphs.Last;
            var content = paragraph.Range;
            object target;
            if (((Interop.Style)(object)paragraph.get_Style()).NameLocal == WordRangeReader.DividerStyle)
            {
                target = WordRangeReader.BuiltIn(document.Styles, Interop.WdBuiltinStyle.wdStyleNormal);
                paragraph.set_Style(ref target);
                return;
            }

            if (content.Text.TrimEnd('\r', '\a').Length > 0)
            {
                var next = content.End;
                content.InsertParagraphAfter();
                paragraph = document.Range(next, next).Paragraphs[1];
            }

            var style = WordRangeReader.FindStyle(document.Styles, WordRangeReader.DividerStyle);
            if (style == null)
            {
                style = document.Styles.Add(WordRangeReader.DividerStyle, Interop.WdStyleType.wdStyleTypeParagraph);
                style.ParagraphFormat.Borders[Interop.WdBorderType.wdBorderBottom].LineStyle = Interop.WdLineStyle.wdLineStyleSingle;
            }

            target = style;
            paragraph.set_Style(ref target);
        }
    }
}
