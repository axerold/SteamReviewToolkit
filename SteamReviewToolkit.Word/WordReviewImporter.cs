using System;
using System.Linq;
using SteamReviewToolkit.Core;
using Interop = Microsoft.Office.Interop.Word;

namespace SteamReviewToolkit.Word
{
    public static class WordReviewImporter
    {
        public static void Insert(Interop.Application word, Interop.Range target, BbCodeImport import)
        {
            Write(word, target, import, false);
        }

        public static void Clean(Interop.Application word, Interop.Range target, BbCodeImport import)
        {
            Write(word, target, import, true);
        }

        private static void Write(Interop.Application word, Interop.Range target, BbCodeImport import, bool clean)
        {
            if (target.StoryType != Interop.WdStoryType.wdMainTextStory || target.Tables.Count != 0)
                throw new InvalidOperationException("Выберите обычные абзацы в основном тексте документа.");

            var document = word.ActiveDocument;
            var start = target.Start;
            var originalEnd = target.End;
            var hasMarkupChanges = !clean || import.Edits.Count > 0;
            var block = hasMarkupChanges && import.Paragraphs.Any(paragraph => paragraph.Kind != ParagraphKind.Text);
            var lastText = document.Range(Math.Max(start, originalEnd - 1), Math.Max(start, originalEnd - 1));
            var firstParagraph = target.Paragraphs.First.Range;
            var lastParagraph = lastText.Paragraphs.First.Range;
            var prefix = block && HasText(document, firstParagraph.Start, start);
            var suffix = block && HasText(document, originalEnd, lastParagraph.End - 1);
            var finalDivider = import.Paragraphs.Count > 0 &&
                import.Paragraphs[import.Paragraphs.Count - 1].Kind == ParagraphKind.Divider &&
                originalEnd >= document.Content.End - 1;
            var changed = false;
            var recordOpen = true;

            var undo = word.UndoRecord;
            undo.StartCustomRecord(clean ? "Steam: очистить BBCode" : "Steam: импортировать BBCode");
            try
            {
                if (!hasMarkupChanges)
                {
                    NormalizeStyles(document, start, originalEnd, () => changed = true);
                    return;
                }

                if (clean)
                {
                    foreach (var edit in import.Edits.Reverse())
                    {
                        document.Range(start + edit.Start, start + edit.End).Text = edit.Text;
                        changed = true;
                    }
                }
                else if (target.Start != target.End || import.Text.Length != 0)
                {
                    target.Text = import.Text;
                    changed = true;
                }

                var end = start + import.Text.Length;
                if (suffix || finalDivider)
                {
                    document.Range(end, end).Text = "\r";
                    changed = true;
                }
                if (prefix)
                {
                    document.Range(start, start).Text = "\r";
                    changed = true;
                    start++;
                    end++;
                }

                if (clean)
                    NormalizeStyles(document, start, end, () => changed = true);
                else if (start != end)
                    document.Range(start, end).Font.Reset();

                var starts = FormatParagraphs(document, import, start, clean, block);
                changed |= block;
                var caretPosition = finalDivider ? end + 1 : end;
                var continuation = document.Range(caretPosition, caretPosition);
                if (finalDivider)
                    SetStyle(continuation.Paragraphs.First, WordRangeReader.BuiltIn(document.Styles, Interop.WdBuiltinStyle.wdStyleNormal));

                FormatRuns(document, import, starts);
                if (!clean || finalDivider)
                    continuation.Select();
            }
            catch
            {
                recordOpen = false;
                undo.EndCustomRecord();
                if (changed)
                    document.Undo();
                throw;
            }
            finally
            {
                if (recordOpen)
                    undo.EndCustomRecord();
            }
        }

        private static void NormalizeStyles(Interop.Document document, int start, int end, Action markChanged)
        {
            var target = document.Range(start, end);
            foreach (Interop.Paragraph paragraph in target.Paragraphs)
            {
                var paragraphRange = paragraph.Range;
                var from = Math.Max(start, paragraphRange.Start);
                var to = Math.Min(end, paragraphRange.End - 1);
                if (paragraphRange.Start < end && !HasText(document, paragraphRange.Start, from) &&
                    !HasText(document, to, paragraphRange.End - 1) &&
                    paragraphRange.ListFormat.ListType == Interop.WdListType.wdListNoNumbering)
                {
                    paragraphRange.ParagraphFormat.Reset();
                    markChanged();
                }

                if (from >= to)
                    continue;

                var range = document.Range(from, to);
                // A reset can remove character styles and change the adjacent formatting runs.
                var formats = WordRangeReader.ReadCharacterFormattingRanges(range).Select(span =>
                {
                    var run = document.Range(span.Start, span.End);
                    var font = run.Font;
                    var style = (Interop.Style)(object)document.Range(span.Start, span.Start + 1).get_Style();
                    return new
                    {
                        Run = run,
                        Style = style.Type == Interop.WdStyleType.wdStyleTypeCharacter ? style : null,
                        font.Bold, font.Italic, font.Underline, font.StrikeThrough, font.DoubleStrikeThrough,
                        font.Subscript, font.Superscript, font.Hidden
                    };
                }).ToArray();

                foreach (var format in formats)
                {
                    var font = format.Run.Font;
                    font.Reset();
                    markChanged();

                    if (format.Style != null &&
                        ((Interop.Style)(object)format.Run.get_Style()).NameLocal != format.Style.NameLocal)
                    {
                        object style = format.Style;
                        format.Run.set_Style(ref style);
                        font = format.Run.Font;
                    }

                    const int undefined = (int)Interop.WdConstants.wdUndefined;
                    if (format.Bold != undefined && font.Bold != format.Bold) font.Bold = format.Bold;
                    if (format.Italic != undefined && font.Italic != format.Italic) font.Italic = format.Italic;
                    if ((int)format.Underline != undefined && font.Underline != format.Underline) font.Underline = format.Underline;
                    if (format.StrikeThrough != undefined && font.StrikeThrough != format.StrikeThrough)
                        font.StrikeThrough = format.StrikeThrough;
                    if (format.DoubleStrikeThrough != undefined && font.DoubleStrikeThrough != format.DoubleStrikeThrough)
                        font.DoubleStrikeThrough = format.DoubleStrikeThrough;
                    if (format.Subscript != undefined && font.Subscript != format.Subscript) font.Subscript = format.Subscript;
                    if (format.Superscript != undefined && font.Superscript != format.Superscript) font.Superscript = format.Superscript;
                    if (format.Hidden != undefined && font.Hidden != format.Hidden) font.Hidden = format.Hidden;
                }
            }
        }

        private static bool HasText(Interop.Document document, int start, int end)
        {
            if (start >= end)
                return false;

            // Content controls can occupy Word positions without adding any visible text.
            var text = document.Range(start, end).Text;
            return !string.IsNullOrEmpty(text) && text.Any(character => !char.IsControl(character) || character == '\t');
        }

        private static int[] FormatParagraphs(Interop.Document document, BbCodeImport import, int start, bool clean, bool block)
        {
            var starts = new int[import.Paragraphs.Count + 1];
            starts[0] = start;
            for (var index = 0; index < import.Paragraphs.Count; index++)
                starts[index + 1] = starts[index] + import.Paragraphs[index].Runs.Sum(run => run.Text.Length) + 1;

            var styles = document.Styles;
            for (var index = 0; index < import.Paragraphs.Count; index++)
            {
                var paragraph = import.Paragraphs[index];
                if (IsList(paragraph))
                {
                    index = FormatList(document, import, starts, index) - 1;
                    continue;
                }

                var range = document.Range(starts[index], starts[index]);
                switch (paragraph.Kind)
                {
                    case ParagraphKind.Heading1:
                        SetStyle(range.Paragraphs.First, WordRangeReader.BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleHeading1));
                        break;
                    case ParagraphKind.Heading2:
                        SetStyle(range.Paragraphs.First, WordRangeReader.BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleHeading2));
                        break;
                    case ParagraphKind.Heading3:
                        SetStyle(range.Paragraphs.First, WordRangeReader.BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleHeading3));
                        break;
                    case ParagraphKind.Quote:
                        SetStyle(range.Paragraphs.First, WordRangeReader.BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleQuote));
                        break;
                    case ParagraphKind.Code:
                        SetStyle(range.Paragraphs.First, WordFormatting.GetCodeStyle(styles));
                        break;
                    case ParagraphKind.Divider:
                        SetStyle(range.Paragraphs.First, WordFormatting.GetDividerStyle(styles));
                        break;
                    case ParagraphKind.Text:
                        if (!clean && block)
                            SetStyle(range.Paragraphs.First, WordRangeReader.BuiltIn(styles, Interop.WdBuiltinStyle.wdStyleNormal));
                        break;
                }
            }
            return starts;
        }

        private static bool IsList(ReviewParagraph paragraph) =>
            paragraph.Kind == ParagraphKind.Bullet || paragraph.Kind == ParagraphKind.Number;

        private static int FormatList(Interop.Document document, BbCodeImport import, int[] starts, int first)
        {
            var template = document.ListTemplates.Add(OutlineNumbered: true);
            var kinds = new ParagraphKind[9];
            var last = first;
            var normal = WordRangeReader.BuiltIn(document.Styles, Interop.WdBuiltinStyle.wdStyleNormal);
            while (last < import.Paragraphs.Count && IsList(import.Paragraphs[last]))
            {
                var paragraph = import.Paragraphs[last];
                var level = Math.Min(9, paragraph.ListLevel);
                var levelKind = kinds[level - 1];
                if (last > first && ((paragraph.StartsList && level == 1) ||
                    (levelKind != ParagraphKind.Text && levelKind != paragraph.Kind)))
                    break;

                if (levelKind == ParagraphKind.Text)
                {
                    ConfigureListLevel(template.ListLevels[level], level, paragraph.Kind);
                    kinds[level - 1] = paragraph.Kind;
                }
                SetStyle(document.Range(starts[last], starts[last]).Paragraphs.First, normal);
                last++;
            }

            var group = document.Range(starts[first], starts[last] - 1);
            group.ListFormat.ApplyListTemplateWithLevel(template, false,
                Interop.WdListApplyTo.wdListApplyToSelection, Interop.WdDefaultListBehavior.wdWord10ListBehavior, 1);
            for (var index = first; index < last; index++)
                document.Range(starts[index], starts[index]).ListFormat.ListLevelNumber = Math.Min(9, import.Paragraphs[index].ListLevel);
            return last;
        }

        private static void ConfigureListLevel(Interop.ListLevel format, int level, ParagraphKind kind)
        {
            var bullet = kind == ParagraphKind.Bullet;
            format.NumberFormat = bullet ? "•" : $"%{level}.";
            format.NumberStyle = bullet ? Interop.WdListNumberStyle.wdListNumberStyleBullet :
                Interop.WdListNumberStyle.wdListNumberStyleArabic;
            format.NumberPosition = (level - 1) * 18;
            format.TextPosition = level * 18;
            format.TabPosition = level * 18;
            format.StartAt = 1;
        }

        private static void SetStyle(Interop.Paragraph paragraph, Interop.Style style)
        {
            object target = style;
            paragraph.set_Style(ref target);
        }

        private static void FormatRuns(Interop.Document document, BbCodeImport import, int[] starts)
        {
            Interop.Style spoiler = null;
            // Word hyperlink fields add internal positions. Work backwards so earlier offsets stay valid.
            for (var index = import.Paragraphs.Count - 1; index >= 0; index--)
            {
                var runs = import.Paragraphs[index].Runs.ToArray();
                var end = starts[index] + runs.Sum(run => run.Text.Length);
                for (var runIndex = runs.Length - 1; runIndex >= 0; runIndex--)
                {
                    var run = runs[runIndex];
                    var start = end - run.Text.Length;
                    if (run.Style != TextStyle.None || run.Link != null)
                    {
                        var range = document.Range(start, end);
                        if (run.Link != null)
                            range = document.Hyperlinks.Add(range, Address: run.Link).Range;
                        if ((run.Style & TextStyle.Spoiler) != 0)
                        {
                            if (spoiler == null)
                                spoiler = WordFormatting.GetSpoilerStyle(document.Styles);
                            WordFormatting.SetSpoilerStyle(range, spoiler, false);
                        }
                        var font = range.Font;
                        if ((run.Style & TextStyle.Bold) != 0) font.Bold = -1;
                        if ((run.Style & TextStyle.Italic) != 0) font.Italic = -1;
                        if ((run.Style & TextStyle.Underline) != 0) font.Underline = Interop.WdUnderline.wdUnderlineSingle;
                        if ((run.Style & TextStyle.Strikethrough) != 0) font.StrikeThrough = -1;
                    }
                    end = start;
                }
            }
        }
    }
}
