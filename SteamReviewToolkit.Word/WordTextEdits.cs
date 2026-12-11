using System;
using System.Collections.Generic;
using System.Linq;
using SteamReviewToolkit.Core;
using Interop = Microsoft.Office.Interop.Word;

namespace SteamReviewToolkit.Word
{
    public static class WordTextEdits
    {
        public static IReadOnlyList<(int Start, string Text)> ReadText(Interop.Document document, Interop.Range scope)
        {
            var segments = new List<(int Start, string Text)>();
            if (scope.StoryType != Interop.WdStoryType.wdMainTextStory)
                return segments;

            var start = scope.Start;
            var end = scope.End;
            foreach (Interop.Paragraph paragraph in scope.Paragraphs)
            {
                var range = paragraph.Range;
                var from = Math.Max(start, range.Start);
                var to = Math.Min(end, range.End - 1);
                if (from >= to || ((Interop.Style)(object)paragraph.get_Style()).NameLocal == WordRangeReader.CodeStyle)
                    continue;

                var excluded = new List<(int Start, int End)>();
                foreach (Interop.Field field in range.Fields)
                    excluded.Add((field.Code.Start - 1, field.Result.End + 1));
                foreach (Interop.Hyperlink link in range.Hyperlinks)
                    excluded.Add((link.Range.Start, link.Range.End));

                foreach (var span in excluded.OrderBy(span => span.Start))
                {
                    if (span.End <= from)
                        continue;
                    AddText(document, segments, from, Math.Min(to, span.Start));
                    from = Math.Max(from, span.End);
                    if (from >= to)
                        break;
                }
                AddText(document, segments, from, to);
            }
            return segments;
        }

        private static void AddText(Interop.Document document, List<(int Start, string Text)> segments, int start, int end)
        {
            if (start >= end)
                return;
            var text = document.Range(start, end).Text;
            // Word positions can include control markers that are absent from the returned text.
            if (text != null && text.Length == end - start)
                segments.Add((start, text));
        }

        public static bool Apply(Interop.Document document, Interop.Range scope, IEnumerable<TextEdit> edits, string undoLabel)
        {
            var ordered = edits.OrderByDescending(edit => edit.Start).ToArray();
            var limit = scope.End;
            foreach (var edit in ordered)
            {
                var end = edit.Start + edit.Before.Length;
                if (edit.Start < scope.Start || end > limit ||
                    document.Range(edit.Start, end).Text != edit.Before)
                    return false;
                limit = edit.Start;
            }
            if (ordered.Length == 0)
                return true;

            var changed = false;
            var undo = document.Application.UndoRecord;
            undo.StartCustomRecord(undoLabel);
            try
            {
                foreach (var edit in ordered)
                {
                    document.Range(edit.Start, edit.Start + edit.Before.Length).Text = edit.After;
                    changed = true;
                }
            }
            catch
            {
                undo.EndCustomRecord();
                if (changed)
                    document.Undo();
                throw;
            }
            undo.EndCustomRecord();
            return true;
        }
    }
}
