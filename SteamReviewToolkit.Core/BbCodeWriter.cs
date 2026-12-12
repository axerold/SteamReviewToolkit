using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace SteamReviewToolkit.Core
{
    public static class BbCodeWriter
    {
        private static readonly (TextStyle Style, string Name)[] Tags =
        {
            (TextStyle.Spoiler, "spoiler"),
            (TextStyle.Bold, "b"),
            (TextStyle.Italic, "i"),
            (TextStyle.Underline, "u"),
            (TextStyle.Strikethrough, "strike")
        };

        public static string Write(IEnumerable<TextRun> runs)
        {
            if (runs == null)
                throw new ArgumentNullException(nameof(runs));

            var result = new StringBuilder();
            var openTags = new (string Name, string Argument)[Tags.Length + 1];
            var nextTags = new (string Name, string Argument)[Tags.Length + 1];
            var openCount = 0;

            foreach (var run in runs)
            {
                if (run.Text.Length == 0)
                    continue;

                var nextCount = 0;
                foreach (var tag in Tags)
                {
                    if ((run.Style & tag.Style) != 0)
                        nextTags[nextCount++] = (tag.Name, null);

                    if (tag.Style == TextStyle.Spoiler && !string.IsNullOrWhiteSpace(run.Link))
                        nextTags[nextCount++] = ("url", EscapeLink(run.Link));
                }

                // Preserve the shared outer tags and close the others in reverse order.
                var sharedCount = 0;
                while (sharedCount < openCount && sharedCount < nextCount &&
                       openTags[sharedCount] == nextTags[sharedCount])
                {
                    sharedCount++;
                }

                while (openCount > sharedCount)
                    CloseTag(result, openTags[--openCount].Name);

                while (openCount < nextCount)
                {
                    var tag = nextTags[openCount];
                    result.Append('[').Append(tag.Name);
                    if (tag.Argument != null)
                        result.Append('=').Append(tag.Argument);
                    result.Append(']');
                    openTags[openCount++] = tag;
                }

                result.Append(run.Text);
            }

            while (openCount > 0)
                CloseTag(result, openTags[--openCount].Name);

            return result.ToString();
        }

        public static string WriteDocument(IEnumerable<ReviewParagraph> paragraphs) => WriteDocument(paragraphs, null);

        public static (int Paragraph, string Tag)? FindLiteralTag(IReadOnlyList<ReviewParagraph> paragraphs)
        {
            for (var index = 0; index < paragraphs.Count; index++)
            {
                var paragraph = paragraphs[index];
                if (paragraph.Kind == ParagraphKind.Divider)
                    continue;

                var text = string.Concat(paragraph.Runs.Select(run => run.Text));
                var tag = BbCodeReader.FindLiteralTag(text, paragraph.Kind == ParagraphKind.Code);
                if (tag != null)
                    return (index + 1, tag);
            }
            return null;
        }

        internal static string WriteDocument(IEnumerable<ReviewParagraph> paragraphs, Action<ReviewParagraph, int> recordLength)
        {
            if (paragraphs == null)
                throw new ArgumentNullException(nameof(paragraphs));

            var result = new StringBuilder();
            var lists = new List<(ParagraphKind Kind, int Level)>();
            ReviewParagraph previous = null;
            var paragraphStart = 0;
            string openBlock = null;

            foreach (var paragraph in paragraphs)
            {
                var kind = paragraph.Kind;
                var block = kind == ParagraphKind.Quote ? "quote" : kind == ParagraphKind.Code ? "code" : null;
                var inList = kind == ParagraphKind.Bullet || kind == ParagraphKind.Number;
                var level = inList ? Math.Max(1, paragraph.ListLevel) : 0;

                if (openBlock != null && openBlock != block)
                    CloseTag(result, openBlock);

                CloseLists(result, lists, level);
                if (inList && lists.Count > 0)
                {
                    var activeList = lists[lists.Count - 1];
                    if (activeList.Level == level && (activeList.Kind != kind || paragraph.StartsList))
                        CloseLists(result, lists, level - 1);
                }

                // Closing tags belong to the paragraph before this boundary. The separator belongs to the next one.
                if (previous != null)
                    recordLength?.Invoke(previous, result.Length - paragraphStart);
                paragraphStart = result.Length;
                if (previous != null)
                    result.Append('\n');
                previous = paragraph;

                if (block != null && openBlock != block)
                    result.Append('[').Append(block).Append(']');
                openBlock = block;

                if (inList)
                {
                    if (lists.Count == 0 || lists[lists.Count - 1].Level < level)
                    {
                        lists.Add((kind, level));
                        result.Append('[').Append(ListTag(kind)).Append("]\n");
                    }
                    result.Append("[*]");
                }

                if (kind == ParagraphKind.Divider)
                {
                    result.Append("[hr][/hr]");
                    continue;
                }
                if (kind == ParagraphKind.Code)
                {
                    foreach (var run in paragraph.Runs)
                        result.Append(run.Text);
                    continue;
                }

                var text = Write(paragraph.Runs);
                var heading = kind == ParagraphKind.Heading1 ? "h1" : kind == ParagraphKind.Heading2 ? "h2" :
                    kind == ParagraphKind.Heading3 ? "h3" : null;
                if (heading != null && text.Length > 0)
                {
                    result.Append('[').Append(heading).Append(']').Append(text);
                    CloseTag(result, heading);
                }
                else
                    result.Append(text);
            }

            if (openBlock != null)
                CloseTag(result, openBlock);
            CloseLists(result, lists, 0);
            if (previous != null)
                recordLength?.Invoke(previous, result.Length - paragraphStart);
            return result.ToString();
        }

        private static string EscapeLink(string link) => link.Trim().Replace("[", "%5B").Replace("]", "%5D")
            .Replace(" ", "%20").Replace("\r", "%0D").Replace("\n", "%0A").Replace("\t", "%09");

        private static string ListTag(ParagraphKind kind) => kind == ParagraphKind.Bullet ? "list" : "olist";

        private static void CloseLists(StringBuilder result, List<(ParagraphKind Kind, int Level)> lists, int level)
        {
            while (lists.Count > 0 && lists[lists.Count - 1].Level > level)
            {
                var index = lists.Count - 1;
                result.Append('\n');
                CloseTag(result, ListTag(lists[index].Kind));
                lists.RemoveAt(index);
            }
        }

        private static void CloseTag(StringBuilder result, string name) => result.Append("[/").Append(name).Append(']');
    }
}
