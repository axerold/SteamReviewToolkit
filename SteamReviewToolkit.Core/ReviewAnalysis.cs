using System;
using System.Collections.Generic;
using System.Linq;

namespace SteamReviewToolkit.Core
{
    public sealed class ReviewSection
    {
        internal ReviewSection(string title, int level, int paragraphIndex, int parentIndex)
        {
            Title = title;
            Level = level;
            ParagraphIndex = paragraphIndex;
            ParentIndex = parentIndex;
        }

        public string Title { get; }
        public int Level { get; }
        public int ParagraphIndex { get; }
        public int ParentIndex { get; }
        public int OwnLength { get; internal set; }
        public int TotalLength { get; internal set; }

        public static int HeadingLevel(ParagraphKind kind)
        {
            switch (kind)
            {
                case ParagraphKind.Heading1: return 1;
                case ParagraphKind.Heading2: return 2;
                case ParagraphKind.Heading3: return 3;
                default: return 0;
            }
        }

        public static string ReadTitle(ReviewParagraph paragraph) => string.Concat(paragraph.Runs.Select(run => run.Text)).Trim();
    }

    public sealed class ReviewAnalysis
    {
        private ReviewAnalysis(string bbCode, IReadOnlyList<ReviewSection> sections)
        {
            BbCode = bbCode;
            Sections = sections;
        }

        public string BbCode { get; }
        public IReadOnlyList<ReviewSection> Sections { get; }

            // Buffer lazy heading runs because the serializer and title must use the same Word text.
        public static ReviewAnalysis Create(IEnumerable<ReviewParagraph> paragraphs)
        {
            if (paragraphs == null)
                throw new ArgumentNullException(nameof(paragraphs));

            var sections = new List<ReviewSection>();
            var current = -1;
            var paragraphIndex = 0;
            var bbCode = BbCodeWriter.WriteDocument(paragraphs.Select(paragraph =>
                ReviewSection.HeadingLevel(paragraph.Kind) == 0 || paragraph.Runs is IReadOnlyList<TextRun> ? paragraph :
                    new ReviewParagraph(paragraph.Runs.ToArray(), paragraph.Kind, paragraph.ListLevel,
                        paragraph.StartsList, paragraph.SourceStart)), (paragraph, length) =>
            {
                var level = ReviewSection.HeadingLevel(paragraph.Kind);
                if (level != 0 || current == -1)
                {
                    var parent = current;
                    while (parent >= 0 && (sections[parent].Level == 0 || sections[parent].Level >= level))
                        parent = sections[parent].ParentIndex;

                    current = sections.Count;
                    sections.Add(new ReviewSection(level == 0 ? "" : ReviewSection.ReadTitle(paragraph),
                        level, paragraphIndex, parent));
                }

                sections[current].OwnLength += length;
                sections[current].TotalLength += length;
                paragraphIndex++;
            });

            for (var index = sections.Count - 1; index >= 0; index--)
            {
                var section = sections[index];
                if (section.ParentIndex >= 0)
                    sections[section.ParentIndex].TotalLength += section.TotalLength;
            }

            return new ReviewAnalysis(bbCode, sections.AsReadOnly());
        }
    }
}
