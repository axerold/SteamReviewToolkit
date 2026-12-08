using System.Collections.Generic;

namespace SteamReviewToolkit.Core
{
    public enum ParagraphKind
    {
        Text, Heading1, Heading2, Heading3, Quote, Code, Divider, Bullet, Number
    }

    public sealed class ReviewParagraph
    {
        public ReviewParagraph(IEnumerable<TextRun> runs, ParagraphKind kind = ParagraphKind.Text,
            int listLevel = 1, bool startsList = false)
        {
            Runs = runs;
            Kind = kind;
            ListLevel = listLevel;
            StartsList = startsList;
        }

        public IEnumerable<TextRun> Runs { get; }
        public ParagraphKind Kind { get; }
        public int ListLevel { get; }
        public bool StartsList { get; }
    }
}
