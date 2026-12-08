using System;

namespace SteamReviewToolkit.Core
{
    public sealed class TextRun
    {
        public TextRun(string text, TextStyle style = TextStyle.None, string link = null)
        {
            Text = text ?? throw new ArgumentNullException(nameof(text));
            Style = style;
            Link = link;
        }

        public string Text { get; }
        public TextStyle Style { get; }
        public string Link { get; }
    }
}
