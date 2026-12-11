using System;
using System.Collections.Generic;

namespace SteamReviewToolkit.Core
{
    public sealed class TextEdit
    {
        internal TextEdit(int start, string before, string after)
        {
            Start = start;
            Before = before;
            After = after;
        }

        public int Start { get; }
        public string Before { get; }
        public string After { get; }
    }

    public sealed class TextSuggestion
    {
        internal TextSuggestion(int start, string before, string after, string context, params TextEdit[] edits)
        {
            Start = start;
            Before = before;
            After = after;
            Context = context;
            Edits = edits;
        }

        public int Start { get; }
        public string Before { get; }
        public string After { get; }
        public string Context { get; }
        public IReadOnlyList<TextEdit> Edits { get; }

        internal static string Excerpt(string text, int start, int length)
        {
            var left = Math.Max(0, start - 26);
            var right = Math.Min(text.Length, start + length + 26);
            return (left > 0 ? "…" : "") + text.Substring(left, right - left) + (right < text.Length ? "…" : "");
        }
    }
}
