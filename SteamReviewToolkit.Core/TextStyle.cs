using System;

namespace SteamReviewToolkit.Core
{
    [Flags]
    public enum TextStyle
    {
        None = 0,
        Bold = 1,
        Italic = 2,
        Underline = 4,
        Strikethrough = 8,
        Spoiler = 16
    }
}
