using System.Globalization;

namespace SteamReviewToolkit.Core
{
    public readonly struct BbCodeCount
    {
        public const int Limit = 8000;

        private static readonly NumberFormatInfo Format = new NumberFormatInfo { NumberGroupSeparator = " " };

        public BbCodeCount(string bbCode)
        {
            Length = bbCode.Length;
        }

        public int Length { get; }
        public bool ExceedsLimit => Length > Limit;

        public override string ToString() => $"{Length.ToString("N0", Format)} / {Limit.ToString("N0", Format)}";
    }
}
