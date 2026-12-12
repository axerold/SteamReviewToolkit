using System;
using System.IO;
using System.Drawing;


using System.Runtime.InteropServices;
using SteamReviewToolkit.Word;
using Office = Microsoft.Office.Core;

namespace SteamReviewToolkit.AddIn
{
    internal enum ReviewAreaCommand
    {
        Set, GoTo, Clear
    }

    [ComVisible(true)]
    public sealed class SteamRibbon : Office.IRibbonExtensibility
    {
        private readonly Action copyBbCode;
        private readonly Action showCounter;
        private readonly Action<SteamFormat> applyFormat;
        private readonly Action<ReviewAreaCommand> changeArea;
        private readonly Action<bool> importReview;
        private readonly Action showSymbols;
        private readonly Action showTypography;
        private readonly Action showWordFilter;
        private readonly Action showUpdates;
        private readonly Action showAbout;

        internal SteamRibbon(Action copyBbCode, Action showCounter, Action<SteamFormat> applyFormat,
            Action<ReviewAreaCommand> changeArea, Action<bool> importReview, Action showSymbols, Action showTypography,
            Action showWordFilter, Action showUpdates, Action showAbout)
        {
            this.copyBbCode = copyBbCode;
            this.showCounter = showCounter;
            this.applyFormat = applyFormat;
            this.changeArea = changeArea;
            this.importReview = importReview;
            this.showSymbols = showSymbols;
            this.showTypography = showTypography;
            this.showWordFilter = showWordFilter;
            this.showUpdates = showUpdates;
            this.showAbout = showAbout;
        }

        public string GetCustomUI(string ribbonId)
        {
            if (ribbonId != "Microsoft.Word.Document")
                return null;

            using (var stream = typeof(SteamRibbon).Assembly.GetManifestResourceStream("SteamReviewToolkit.AddIn.SteamRibbon.xml"))
            using (var reader = new StreamReader(stream))
                return reader.ReadToEnd();
        }

        public void OnCopyBbCode(Office.IRibbonControl control)
        {
            copyBbCode();
        }

        public void OnShowCounter(Office.IRibbonControl control)
        {
            showCounter();
        }

        public void OnFormat(Office.IRibbonControl control)
        {
            if (Enum.TryParse<SteamFormat>(control.Tag, out var format))
                applyFormat(format);
        }

        public void OnReviewArea(Office.IRibbonControl control)
        {
            if (Enum.TryParse<ReviewAreaCommand>(control.Tag, out var command))
                changeArea(command);
        }

        public void OnImportBbCode(Office.IRibbonControl control) => importReview(false);

        public void OnCleanReview(Office.IRibbonControl control) => importReview(true);

        public void OnShowSymbols(Office.IRibbonControl control) => showSymbols();

        public void OnShowTypography(Office.IRibbonControl control) => showTypography();

        public void OnShowWordFilter(Office.IRibbonControl control) => showWordFilter();

        public void OnShowUpdates(Office.IRibbonControl control) => showUpdates();

        public void OnShowAbout(Office.IRibbonControl control) => showAbout();

        public object LoadImage(string imageId)
        {
            var assembly = typeof(SteamRibbon).Assembly;
            using (var stream = assembly.GetManifestResourceStream("SteamReviewToolkit.AddIn.RibbonIcons." + imageId + ".png"))
            {
                if (stream == null)
                    return null;

                using (var bitmap = new Bitmap(stream))
                    return new Bitmap(bitmap);
            }
        }
    }
}
