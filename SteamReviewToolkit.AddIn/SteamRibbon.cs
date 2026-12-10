using System;
using System.IO;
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

        internal SteamRibbon(Action copyBbCode, Action showCounter, Action<SteamFormat> applyFormat,
            Action<ReviewAreaCommand> changeArea, Action<bool> importReview)
        {
            this.copyBbCode = copyBbCode;
            this.showCounter = showCounter;
            this.applyFormat = applyFormat;
            this.changeArea = changeArea;
            this.importReview = importReview;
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
    }
}
