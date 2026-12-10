using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using SteamReviewToolkit.Core;
using SteamReviewToolkit.Word;
using Interop = Microsoft.Office.Interop.Word;
using Office = Microsoft.Office.Core;

namespace SteamReviewToolkit.AddIn
{
    public sealed partial class ThisAddIn
    {
        private LiveCounter counter;
        private CopyShortcutHook copyShortcut;

        private void InternalStartup()
        {
            Startup += (_, __) => StartCounter();
            Shutdown += (_, __) => StopCounter();
        }

        private void StartCounter()
        {
            counter = new LiveCounter(Application, CustomTaskPanes, () => GetExportParagraphs(false));
            try
            {
                copyShortcut = new CopyShortcutHook(CopyBbCode);
            }
            catch (InvalidOperationException)
            {
                // Ribbon KeyTips remain available if this Word thread cannot install its shortcut hook.
            }
        }

        private void StopCounter()
        {
            copyShortcut?.Dispose();
            counter?.Dispose();
        }

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new SteamRibbon(CopyBbCode, () => counter?.Show(), ApplyFormat);
        }

        private void ApplyFormat(SteamFormat format)
        {
            try
            {
                if (Application.Documents.Count == 0)
                    return;

                WordFormatting.Apply(Application, format);
                counter?.RequestRefresh();
            }
            catch (ExternalException)
            {
                ShowMessage("Не удалось применить форматирование к текущему выделению.");
            }
        }

        private void CopyBbCode()
        {
            try
            {
                var paragraphs = GetExportParagraphs(true);
                if (paragraphs == null)
                    return;

                var bbCode = BbCodeWriter.WriteDocument(paragraphs);
                if (string.IsNullOrWhiteSpace(bbCode))
                {
                    ShowMessage("Нет текста для копирования.");
                    return;
                }

                Clipboard.SetText(bbCode, TextDataFormat.UnicodeText);
            }
            catch (ExternalException)
            {
                ShowMessage("Не удалось скопировать BBCode. Повторите попытку.");
            }
        }

        private IEnumerable<ReviewParagraph> GetExportParagraphs(bool showMessages)
        {
            if (Application.Documents.Count == 0)
            {
                if (showMessages)
                    ShowMessage("Откройте документ Word.");
                return null;
            }

            var selection = Application.Selection;
            var selectionType = selection.Type;
            if (selectionType != Interop.WdSelectionType.wdSelectionIP &&
                selectionType != Interop.WdSelectionType.wdSelectionNormal)
            {
                if (showMessages)
                    ShowMessage("Выделите один непрерывный фрагмент текста или снимите выделение.");
                return null;
            }

            var document = Application.ActiveDocument;
            return selectionType == Interop.WdSelectionType.wdSelectionNormal
                ? WordRangeReader.ReadSelection(document, selection.Range)
                : WordRangeReader.ReadDocument(document);
        }

        private static void ShowMessage(string message)
        {
            MessageBox.Show(message, "Steam Review Toolkit", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
