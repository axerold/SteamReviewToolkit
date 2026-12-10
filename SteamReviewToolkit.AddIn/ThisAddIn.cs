using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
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
            counter = new LiveCounter(Application, CustomTaskPanes, () => GetExportContent(false), GoToSection, ShowHistory);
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
            return new SteamRibbon(CopyBbCode, () => counter?.Show(), ApplyFormat, ChangeReviewArea);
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
                var paragraphs = GetExportContent(true).Paragraphs;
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

        private void ChangeReviewArea(ReviewAreaCommand command)
        {
            try
            {
                if (Application.Documents.Count == 0)
                {
                    ShowMessage("Откройте документ Word.");
                    return;
                }

                var document = Application.ActiveDocument;
                if (command == ReviewAreaCommand.GoTo)
                {
                    var area = WordReviewArea.Resolve(document, out var configured);
                    if (area == null)
                    {
                        ShowMessage(configured ? "Область обзора потеряна. Задайте её заново." : "Задайте область обзора по выделенным абзацам.");
                        return;
                    }

                    area.Collapse(Interop.WdCollapseDirection.wdCollapseStart);
                    area.Select();
                    return;
                }

                if (document.ReadOnly || document.ProtectionType != Interop.WdProtectionType.wdNoProtection)
                {
                    ShowMessage("Область обзора можно менять в документе, доступном для редактирования.");
                    return;
                }

                if (command == ReviewAreaCommand.Set && !WordReviewArea.SetFromSelection(Application))
                {
                    ShowMessage("Выделите абзацы обзора в основном тексте документа.");
                    return;
                }

                if (command == ReviewAreaCommand.Clear && !WordReviewArea.Clear(Application))
                {
                    ShowMessage("Область обзора ещё не задана.");
                    return;
                }

                counter?.RefreshScope();
            }
            catch (ExternalException)
            {
                ShowMessage("Word не смог изменить или открыть область обзора. Проверьте выделение и доступ к документу.");
            }
        }

        private void GoToSection(ReviewSection section)
        {
            try
            {
                var source = GetExportContent(false);
                var paragraph = source.Paragraphs?.ElementAtOrDefault(section.ParagraphIndex);
                if (paragraph?.SourceStart == null || ReviewSection.HeadingLevel(paragraph.Kind) != section.Level ||
                    (section.Level != 0 && ReviewSection.ReadTitle(paragraph) != section.Title))
                {
                    counter?.RequestRefresh();
                    return;
                }

                var point = source.ScopeKey.StartsWith("selection:", StringComparison.Ordinal)
                    ? Application.Selection.Range.Duplicate : Application.ActiveDocument.Content;
                point.SetRange(paragraph.SourceStart.Value, paragraph.SourceStart.Value);
                point.Select();
                Application.ActiveWindow.ActivePane.Activate();
            }
            catch (ExternalException)
            {
                counter?.RequestRefresh();
            }
        }

        private void ShowHistory()
        {
            try
            {
                if (Application.Documents.Count == 0)
                    return;

                var document = Application.ActiveDocument;
                if (string.IsNullOrEmpty(document.Path))
                {
                    ShowMessage("Сохраните документ, чтобы открыть локальную историю снимков.");
                    return;
                }

                var content = GetExportContent(false);
                var analysis = content.Paragraphs == null ? null : ReviewAnalysis.Create(content.Paragraphs);
                using (var dialog = new HistoryDialog(new ReviewHistoryStore(document.FullName), content.Scope,
                    content.ScopeKey, analysis))
                    dialog.ShowDialog(new WordWindow((IntPtr)Application.ActiveWindow.Hwnd));
            }
            catch (ExternalException)
            {
                ShowMessage("Не удалось прочитать обзор. Закройте открытые диалоги Word и повторите попытку.");
            }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException)
            {
                ShowMessage("Не удалось открыть локальную историю. Проверьте доступ к папке приложения.");
            }
        }

        private sealed class WordWindow : IWin32Window
        {
            public WordWindow(IntPtr handle) => Handle = handle;
            public IntPtr Handle { get; }
        }

        private (string Scope, string ScopeKey, IEnumerable<ReviewParagraph> Paragraphs) GetExportContent(bool showMessages)
        {
            if (Application.Documents.Count == 0)
            {
                if (showMessages)
                    ShowMessage("Откройте документ Word.");
                return ("Нет документа", null, null);
            }

            var document = Application.ActiveDocument;
            var area = WordReviewArea.Resolve(document, out var configured, out var areaId);
            if (area != null)
                return ("Область обзора", "area:" + areaId, WordRangeReader.ReadReviewArea(document, area));
            if (configured)
            {
                if (showMessages)
                    ShowMessage("Область обзора потеряна или неоднозначна. Задайте её заново.");
                return ("Задайте область обзора заново", null, null);
            }

            var selection = Application.Selection;
            var selectionType = selection.Type;
            if (selectionType != Interop.WdSelectionType.wdSelectionIP &&
                selectionType != Interop.WdSelectionType.wdSelectionNormal)
            {
                if (showMessages)
                    ShowMessage("Выделите один непрерывный фрагмент текста или снимите выделение.");
                return ("Выделите непрерывный фрагмент", null, null);
            }

            if (selectionType == Interop.WdSelectionType.wdSelectionNormal)
            {
                var range = selection.Range;
                return ("Выделение", $"selection:{(int)range.StoryType}:{range.Start}:{range.End}",
                    WordRangeReader.ReadSelection(document, range));
            }
            return ("Весь документ", "document", WordRangeReader.ReadDocument(document));
        }

        private static void ShowMessage(string message)
        {
            MessageBox.Show(message, "Steam Review Toolkit", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
