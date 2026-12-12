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
        private ReleaseDialog updatesDialog;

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
            updatesDialog?.Close();
            copyShortcut?.Dispose();
            counter?.Dispose();
        }

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new SteamRibbon(CopyBbCode, () => counter?.Show(), ApplyFormat, ChangeReviewArea, ImportReview,
                ShowSymbols, ShowTypography, ShowWordFilter, ShowUpdates, ShowAbout);
        }

        private void ShowUpdates()
        {
            if (updatesDialog != null)
            {
                updatesDialog.Activate();
                return;
            }

            var dialog = new ReleaseDialog(checkUpdates: true);
            updatesDialog = dialog;
            dialog.FormClosed += (_, __) => updatesDialog = null;
            dialog.Show(GetDialogOwner());
        }

        private void ShowAbout()
        {
            using (var dialog = new ReleaseDialog(checkUpdates: false))
                dialog.ShowDialog(GetDialogOwner());
        }

        private IWin32Window GetDialogOwner()
        {
            try
            {
                var window = Application.ActiveWindow;
                return window == null ? null : new WordWindow((IntPtr)window.Hwnd);
            }
            catch (COMException)
            {
                return null;
            }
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
                var (scope, _, paragraphs) = GetExportContent(true);
                if (paragraphs == null)
                    return;

                var snapshot = paragraphs.Select(paragraph => new ReviewParagraph(paragraph.Runs.ToArray(),
                    paragraph.Kind, paragraph.ListLevel, paragraph.StartsList, paragraph.SourceStart)).ToArray();
                var rawTag = BbCodeWriter.FindLiteralTag(snapshot);
                if (rawTag.HasValue && MessageBox.Show(new WordWindow((IntPtr)Application.ActiveWindow.Hwnd),
                    $"В абзаце {rawTag.Value.Paragraph} есть текст {rawTag.Value.Tag}, который Steam может принять за тег. Скопировать BBCode с этим текстом?",
                    "Проверка BBCode", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                    return;
                var bbCode = BbCodeWriter.WriteDocument(snapshot);
                if (string.IsNullOrWhiteSpace(bbCode))
                {
                    ShowMessage("Нет текста для копирования.");
                    return;
                }

                Clipboard.SetText(bbCode, TextDataFormat.UnicodeText);
                counter?.ReportCopy(scope, new BbCodeCount(bbCode));
            }
            catch (ExternalException)
            {
                ShowMessage("Не удалось скопировать BBCode. Повторите попытку.");
            }
        }

        private void ImportReview(bool clean)
        {
            try
            {
                if (Application.Documents.Count == 0)
                {
                    ShowMessage("Откройте документ Word.");
                    return;
                }

                var document = Application.ActiveDocument;
                if (document.ReadOnly || document.ProtectionType != Interop.WdProtectionType.wdNoProtection)
                {
                    ShowMessage("Откройте документ для редактирования.");
                    return;
                }

                var selection = Application.Selection;
                if (selection.Type != Interop.WdSelectionType.wdSelectionIP &&
                    selection.Type != Interop.WdSelectionType.wdSelectionNormal)
                {
                    ShowMessage("Выберите один непрерывный фрагмент основного текста.");
                    return;
                }

                var range = selection.Range;
                if (clean)
                {
                    var area = WordReviewArea.Resolve(document, out var configured);
                    if (configured && area == null)
                    {
                        ShowMessage("Область обзора недоступна. Задайте её заново.");
                        return;
                    }
                    if (range.Start == range.End)
                        range = area;
                    else if (area != null && (range.StoryType != area.StoryType ||
                        range.Start < area.Start || range.End > area.End))
                    {
                        ShowMessage("Выделите текст внутри области обзора или снимите выделение, чтобы очистить всю область.");
                        return;
                    }
                    if (range == null || range.Start == range.End)
                    {
                        ShowMessage("Выделите текст обзора для очистки.");
                        return;
                    }
                }

                if (range.StoryType != Interop.WdStoryType.wdMainTextStory)
                {
                    ShowMessage("Выберите место в основном тексте документа.");
                    return;
                }
                if (range.End == document.Content.End && range.End > range.Start)
                    range.End--;

                var source = clean ? range.Text : Clipboard.GetText(TextDataFormat.UnicodeText);
                if (string.IsNullOrWhiteSpace(source))
                {
                    ShowMessage(clean ? "В выбранном фрагменте нет текста." : "В буфере обмена нет текста.");
                    return;
                }
                var parsed = BbCodeReader.Read(source);
                if (clean && !parsed.HasConvertedTags)
                {
                    ShowMessage("В выбранном тексте нет поддерживаемых тегов BBCode для преобразования.");
                    return;
                }
                if (clean && source.Length != range.End - range.Start)
                {
                    ShowMessage("Фрагмент содержит поля Word. Очистите абзацы с BBCode отдельно.");
                    return;
                }

                if (clean)
                    WordReviewImporter.Clean(Application, range, parsed);
                else
                    WordReviewImporter.Insert(Application, range, parsed);
                counter?.RefreshScope();

                if (parsed.HasUnconvertedTags)
                    ShowMessage("Неизвестные, неподдерживаемые и незакрытые теги сохранены как текст.");
            }
            catch (InvalidOperationException error)
            {
                ShowMessage(error.Message);
            }
            catch (ExternalException)
            {
                ShowMessage("Word не смог обработать этот фрагмент. Проверьте выделение и повторите попытку.");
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

        private void ShowSymbols()
        {
            try
            {
                var document = GetEditableDocument();
                if (document == null)
                    return;

                var selection = Application.Selection;
                if (!IsTextSelection(selection))
                {
                    ShowMessage("Поставьте курсор или выделите один непрерывный фрагмент текста.");
                    return;
                }
                var target = selection.Range.Duplicate;
                if (target.StoryType != Interop.WdStoryType.wdMainTextStory)
                {
                    ShowMessage("Выберите место в основном тексте документа.");
                    return;
                }

                var settings = WritingToolSettings.Load();
                using (var dialog = new SymbolLibraryDialog(settings.RecentSymbols))
                {
                    if (dialog.ShowDialog(new WordWindow((IntPtr)Application.ActiveWindow.Hwnd)) != DialogResult.OK)
                        return;

                    if (target.End == document.Content.End && target.End > target.Start)
                        target.End--;
                    target.Text = dialog.Symbol;
                    target.Collapse(Interop.WdCollapseDirection.wdCollapseEnd);
                    target.Select();
                    counter?.RefreshScope();
                    settings.RecordSymbol(dialog.Symbol);
                }
            }
            catch (ExternalException)
            {
                ShowMessage("Word не смог вставить символ. Проверьте выделение и повторите попытку.");
            }
        }

        private void ShowTypography() => EditReview(false);

        private void ShowWordFilter() => EditReview(true);

        private void EditReview(bool filterWords)
        {
            try
            {
                var document = GetEditableDocument();
                if (document == null)
                    return;

                var range = WordReviewArea.Resolve(document, out var configured);
                var scope = "Область обзора";
                if (range == null)
                {
                    if (configured)
                    {
                        ShowMessage("Область обзора недоступна. Задайте её заново.");
                        return;
                    }

                    var selection = Application.Selection;
                    if (!IsTextSelection(selection))
                    {
                        ShowMessage("Выделите один непрерывный фрагмент основного текста.");
                        return;
                    }
                    if (selection.Type == Interop.WdSelectionType.wdSelectionNormal)
                    {
                        range = selection.Range.Duplicate;
                        scope = "Выделение";
                    }
                    else
                    {
                        range = document.Content;
                        scope = "Весь документ";
                    }
                }

                if (range.StoryType != Interop.WdStoryType.wdMainTextStory)
                {
                    ShowMessage("Выберите фрагмент основного текста документа.");
                    return;
                }

                var settings = WritingToolSettings.Load();
                var segments = WordTextEdits.ReadText(document, range);
                var title = filterWords ? "вордфильтр" : "типографика";
                using (var dialog = filterWords
                    ? (TextEditsDialog)new WordFilterDialog(scope, segments, settings.FilterMode)
                    : new TypographyDialog(scope, segments, settings.Typography))
                {
                    var result = dialog.ShowDialog(new WordWindow((IntPtr)Application.ActiveWindow.Hwnd));
                    if (dialog is TypographyDialog typography)
                        settings.RecordTypography(typography.Options);
                    else if (dialog is WordFilterDialog filter && result == DialogResult.OK)
                        settings.RecordFilterMode(filter.Mode);
                    if (result != DialogResult.OK)
                        return;

                    if (!WordTextEdits.Apply(document, range, dialog.Edits, "Steam: " + title))
                    {
                        ShowMessage("Текст изменился. Запустите проверку ещё раз, чтобы пересчитать замены.");
                        return;
                    }
                    counter?.RefreshScope();
                }
            }
            catch (ExternalException)
            {
                ShowMessage("Word не смог обработать текст. Проверьте выделение и повторите попытку.");
            }
        }

        private Interop.Document GetEditableDocument()
        {
            if (Application.Documents.Count == 0)
            {
                ShowMessage("Откройте документ Word.");
                return null;
            }
            var document = Application.ActiveDocument;
            if (document.ReadOnly || document.ProtectionType != Interop.WdProtectionType.wdNoProtection)
            {
                ShowMessage("Откройте документ для редактирования.");
                return null;
            }
            return document;
        }

        private static bool IsTextSelection(Interop.Selection selection) =>
            selection.Type == Interop.WdSelectionType.wdSelectionIP || selection.Type == Interop.WdSelectionType.wdSelectionNormal;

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
