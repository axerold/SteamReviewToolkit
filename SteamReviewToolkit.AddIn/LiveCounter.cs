using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Tools;
using SteamReviewToolkit.Core;
using Office = Microsoft.Office.Core;
using Interop = Microsoft.Office.Interop.Word;

namespace SteamReviewToolkit.AddIn
{
    internal sealed class LiveCounter : IDisposable
    {
        private readonly Interop.Application application;
        private readonly CustomTaskPaneCollection panes;
        private readonly Func<(string Scope, string ScopeKey, IEnumerable<ReviewParagraph> Paragraphs)> getExportContent;
        private readonly Action<ReviewSection> goToSection;
        private readonly Action showHistory;
        private readonly Dictionary<int, CustomTaskPane> byWindow = new Dictionary<int, CustomTaskPane>();
        private readonly Dictionary<int, List<ReviewParagraph>> previewSnapshots = new Dictionary<int, List<ReviewParagraph>>();
        private readonly Timer timer = new Timer { Interval = 75 };
        private readonly List<ReviewParagraph> snapshot = new List<ReviewParagraph>();
        private IEnumerator<ReviewParagraph> paragraphs;
        private IEnumerator<TextRun> runs;
        private List<TextRun> paragraphRuns;
        private DateTime nextRefresh;
        private int idleRefreshSeconds = 1;
        private bool windowsChanged = true;

        public LiveCounter(Interop.Application application, CustomTaskPaneCollection panes,
            Func<(string Scope, string ScopeKey, IEnumerable<ReviewParagraph> Paragraphs)> getExportContent,
            Action<ReviewSection> goToSection, Action showHistory)
        {
            this.application = application;
            this.panes = panes;
            this.getExportContent = getExportContent;
            this.goToSection = goToSection;
            this.showHistory = showHistory;
            application.WindowSelectionChange += OnSelectionChange;
            application.DocumentChange += OnDocumentChange;
            application.WindowActivate += OnWindowActivate;
            timer.Tick += OnTick;
            timer.Start();
        }

        public void Show()
        {
            var pane = GetActivePane();
            if (pane != null)
                pane.Visible = true;

            nextRefresh = DateTime.UtcNow;
        }

        public void RequestRefresh()
        {
            idleRefreshSeconds = 1;
            ResetSnapshot();
            nextRefresh = DateTime.UtcNow.AddMilliseconds(400);
        }

        public void RefreshScope()
        {
            idleRefreshSeconds = 1;
            previewSnapshots.Clear();
            ResetSnapshot();
            nextRefresh = DateTime.UtcNow;
        }

        private void OnSelectionChange(Interop.Selection selection) => RequestRefresh();

        private void OnWindowActivate(Interop.Document document, Interop.Window window)
        {
            OnDocumentChange();
            try
            {
                GetPane(window);
            }
            catch (ExternalException)
            {
                // A window can activate before Word is ready to host its task pane.
            }
        }

        private void OnDocumentChange()
        {
            idleRefreshSeconds = 1;
            ResetSnapshot();
            windowsChanged = true;
            nextRefresh = DateTime.UtcNow;
        }

        private void OnTick(object sender, EventArgs args)
        {
            var now = DateTime.UtcNow;
            if (now < nextRefresh)
                return;

            try
            {
                if (windowsChanged)
                {
                    windowsChanged = false;
                    RemoveClosedPanes();
                }

                var pane = GetActivePane();
                if (pane == null || !pane.Visible)
                {
                    ResetSnapshot();
                    nextRefresh = now.AddSeconds(1);
                    return;
                }

                var view = (CounterPane)pane.Control;
                if (paragraphs == null)
                {
                    var (scope, _, content) = getExportContent();
                    view.SetScope(scope);
                    paragraphs = content?.GetEnumerator();
                    if (paragraphs == null)
                    {
                        view.SetCount(null);
                        view.SetSections(Array.Empty<ReviewSection>());
                        var hwnd = application.ActiveWindow.Hwnd;
                        previewSnapshots.Remove(hwnd);
                        RenderPreview(hwnd, view);
                        nextRefresh = now.AddSeconds(1);
                        return;
                    }
                }

                ReadBatch(view);
            }
            catch (ExternalException)
            {
                // Word may be in a modal operation or changing the active window.
                ResetSnapshot();
                nextRefresh = now.AddSeconds(1);
            }
        }

        private void ReadBatch(CounterPane view)
        {
            var budget = Stopwatch.StartNew();
            do
            {
                if (runs == null)
                {
                    if (!paragraphs.MoveNext())
                    {
                        var hwnd = application.ActiveWindow.Hwnd;
                        if (!previewSnapshots.TryGetValue(hwnd, out var previous) || !SameReview(previous, snapshot))
                        {
                            var completed = new List<ReviewParagraph>(snapshot);
                            var analysis = ReviewAnalysis.Create(completed);
                            view.SetCount(new BbCodeCount(analysis.BbCode));
                            view.SetSections(analysis.Sections);
                            previewSnapshots[hwnd] = completed;
                            RenderPreview(hwnd, view);
                            idleRefreshSeconds = 1;
                        }
                        else
                            idleRefreshSeconds = Math.Min(3, idleRefreshSeconds + 1);
                        ResetSnapshot();
                        // Formatting can change without a Word document or selection event.
                        nextRefresh = DateTime.UtcNow.AddSeconds(idleRefreshSeconds);
                        return;
                    }

                    runs = paragraphs.Current.Runs.GetEnumerator();
                    paragraphRuns = new List<TextRun>();
                }

                if (runs.MoveNext())
                    paragraphRuns.Add(runs.Current);
                else
                {
                    var paragraph = paragraphs.Current;
                    snapshot.Add(new ReviewParagraph(paragraphRuns, paragraph.Kind, paragraph.ListLevel,
                        paragraph.StartsList, paragraph.SourceStart));
                    runs.Dispose();
                    runs = null;
                }
            } while (budget.ElapsedMilliseconds < 10);
        }

        public void ReportCopy(string scope, BbCodeCount count)
        {
            var pane = GetActivePane();
            if (pane?.Visible == true)
                ((CounterPane)pane.Control).ReportCopy(scope, count);
        }

        private static bool SameReview(List<ReviewParagraph> first, List<ReviewParagraph> second)
        {
            if (first.Count != second.Count)
                return false;

            for (var index = 0; index < first.Count; index++)
            {
                var left = first[index];
                var right = second[index];
                if (left.Kind != right.Kind || left.ListLevel != right.ListLevel ||
                    left.StartsList != right.StartsList || left.SourceStart != right.SourceStart)
                    return false;

                var oldRuns = (List<TextRun>)left.Runs;
                var newRuns = (List<TextRun>)right.Runs;
                if (oldRuns.Count != newRuns.Count)
                    return false;
                for (var run = 0; run < oldRuns.Count; run++)
                {
                    var oldRun = oldRuns[run];
                    var newRun = newRuns[run];
                    if (oldRun.Text != newRun.Text || oldRun.Style != newRun.Style || oldRun.Link != newRun.Link)
                        return false;
                }
            }
            return true;
        }

        private void ResetSnapshot()
        {
            runs?.Dispose();
            runs = null;
            paragraphs?.Dispose();
            paragraphs = null;
            snapshot.Clear();
        }

        private CustomTaskPane GetActivePane()
        {
            if (application.Documents.Count == 0 || application.Windows.Count == 0)
                return null;

            return GetPane(application.ActiveWindow);
        }

        private CustomTaskPane GetPane(Interop.Window window)
        {
            if (!byWindow.TryGetValue(window.Hwnd, out var pane))
            {
                pane = panes.Add(new CounterPane(goToSection, showHistory), "Steam Review Toolkit", window);
                pane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                pane.Width = 420;
                pane.Visible = true;
                ((CounterPane)pane.Control).PreviewOptionsChanged += (_, __) => RenderPreview(window.Hwnd, (CounterPane)pane.Control);
                byWindow.Add(window.Hwnd, pane);
            }

            return pane;
        }

        private void RemoveClosedPanes()
        {
            var open = new HashSet<int>();
            foreach (Interop.Window window in application.Windows)
                open.Add(window.Hwnd);

            foreach (var handle in new List<int>(byWindow.Keys))
            {
                if (open.Contains(handle))
                    continue;

                panes.Remove(byWindow[handle]);
                byWindow.Remove(handle);
                previewSnapshots.Remove(handle);
            }
        }

        private void RenderPreview(int hwnd, CounterPane view)
        {
            if (!view.PreviewVisible)
                return;

            IEnumerable<ReviewParagraph> data = previewSnapshots.TryGetValue(hwnd, out var cached)
                ? (IEnumerable<ReviewParagraph>)cached : Array.Empty<ReviewParagraph>();
            view.SetPreviewHtml(HtmlPreviewWriter.WriteDocument(data, view.SelectedPreviewStyle));
        }

        public void Dispose()
        {
            timer.Dispose();
            ResetSnapshot();
            application.WindowSelectionChange -= OnSelectionChange;
            application.DocumentChange -= OnDocumentChange;
            application.WindowActivate -= OnWindowActivate;
        }
    }
}
