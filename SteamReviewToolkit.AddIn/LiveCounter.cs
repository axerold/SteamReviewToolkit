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
        private readonly Func<IEnumerable<ReviewParagraph>> getExportParagraphs;
        private readonly Dictionary<int, CustomTaskPane> byWindow = new Dictionary<int, CustomTaskPane>();
        private readonly Dictionary<int, List<ReviewParagraph>> previewSnapshots = new Dictionary<int, List<ReviewParagraph>>();
        private readonly Timer timer = new Timer { Interval = 75 };
        private readonly List<ReviewParagraph> snapshot = new List<ReviewParagraph>();
        private IEnumerator<ReviewParagraph> paragraphs;
        private IEnumerator<TextRun> runs;
        private List<TextRun> paragraphRuns;
        private DateTime nextRefresh;
        private bool windowsChanged = true;

        public LiveCounter(Interop.Application application, CustomTaskPaneCollection panes, Func<IEnumerable<ReviewParagraph>> getExportParagraphs)
        {
            this.application = application;
            this.panes = panes;
            this.getExportParagraphs = getExportParagraphs;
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
            ResetSnapshot();
            nextRefresh = DateTime.UtcNow.AddMilliseconds(400);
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
                    paragraphs = getExportParagraphs()?.GetEnumerator();
                    if (paragraphs == null)
                    {
                        view.SetCount(null);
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
                        var completed = new List<ReviewParagraph>(snapshot);
                        view.SetCount(new BbCodeCount(BbCodeWriter.WriteDocument(completed)));
                        var hwnd = application.ActiveWindow.Hwnd;
                        previewSnapshots[hwnd] = completed;
                        RenderPreview(hwnd, view);
                        ResetSnapshot();
                        // Formatting can change without a Word document or selection event.
                        nextRefresh = DateTime.UtcNow.AddSeconds(1);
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
                    snapshot.Add(new ReviewParagraph(paragraphRuns, paragraph.Kind, paragraph.ListLevel, paragraph.StartsList));
                    runs.Dispose();
                    runs = null;
                }
            } while (budget.ElapsedMilliseconds < 10);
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
                pane = panes.Add(new CounterPane(), "Steam Review Toolkit", window);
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
            if (!view.PreviewVisible || !previewSnapshots.TryGetValue(hwnd, out var data))
                return;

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
