using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using SteamReviewToolkit.Core;

namespace SteamReviewToolkit.AddIn
{
    internal sealed class CounterPane : UserControl
    {
        private readonly Label value = new Label { AutoSize = true, Margin = new Padding(4, 8, 12, 4) };
        private readonly Label scope = new Label
        {
            AutoSize = true,
            ForeColor = SystemColors.ControlText,
            Margin = new Padding(12, 0, 4, 8)
        };
        private readonly CheckBox previewToggle = new CheckBox
        {
            AutoSize = true,
            Text = "Предпросмотр",
            ForeColor = SystemColors.ControlText,
            Margin = new Padding(4, 7, 8, 4)
        };
        private readonly ComboBox stylePicker = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 160, Margin = new Padding(0, 4, 4, 4) };
        private readonly SectionTree sections = new SectionTree { Dock = DockStyle.Top, Height = 160, Visible = false };
        private WebView2 browser;
        private readonly Panel previewHost = new Panel { Dock = DockStyle.Fill };
        private readonly Panel unavailable = new Panel { Dock = DockStyle.Fill, Visible = false };
        private readonly Label unavailableText = new Label { AutoSize = true, Padding = new Padding(12), Dock = DockStyle.Top };
        private readonly Label copyNote = new Label { AutoSize = true, Margin = new Padding(12, 0, 4, 6), Visible = false };
        private readonly Timer copyNoteTimer = new Timer { Interval = 3500 };
        private string pendingHtml;
        private bool initializationStarted;
        private bool browserReady;
        private bool initializationFailed;

        public event EventHandler PreviewOptionsChanged;

        public CounterPane(Action<ReviewSection> goToSection, Action showHistory)
        {
            AccessibleName = "Длина Steam BBCode и предпросмотр";
            BackColor = SystemColors.Control;
            value.Font = new Font(Font.FontFamily, 14F, FontStyle.Bold);
            stylePicker.Items.Add("Страница магазина");
            stylePicker.Items.Add("Полный обзор");
            stylePicker.SelectedIndex = 0;

            stylePicker.Enabled = false;

            var toolbar = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                WrapContents = true,
                Padding = new Padding(8, 4, 4, 4)
            };
            toolbar.Controls.Add(value);
            toolbar.Controls.Add(previewToggle);
            toolbar.Controls.Add(stylePicker);

            var sectionToggle = new CheckBox { Text = "Разделы", Appearance = Appearance.Button, AutoSize = true, ForeColor = SystemColors.ControlText };
            var history = new Button { Text = "История", AutoSize = true, ForeColor = SystemColors.ControlText };
            var tools = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, Padding = new Padding(8, 0, 0, 0) };
            tools.Controls.Add(sectionToggle);
            tools.Controls.Add(history);
            sectionToggle.CheckedChanged += (_, __) => sections.Visible = sectionToggle.Checked;
            history.Click += (_, __) => showHistory();
            sections.NodeMouseClick += (_, args) =>
            {
                var location = sections.HitTest(args.Location).Location;
                if (args.Button == MouseButtons.Left && (location & TreeViewHitTestLocations.Label) != 0 &&
                    args.Node.Tag is ReviewSection section)
                    goToSection(section);
            };
            sections.KeyDown += (_, args) =>
            {
                if (args.KeyCode == Keys.Enter && sections.SelectedNode?.Tag is ReviewSection section)
                {
                    args.SuppressKeyPress = true;
                    goToSection(section);
                }
            };

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 6, ColumnCount = 1 };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.Controls.Add(toolbar, 0, 0);
            layout.Controls.Add(scope, 0, 1);
            layout.Controls.Add(copyNote, 0, 2);
            layout.Controls.Add(tools, 0, 3);
            layout.Controls.Add(sections, 0, 4);
            layout.Controls.Add(previewHost, 0, 5);
            var retry = new Button { Text = "Повторить", AutoSize = true, Dock = DockStyle.Top };
            retry.Click += (_, __) =>
            {
                browser.Dispose();
                initializationStarted = false;
                initializationFailed = false;
                CreateBrowser();
                OnPreviewOptionsChanged(this, EventArgs.Empty);
            };
            unavailable.Controls.Add(retry);
            unavailable.Controls.Add(unavailableText);
            previewHost.Controls.Add(unavailable);
            CreateBrowser();
            Controls.Add(layout);

            previewToggle.CheckedChanged += OnPreviewOptionsChanged;
            stylePicker.SelectedIndexChanged += OnPreviewOptionsChanged;
            copyNoteTimer.Tick += (_, __) =>
            {
                copyNoteTimer.Stop();
                copyNote.Visible = false;
            };
            SizeChanged += (_, __) =>
            {
                unavailableText.MaximumSize = new Size(Math.Max(1, ClientSize.Width - 16), 0);
                copyNote.MaximumSize = unavailableText.MaximumSize;
                stylePicker.Width = Math.Min(160, Math.Max(40, ClientSize.Width - 24));
            };
            SetCount(null);
        }

        private void CreateBrowser()
        {
            browser = new WebView2 { Dock = DockStyle.Fill, Visible = false };
            browser.NavigationStarting += OnNavigationStarting;
            browser.HandleCreated += OnBrowserHandleCreated;
            previewHost.Controls.Add(browser);
        }

        public void ReportCopy(string sourceScope, BbCodeCount count)
        {
            copyNote.Text = $"BBCode скопирован · {sourceScope} · {count}";
            copyNote.Visible = true;
            copyNoteTimer.Stop();
            copyNoteTimer.Start();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                copyNoteTimer.Dispose();
            base.Dispose(disposing);
        }

        public bool PreviewVisible => previewToggle.Checked;

        public PreviewStyle SelectedPreviewStyle => stylePicker.SelectedIndex == 1 ? PreviewStyle.FullReview : PreviewStyle.StorePage;

        public void SetScope(string text) => scope.Text = text;

        public void SetSections(IReadOnlyList<ReviewSection> stats) => sections.UpdateSections(stats);

        public void SetCount(BbCodeCount? count)
        {
            var text = count?.ToString() ?? "— / 8 000";
            if (value.Text != text)
            {
                value.Text = text;
                value.ForeColor = !count.HasValue ? SystemColors.ControlText :
                    count.Value.ExceedsLimit ? Color.Firebrick : Color.DarkGreen;
                value.AccessibleName = !count.HasValue ? "BBCode недоступен" :
                    count.Value.ExceedsLimit ? text + ", лимит превышен" : text;
            }
        }

        public void SetPreviewHtml(string html)
        {
            if (html == pendingHtml)
                return;

            pendingHtml = html;
            if (browserReady)
                NavigatePreview();
        }

        private void OnPreviewOptionsChanged(object sender, EventArgs args)
        {
            browser.Visible = previewToggle.Checked && !initializationFailed;
            unavailable.Visible = previewToggle.Checked && initializationFailed;
            stylePicker.Enabled = previewToggle.Checked && !initializationFailed;
            if (previewToggle.Checked && browser.IsHandleCreated)
                InitializeBrowser();
            PreviewOptionsChanged?.Invoke(this, EventArgs.Empty);
        }

        private void OnBrowserHandleCreated(object sender, EventArgs args)
        {
            if (previewToggle.Checked)
                InitializeBrowser();
        }

        private async void InitializeBrowser()
        {
            if (initializationStarted || initializationFailed || IsDisposed)
                return;
            initializationStarted = true;
            try
            {
                // Word is installed in Program Files, where its process cannot create a default profile.
                browser.CreationProperties = new CoreWebView2CreationProperties
                {
                    UserDataFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "SteamReviewToolkit", "WebView2")
                };
                await browser.EnsureCoreWebView2Async();
                if (IsDisposed)
                    return;

                var activeBrowser = browser;
                var webView = activeBrowser.CoreWebView2;
                webView.Settings.AreDefaultContextMenusEnabled = false;
                webView.Settings.IsStatusBarEnabled = false;
                webView.Settings.IsScriptEnabled = false;
                webView.NewWindowRequested += (_, args) => args.Handled = true;
                webView.ProcessFailed += (_, args) =>
                {
                    if (IsDisposed || browser != activeBrowser)
                        return;

                    if (args.ProcessFailedKind == CoreWebView2ProcessFailedKind.BrowserProcessExited ||
                        args.ProcessFailedKind == CoreWebView2ProcessFailedKind.RenderProcessExited ||
                        args.ProcessFailedKind == CoreWebView2ProcessFailedKind.RenderProcessUnresponsive)
                        ShowPreviewFailure("Процесс предпросмотра остановился.");
                };
                browserReady = true;
                if (pendingHtml != null)
                    NavigatePreview();
            }
            catch (Exception error)
            {
                Trace.TraceWarning("Steam preview initialization failed: {0}", error);
                if (IsDisposed)
                    return;

                ShowPreviewFailure(error is WebView2RuntimeNotFoundException
                    ? "Установите Microsoft Edge WebView2 Runtime для предпросмотра."
                    : $"Не удалось запустить предпросмотр (0x{error.HResult:X8}).");
            }
        }

        private void NavigatePreview()
        {
            try
            {
                browser.CoreWebView2.NavigateToString(pendingHtml);
            }
            catch (ArgumentException)
            {
                ShowPreviewFailure("Предпросмотр слишком большой. Выберите меньшую область обзора.");
            }
            catch (Exception error) when (error is InvalidOperationException || error is COMException)
            {
                ShowPreviewFailure($"Не удалось обновить предпросмотр (0x{error.HResult:X8}).");
            }
        }

        private void ShowPreviewFailure(string message)
        {
            browserReady = false;
            initializationFailed = true;
            unavailableText.Text = message;
            browser.Visible = false;
            unavailable.Visible = previewToggle.Checked;
            stylePicker.Enabled = false;
        }

        private static void OnNavigationStarting(object sender, CoreWebView2NavigationStartingEventArgs args)
        {
            // NavigateToString requests a data URL before exposing about:blank as the page location.
            args.Cancel = !string.Equals(args.Uri, "about:blank", StringComparison.OrdinalIgnoreCase) &&
                !args.Uri.StartsWith("data:text/html", StringComparison.OrdinalIgnoreCase);
        }
    }
}
