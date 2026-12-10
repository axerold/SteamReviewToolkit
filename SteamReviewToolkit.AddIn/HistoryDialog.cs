using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Windows.Forms;
using SteamReviewToolkit.Core;

namespace SteamReviewToolkit.AddIn
{
    internal sealed class HistoryDialog : Form
    {
        private readonly ReviewHistoryStore store;
        private readonly string scope;
        private readonly string scopeKey;
        private readonly ReviewAnalysis current;
        private readonly List<ReviewSnapshot> snapshots;
        private readonly ListView history = new ListView
        {
            Dock = DockStyle.Fill, View = View.Details, FullRowSelect = true, MultiSelect = false,
            HideSelection = false, AccessibleName = "Сохранённые снимки, выберите исходную версию"
        };
        private readonly TextBox note = new TextBox { Width = 285, MaxLength = 240, AccessibleName = "Заметка к снимку" };
        private readonly Label status = new Label { Dock = DockStyle.Fill, AutoSize = true, Padding = new Padding(0, 4, 0, 4) };
        private readonly Label comparison = new Label { Dock = DockStyle.Fill, AutoSize = true, Padding = new Padding(0, 4, 0, 4) };
        private readonly VolumeChart chart = new VolumeChart { Dock = DockStyle.Fill, AccessibleName = "График объёма и лимит 8 000" };
        private readonly TreeView savedSections = new TreeView { Dock = DockStyle.Fill, ShowNodeToolTips = true };
        private readonly TextBox savedCode = CodeBox("BBCode выбранного снимка");
        private readonly TextBox currentCode = CodeBox("Текущий BBCode");
        private ReviewSnapshot baseline;

        public HistoryDialog(ReviewHistoryStore store, string scope, string scopeKey, ReviewAnalysis current)
        {
            this.store = store;
            this.scope = scope;
            this.scopeKey = scopeKey;
            this.current = current;
            snapshots = store.Load(out var skipped);

            Text = "История обзора";
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimizeBox = false;
            KeyPreview = true;
            KeyDown += (_, args) =>
            {
                if (args.KeyCode == Keys.Escape)
                    Close();
            };
            ClientSize = new Size(920, 665);
            MinimumSize = new Size(640, 520);

            var save = new Button
            {
                AutoSize = true, Text = "Сохранить снимок", Enabled = !string.IsNullOrWhiteSpace(current?.BbCode)
            };
            note.Enabled = save.Enabled;
            save.Click += (_, __) => SaveSnapshot();
            var toolbar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
            toolbar.Controls.Add(new Label { Text = "Заметка (необязательно)", AutoSize = true, Margin = new Padding(0, 8, 4, 0) });
            toolbar.Controls.Add(note);
            toolbar.Controls.Add(save);

            history.Columns.Add("Дата и время", 135);
            history.Columns.Add("Источник", 190);
            history.Columns.Add("Символы", 80);
            history.Columns.Add("К предыдущему", 110);
            history.Columns.Add("Заметка", 250);
            history.SelectedIndexChanged += (_, __) =>
            {
                if (history.SelectedItems.Count > 0)
                {
                    baseline = (ReviewSnapshot)history.SelectedItems[0].Tag;
                    UpdateComparison();
                }
            };

            var sectionsPage = new TabPage("Разделы снимка");
            sectionsPage.Controls.Add(savedSections);
            var codePage = new TabPage("Сравнение BBCode");
            codePage.Controls.Add(CreateCodeComparison());
            var tabs = new TabControl { Dock = DockStyle.Fill };
            tabs.TabPages.Add(sectionsPage);
            tabs.TabPages.Add(codePage);

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 1, RowCount = 6 };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 140));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 40));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 60));
            layout.Controls.Add(toolbar, 0, 0);
            layout.Controls.Add(status, 0, 1);
            layout.Controls.Add(chart, 0, 2);
            layout.Controls.Add(history, 0, 3);
            layout.Controls.Add(comparison, 0, 4);
            layout.Controls.Add(tabs, 0, 5);
            Controls.Add(layout);

            currentCode.Text = ForDisplay(current?.BbCode);
            status.Text = skipped == 0 ? "" : $"Не удалось прочитать снимков: {skipped}.";
            baseline = snapshots.FirstOrDefault();
            foreach (var snapshot in snapshots)
                AddRow(snapshot);
            if (history.Items.Count > 0)
                history.Items[0].Selected = true;
            UpdateComparison();
        }

        private void SaveSnapshot()
        {
            var snapshot = new ReviewSnapshot
            {
                CreatedUtc = DateTime.UtcNow,
                Note = note.Text.Trim(),
                Scope = scope,
                ScopeKey = scopeKey,
                BbCode = current.BbCode,
                Sections = current.Sections.Select(section => new SnapshotSection
                {
                    Title = section.Title, Level = section.Level, ParentIndex = section.ParentIndex,
                    OwnLength = section.OwnLength, TotalLength = section.TotalLength
                }).ToArray()
            };

            try
            {
                store.Save(snapshot);
                AddRow(snapshot);
                snapshots.Add(snapshot);
                if (baseline == null)
                {
                    baseline = snapshot;
                    history.Items[0].Selected = true;
                }
                history.Items[history.Items.Count - 1].EnsureVisible();
                note.Clear();
                status.Text = "Снимок сохранён на этом компьютере.";
                UpdateComparison();
            }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException || error is SerializationException)
            {
                status.Text = "Не удалось сохранить снимок. Проверьте доступ к папке приложения.";
            }
        }

        private void AddRow(ReviewSnapshot snapshot)
        {
            var previous = history.Items.Count == 0 ? null : (ReviewSnapshot)history.Items[history.Items.Count - 1].Tag;
            var label = previous != null && previous.ScopeKey != snapshot.ScopeKey ? $"{snapshot.Scope} (смена области)" : snapshot.Scope;
            var row = new ListViewItem(snapshot.CreatedUtc.ToLocalTime().ToString("G")) { Tag = snapshot };
            row.SubItems.Add(label);
            row.SubItems.Add(SectionTree.Number(snapshot.Length));
            row.SubItems.Add(previous == null ? "—" : SectionTree.Delta(snapshot.Length - previous.Length));
            row.SubItems.Add(snapshot.Note);
            history.Items.Add(row);
        }

        private void UpdateComparison()
        {
            var currentLength = current?.BbCode.Length;
            var currentLabel = scope;
            if (currentLength.HasValue)
            {
                var remaining = BbCodeCount.Limit - currentLength.Value;
                var limit = remaining >= 0 ? $"запас {SectionTree.Number(remaining)}" :
                    $"выше лимита на {SectionTree.Number(-remaining)}";
                currentLabel = $"Сейчас {SectionTree.Number(currentLength.Value)} · {limit} · {scope}";
            }
            if (baseline == null)
                comparison.Text = snapshots.Count == 0 ? $"{currentLabel}. Сохраните первый снимок для сравнения." : currentLabel;
            else if (currentLength.HasValue)
            {
                var delta = SectionTree.Delta(currentLength.Value - baseline.Length);
                var scopeChanged = scopeKey == baseline.ScopeKey ? "" : " · изменилась область";
                comparison.Text = $"{currentLabel} · {delta} к выбранному снимку{scopeChanged}";
            }
            else
                comparison.Text = currentLabel;

            savedCode.Text = ForDisplay(baseline?.BbCode);
            savedSections.BeginUpdate();
            try
            {
                savedSections.Nodes.Clear();
                var nodes = new List<TreeNode>();
                foreach (var section in baseline?.Sections ?? Array.Empty<SnapshotSection>())
                {
                    var text = SectionTree.Format(section.Title, section.Level, section.OwnLength, section.TotalLength);
                    var node = new TreeNode(text) { ToolTipText = text };
                    if (section.ParentIndex >= 0 && section.ParentIndex < nodes.Count)
                        nodes[section.ParentIndex].Nodes.Add(node);
                    else
                        savedSections.Nodes.Add(node);
                    nodes.Add(node);
                }
                savedSections.ExpandAll();
            }
            finally
            {
                savedSections.EndUpdate();
            }
            chart.ShowVolumes(snapshots, currentLength, baseline);
        }

        private Control CreateCodeComparison()
        {
            var panels = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 2, ColumnCount = 2, Padding = new Padding(4) };
            panels.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            panels.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            panels.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            panels.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            panels.Controls.Add(new Label { AutoSize = true, Text = "Выбранный снимок" }, 0, 0);
            panels.Controls.Add(new Label { AutoSize = true, Text = "Текущий обзор" }, 1, 0);
            panels.Controls.Add(savedCode, 0, 1);
            panels.Controls.Add(currentCode, 1, 1);
            return panels;
        }

        private static TextBox CodeBox(string name) => new TextBox
        {
            Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
            AccessibleName = name
        };

        private static string ForDisplay(string code) => (code ?? "").Replace("\n", Environment.NewLine);
    }

    internal sealed class VolumeChart : Control
    {
        private int[] values = Array.Empty<int>();
        private int savedCount;
        private int selectedIndex = -1;

        public VolumeChart()
        {
            DoubleBuffered = true;
            ResizeRedraw = true;
            BackColor = SystemColors.Window;
        }

        public void ShowVolumes(List<ReviewSnapshot> snapshots, int? current, ReviewSnapshot baseline)
        {
            savedCount = snapshots.Count;
            selectedIndex = snapshots.IndexOf(baseline);
            values = snapshots.Select(snapshot => snapshot.Length).Concat(current.HasValue ? new[] { current.Value } : Array.Empty<int>()).ToArray();
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs args)
        {
            base.OnPaint(args);
            var plot = Rectangle.FromLTRB(75, 18, Width - 36, Height - 26);
            if (plot.Width <= 0 || plot.Height <= 0 || values.Length == 0)
                return;

            var graphics = args.Graphics;
            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            var min = values.Min();
            var max = values.Max();
            var padding = Math.Max(3, (max - min) / 10);
            var showLimit = BbCodeCount.Limit >= min - (double)padding * 2 &&
                BbCodeCount.Limit <= max + (double)padding * 2;
            if (showLimit)
            {
                min = Math.Min(BbCodeCount.Limit, min);
                max = Math.Max(BbCodeCount.Limit, max);
            }
            var low = Math.Max(0d, min - (double)padding);
            var high = max + (double)padding;
            Func<int, float> y = length => plot.Bottom - (float)((length - low) / (high - low)) * plot.Height;
            var points = values.Select((length, index) => new PointF(
                values.Length == 1 ? plot.Left + plot.Width / 2f : plot.Left + index * (float)plot.Width / (values.Length - 1),
                y(length))).ToArray();

            using (var limit = new Pen(Color.Firebrick) { DashStyle = DashStyle.Dash })
            using (var line = new Pen(Color.SteelBlue, 2))
            {
                if (showLimit)
                {
                    var limitY = y(BbCodeCount.Limit);
                    graphics.DrawLine(limit, plot.Left, limitY, plot.Right, limitY);
                    TextRenderer.DrawText(graphics, "8 000", Font, new Point(16, (int)limitY - Font.Height / 2), Color.Firebrick);
                }
                else
                {
                    var limitLabel = BbCodeCount.Limit > max ? "↑ Лимит 8 000 выше шкалы" : "↓ Лимит 8 000 ниже шкалы";
                    TextRenderer.DrawText(graphics, limitLabel, Font, new Point(plot.Left, 2), Color.Firebrick);
                }
                for (var index = 0; index < points.Length; index++)
                {
                    var point = points[index];
                    var isCurrent = index >= savedCount;
                    if (index > 0)
                    {
                        line.DashStyle = isCurrent ? DashStyle.Dash : DashStyle.Solid;
                        graphics.DrawLine(line, points[index - 1], point);
                    }
                    var radius = index == selectedIndex ? 6f : 4f;
                    if (isCurrent)
                    {
                        graphics.DrawEllipse(line, point.X - radius, point.Y - radius, radius * 2, radius * 2);
                        TextRenderer.DrawText(graphics, "Сейчас", Font, new Point(Math.Max(0, (int)point.X - 25), plot.Bottom + 6), ForeColor);
                    }
                    else
                        graphics.FillEllipse(Brushes.SteelBlue, point.X - radius, point.Y - radius, radius * 2, radius * 2);
                }
            }
        }
    }
}
