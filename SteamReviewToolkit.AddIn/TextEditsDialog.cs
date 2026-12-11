using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using SteamReviewToolkit.Core;

namespace SteamReviewToolkit.AddIn
{
    internal class TextEditsDialog : Form
    {
        private readonly string scope;
        private readonly string selectionHint;
        private readonly DataGridView grid = new DataGridView
        {
            Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false, RowHeadersVisible = false, MultiSelect = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect, AccessibleName = "Предлагаемые замены"
        };
        private readonly Label status = new Label { AutoSize = true, Dock = DockStyle.Fill };
        private readonly Button apply = new Button { Text = "Применить выбранные", AutoSize = true };
        private bool updating;

        protected TextEditsDialog(string title, string scope, string selectionHint)
        {
            this.scope = scope;
            this.selectionHint = selectionHint;
            Text = title;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimizeBox = false;
            ClientSize = new Size(820, 535);
            MinimumSize = new Size(640, 380);

            grid.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Применить", Width = 84, SortMode = DataGridViewColumnSortMode.NotSortable });
            AddColumn("До", 23);
            AddColumn("После", 23);
            AddColumn("Контекст", 54);
            grid.CurrentCellDirtyStateChanged += (_, __) =>
            {
                if (grid.IsCurrentCellDirty)
                    grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            grid.CellValueChanged += (_, __) => UpdateStatus();
            var chooseAll = new Button { Text = "Выбрать все", AutoSize = true };
            var clearAll = new Button { Text = "Снять выбор", AutoSize = true };
            chooseAll.Click += (_, __) => SelectAll(true);
            clearAll.Click += (_, __) => SelectAll(false);
            var cancel = new Button { Text = "Отмена", AutoSize = true, DialogResult = DialogResult.Cancel };
            apply.Click += (_, __) =>
            {
                Edits = grid.Rows.Cast<DataGridViewRow>()
                    .Where(row => true.Equals(row.Cells[0].Value))
                    .SelectMany(row => ((TextSuggestion)row.Tag).Edits).ToArray();
                if (Edits.Count > 0)
                    DialogResult = DialogResult.OK;
            };

            var selection = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
            selection.Controls.Add(chooseAll);
            selection.Controls.Add(clearAll);
            var actions = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
            actions.Controls.Add(apply);
            actions.Controls.Add(cancel);

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 1, RowCount = 5 };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.Controls.Add(Rules, 0, 0);
            layout.Controls.Add(status, 0, 1);
            layout.Controls.Add(grid, 0, 2);
            layout.Controls.Add(selection, 0, 3);
            layout.Controls.Add(actions, 0, 4);
            Controls.Add(layout);

            CancelButton = cancel;
        }

        protected FlowLayoutPanel Rules { get; } = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
        public IReadOnlyList<TextEdit> Edits { get; private set; } = Array.Empty<TextEdit>();

        private void AddColumn(string header, float weight)
        {
            grid.Columns.Add(new DataGridViewTextBoxColumn
            {
                HeaderText = header, ReadOnly = true, AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
                FillWeight = weight, SortMode = DataGridViewColumnSortMode.NotSortable
            });
        }

        protected void ShowSuggestions(IEnumerable<TextSuggestion> suggestions, Func<TextSuggestion, string> formatAfter = null)
        {
            var excluded = new HashSet<(int Start, string Before)>(grid.Rows.Cast<DataGridViewRow>()
                .Where(row => false.Equals(row.Cells[0].Value))
                .Select(row => (TextSuggestion)row.Tag)
                .Select(item => (item.Start, item.Before)));
            updating = true;
            grid.SuspendLayout();
            try
            {
                grid.Rows.Clear();
                foreach (var item in suggestions)
                {
                    var index = grid.Rows.Add(!excluded.Contains((item.Start, item.Before)),
                        ShowSpace(item.Before), formatAfter == null ? ShowSpace(item.After) : formatAfter(item), item.Context);
                    grid.Rows[index].Tag = item;
                }
            }
            finally
            {
                updating = false;
                grid.ResumeLayout();
            }
            UpdateStatus();
        }

        private void SelectAll(bool selected)
        {
            updating = true;
            try
            {
                foreach (DataGridViewRow row in grid.Rows)
                    row.Cells[0].Value = selected;
            }
            finally
            {
                updating = false;
            }
            UpdateStatus();
        }

        private void UpdateStatus()
        {
            if (updating)
                return;
            var selected = grid.Rows.Cast<DataGridViewRow>().Count(row => true.Equals(row.Cells[0].Value));
            apply.Enabled = selected > 0;
            status.Text = grid.Rows.Count == 0
                ? $"{scope} · Подходящих замен нет · {selectionHint}"
                : $"{scope} · Выбрано {selected} из {grid.Rows.Count} · {selectionHint}";
        }

        private static string ShowSpace(string value) => value.Length == 0 ? "(удалить)" : value.Replace(' ', '·');
    }
}
