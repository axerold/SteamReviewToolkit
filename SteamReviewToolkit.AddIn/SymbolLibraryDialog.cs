using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace SteamReviewToolkit.AddIn
{
    internal sealed class SymbolLibraryDialog : Form
    {
        private const int Emoji = 2;
        private const int Signs = 3;
        private const int Kaomoji = 4;

        private static readonly (string Text, string Name, string Keywords, int Category)[] Symbols =
        {
            ("🎮", "Геймпад", "игра controller gamepad", Emoji),
            ("👍", "Большой палец вверх", "лайк плюс like thumbs up", Emoji),
            ("👎", "Большой палец вниз", "дизлайк минус dislike thumbs down", Emoji),
            ("😀", "Улыбка", "смайлик лицо smile happy", Emoji),
            ("😂", "Смех", "слёзы радость laugh tears", Emoji),
            ("😢", "Грусть", "слеза печаль sad cry", Emoji),
            ("🤔", "Задумчивость", "хм вопрос думаю think", Emoji),
            ("🔥", "Огонь", "пламя fire", Emoji),
            ("❤️", "Сердце", "любовь heart love", Emoji),
            ("⭐", "Звезда", "оценка star rating", Emoji),
            ("🏆", "Кубок", "награда победа trophy", Emoji),
            ("🎵", "Нота", "музыка music audio", Emoji),
            ("⚙️", "Шестерёнка", "настройки техника gear settings", Emoji),
            ("✅", "Галочка", "да плюс верно check tick", Emoji),
            ("❌", "Крестик", "нет минус cross wrong", Emoji),
            ("⚠️", "Предупреждение", "внимание warning", Emoji),
            ("©", "Копирайт", "авторское право copyright", Signs),
            ("™", "Товарный знак", "трейдмарк trademark", Signs),
            ("®", "Зарегистрированный знак", "товарный знак registered trademark", Signs),
            ("—", "Длинное тире", "emdash em dash", Signs),
            ("–", "Короткое тире", "endash en dash", Signs),
            ("−", "Математический минус", "minus", Signs),
            ("…", "Многоточие", "ellipsis", Signs),
            ("«»", "Кавычки ёлочки", "цитата кавычка quotes", Signs),
            ("•", "Маркер списка", "пункт точка bullet", Signs),
            ("→", "Стрелка вправо", "arrow переход", Signs),
            ("←", "Стрелка влево", "arrow назад", Signs),
            ("×", "Знак умножения", "разрешение экран multiply times", Signs),
            ("±", "Плюс-минус", "plus minus", Signs),
            ("°", "Градус", "температура degree", Signs),
            ("№", "Номер", "number", Signs),
            ("ツ", "Катакана цу", "японский улыбка katakana tsu", Kaomoji),
            ("シ", "Катакана си", "японский катакана katakana shi", Kaomoji),
            ("¯\\_(ツ)_/¯", "Пожатие плечами", "не знаю катакана shrug", Kaomoji),
            ("ヽ(・∀・)ﾉ", "Радость", "привет японский веселье cheer", Kaomoji),
            ("(⌐■_■)", "В тёмных очках", "круто cool sunglasses", Kaomoji),
            ("(╯°□°）╯︵ ┻━┻", "Переворот стола", "злость table flip", Kaomoji),
            ("(つ≧▽≦)つ", "Объятия", "обнять hug", Kaomoji),
            ("(・_・;)", "Замешательство", "неловко confused", Kaomoji),
            ("m(_ _)m", "Поклон", "извинение поклон sorry bow", Kaomoji)
        };

        private readonly TextBox search = new TextBox { Dock = DockStyle.Top, AccessibleName = "Поиск символов" };
        private readonly FlowLayoutPanel gallery = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill, AutoScroll = true, WrapContents = false, FlowDirection = FlowDirection.TopDown
        };
        private readonly ToolTip tooltips = new ToolTip();
        private readonly Font symbolFont = new Font("Segoe UI Emoji", 15);
        private readonly Font faceFont = new Font("Segoe UI", 10);
        private Font sectionFont;
        private readonly IReadOnlyList<string> recent;
        private Button firstResult;

        public SymbolLibraryDialog(IReadOnlyList<string> recent)
        {
            this.recent = recent;
            Text = "Символы Steam";
            Font = new Font("Segoe UI", 10);
            sectionFont = new Font(Font, FontStyle.Bold);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MaximizeBox = false;
            MinimizeBox = false;
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(390, 540);
            Padding = new Padding(12);
            KeyPreview = true;

            var searchLabel = new Label { Text = "Поиск по каталогу", AutoSize = false, Height = 23, Dock = DockStyle.Top };
            Controls.Add(gallery);
            Controls.Add(search);
            Controls.Add(searchLabel);
            search.TextChanged += (_, __) => RefreshGallery();
            search.KeyDown += (_, args) =>
            {
                if (args.KeyCode == Keys.Enter && firstResult != null)
                {
                    args.SuppressKeyPress = true;
                    firstResult.PerformClick();
                }
            };
            KeyDown += (_, args) =>
            {
                if (args.KeyCode == Keys.Escape)
                    Close();
            };
            Shown += (_, __) => search.Focus();
            RefreshGallery();
        }

        public string Symbol { get; private set; }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                tooltips.Dispose();
                symbolFont.Dispose();
                faceFont.Dispose();
                sectionFont?.Dispose();
            }
            base.Dispose(disposing);
        }

        private void RefreshGallery()
        {
            var terms = search.Text.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
            gallery.SuspendLayout();
            try
            {
                tooltips.RemoveAll();
                foreach (var control in gallery.Controls.Cast<Control>().ToArray())
                    control.Dispose();
                firstResult = null;

                if (terms.Length == 0)
                {
                    var recentItems = recent.Select(value => Symbols.FirstOrDefault(item => item.Text == value))
                        .Where(item => item.Text != null).ToArray();
                    var columns = recentItems.Any(item => item.Category == Kaomoji) ? 3 : 6;
                    AddSection("Недавние", recentItems, columns, "Здесь появятся вставленные символы.");
                }
                var matches = Symbols.Where(item =>
                    terms.All(term => (item.Text + " " + item.Name + " " + item.Keywords)
                        .IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0));
                AddSection("Эмодзи", matches.Where(item => item.Category == Emoji), 6);
                AddSection("Технические знаки", matches.Where(item => item.Category == Signs), 6);
                AddSection("Каомодзи", matches.Where(item => item.Category == Kaomoji), 3);
                if (firstResult == null && terms.Length != 0)
                    gallery.Controls.Add(new Label { Text = "Символы не найдены", AutoSize = true });
                gallery.AutoScrollPosition = Point.Empty;
            }
            finally
            {
                gallery.ResumeLayout();
            }
        }

        private void AddSection(string title, IEnumerable<(string Text, string Name, string Keywords, int Category)> items,
            int columns, string emptyMessage = null)
        {
            var section = items.ToArray();
            if (section.Length == 0 && emptyMessage == null)
                return;

            gallery.Controls.Add(new Label
            {
                Text = title, AutoSize = true, Margin = new Padding(3, 9, 0, 2),
                Font = sectionFont
            });
            if (section.Length == 0)
            {
                gallery.Controls.Add(new Label { Text = emptyMessage, AutoSize = true });
                return;
            }

            var width = ClientSize.Width - Padding.Horizontal - SystemInformation.VerticalScrollBarWidth - 12;
            var rowCount = (section.Length + columns - 1) / columns;
            var row = new TableLayoutPanel { ColumnCount = columns, RowCount = rowCount, Width = width, Height = rowCount * 36 };
            for (var column = 0; column < columns; column++)
                row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f / columns));
            for (var index = 0; index < rowCount; index++)
                row.RowStyles.Add(new RowStyle(SizeType.Percent, 100f / rowCount));
            foreach (var item in section)
            {
                var button = new Button
                {
                    Text = item.Text, AccessibleName = item.Name, Dock = DockStyle.Fill,
                    Margin = new Padding(2), FlatStyle = FlatStyle.Flat, UseMnemonic = false,
                    Font = item.Category == Kaomoji ? faceFont : symbolFont,
                    UseCompatibleTextRendering = true
                };
                button.FlatAppearance.BorderColor = SystemColors.ControlDark;
                button.Click += (_, __) =>
                {
                    Symbol = item.Text;
                    DialogResult = DialogResult.OK;
                };
                tooltips.SetToolTip(button, item.Name);
                row.Controls.Add(button);
                if (firstResult == null)
                    firstResult = button;
            }
            gallery.Controls.Add(row);
        }
    }
}
