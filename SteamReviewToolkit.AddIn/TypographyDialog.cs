using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using SteamReviewToolkit.Core;

namespace SteamReviewToolkit.AddIn
{
    internal sealed class TypographyDialog : TextEditsDialog
    {
        private readonly ComboBox dash = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 152, AccessibleName = "Тире в предложениях" };
        private readonly CheckBox spaces = new CheckBox { Text = "Повторные пробелы", AutoSize = true };
        private readonly CheckBox punctuation = new CheckBox { Text = "Пробелы перед знаками", AutoSize = true };
        private readonly CheckBox quotes = new CheckBox { Text = "Кавычки «ёлочки»", AutoSize = true };

        public TypographyDialog(string scope, IReadOnlyList<(int Start, string Text)> segments, TypographyOptions options)
            : base("Типографика Steam", scope, "Пробел обозначен точкой ·")
        {
            dash.Items.AddRange(new object[] { "Оставить как есть", "Длинное —", "Среднее –" });
            dash.SelectedIndex = options.Dash == TypographyDash.Keep ? 0 : options.Dash == TypographyDash.En ? 2 : 1;
            spaces.Checked = options.RepeatedSpaces;
            punctuation.Checked = options.PunctuationSpacing;
            quotes.Checked = options.Quotes;

            Rules.Controls.Add(new Label { Text = "Тире", AutoSize = true, Margin = new Padding(0, 8, 3, 0) });
            Rules.Controls.Add(dash);
            Rules.Controls.Add(spaces);
            Rules.Controls.Add(punctuation);
            Rules.Controls.Add(quotes);

            void UpdateSuggestions()
            {
                var rules = Options;
                ShowSuggestions(segments.SelectMany(segment => Typography.Suggest(segment.Text, rules, segment.Start)));
            }

            dash.SelectedIndexChanged += (_, __) => UpdateSuggestions();
            spaces.CheckedChanged += (_, __) => UpdateSuggestions();
            punctuation.CheckedChanged += (_, __) => UpdateSuggestions();
            quotes.CheckedChanged += (_, __) => UpdateSuggestions();
            UpdateSuggestions();
        }

        public TypographyOptions Options => new TypographyOptions((TypographyDash)dash.SelectedIndex, spaces.Checked,
            punctuation.Checked, quotes.Checked);
    }
}
