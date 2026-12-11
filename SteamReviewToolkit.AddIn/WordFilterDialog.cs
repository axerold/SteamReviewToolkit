using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using SteamReviewToolkit.Core;

namespace SteamReviewToolkit.AddIn
{
    internal sealed class WordFilterDialog : TextEditsDialog
    {
        private readonly RadioButton stars = new RadioButton { Text = "Звёздочка (*)", AutoSize = true };
        private readonly RadioButton latin = new RadioButton { Text = "Латинская буква", AutoSize = true };

        public WordFilterDialog(string scope, IReadOnlyList<(int Start, string Text)> segments, WordFilterMode savedMode)
            : base("Вордфильтр Steam", scope, "Проверка по локальному русскому словарю")
        {
            Rules.Controls.Add(new Label { Text = "Заменить одну букву", AutoSize = true, Margin = new Padding(0, 5, 8, 0) });
            Rules.Controls.Add(stars);
            Rules.Controls.Add(latin);
            latin.Checked = savedMode == WordFilterMode.Latin;
            stars.Checked = !latin.Checked;

            void UpdateSuggestions()
            {
                var selectedMode = Mode;
                var suggestions = segments.SelectMany(segment => WordFilter.Suggest(segment.Text, selectedMode, segment.Start));
                Func<TextSuggestion, string> formatAfter = null;
                if (selectedMode == WordFilterMode.Latin)
                    formatAfter = WithLatinLetter;
                ShowSuggestions(suggestions, formatAfter);
            }

            latin.CheckedChanged += (_, __) => UpdateSuggestions();
            UpdateSuggestions();
        }

        public WordFilterMode Mode => latin.Checked ? WordFilterMode.Latin : WordFilterMode.Stars;

        private static string WithLatinLetter(TextSuggestion suggestion) =>
            $"{suggestion.After} ({suggestion.Edits[0].After} лат.)";
    }
}
