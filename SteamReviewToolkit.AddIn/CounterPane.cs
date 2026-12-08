using System.Drawing;
using System.Windows.Forms;
using SteamReviewToolkit.Core;

namespace SteamReviewToolkit.AddIn
{
    internal sealed class CounterPane : UserControl
    {
        private readonly Label value = new Label { AutoSize = true, Location = new Point(12, 12) };

        public CounterPane()
        {
            AccessibleName = "Длина Steam BBCode";
            value.Font = new Font(Font.FontFamily, 14F, FontStyle.Bold);
            Controls.Add(value);
            SetCount(null);
        }

        public void SetCount(BbCodeCount? count)
        {
            var text = count?.ToString() ?? "— / 8 000";
            if (value.Text == text)
                return;

            value.Text = text;
            value.ForeColor = !count.HasValue ? SystemColors.ControlText :
                count.Value.ExceedsLimit ? Color.Firebrick : Color.DarkGreen;
            value.AccessibleName = !count.HasValue ? "BBCode недоступен" :
                count.Value.ExceedsLimit ? text + ", лимит превышен" : text;
        }
    }
}
