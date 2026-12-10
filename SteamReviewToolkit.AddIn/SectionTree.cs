using System.Collections.Generic;
using System.Globalization;
using System.Windows.Forms;
using SteamReviewToolkit.Core;

namespace SteamReviewToolkit.AddIn
{
    internal sealed class SectionTree : TreeView
    {
        private readonly List<TreeNode> rows = new List<TreeNode>();
        private IReadOnlyList<ReviewSection> sections;

        public SectionTree()
        {
            AccessibleName = "Объём по разделам";
            HideSelection = false;
            ShowNodeToolTips = true;
        }

        public void UpdateSections(IReadOnlyList<ReviewSection> values)
        {
            var sameStructure = sections != null && sections.Count == values.Count;
            var sameCounts = sameStructure;
            for (var index = 0; sameStructure && index < values.Count; index++)
            {
                var previous = sections[index];
                var section = values[index];
                sameStructure = previous.Title == section.Title && previous.Level == section.Level &&
                    previous.ParentIndex == section.ParentIndex && previous.ParagraphIndex == section.ParagraphIndex;
                sameCounts &= previous.OwnLength == section.OwnLength && previous.TotalLength == section.TotalLength;
            }
            if (sameStructure && sameCounts)
                return;

            sections = values;
            BeginUpdate();
            try
            {
                if (sameStructure)
                {
                    for (var index = 0; index < values.Count; index++)
                        SetText(rows[index], values[index]);
                }
                else
                {
                    Nodes.Clear();
                    rows.Clear();
                    for (var index = 0; index < values.Count; index++)
                    {
                        var section = values[index];
                        var node = new TreeNode();
                        SetText(node, section);
                        if (section.ParentIndex < 0)
                            Nodes.Add(node);
                        else
                            rows[section.ParentIndex].Nodes.Add(node);
                        rows.Add(node);
                    }
                    if (values.Count == 0)
                        Nodes.Add("Нет текста для подсчёта");
                    ExpandAll();
                }
            }
            finally
            {
                EndUpdate();
            }
        }

        private static void SetText(TreeNode node, ReviewSection section)
        {
            node.Tag = section;
            node.Text = Format(section.Title, section.Level, section.OwnLength, section.TotalLength);
            node.ToolTipText = node.Text;
        }

        public static string Format(string title, int level, int own, int total)
        {
            var heading = level == 0 ? "До первого заголовка" : $"H{level}  {(string.IsNullOrWhiteSpace(title) ? "(пустой заголовок)" : title)}";
            return own == total ? $"{heading} · {Number(own)}" : $"{heading} · {Number(own)} своих / {Number(total)} всего";
        }

        public static string Number(int value) => value.ToString("N0", CultureInfo.InvariantCulture).Replace(',', ' ');
        public static string Delta(int value) => value < 0 ? "−" + Number(-value) : value > 0 ? "+" + Number(value) : "0";
    }
}
