using System;
using Interop = Microsoft.Office.Interop.Word;

namespace SteamReviewToolkit.Word
{
    public static class WordReviewArea
    {
        private const string Tag = "SteamReviewToolkit.ReviewArea";
        private const string MarkerBookmark = "_SteamReviewToolkitReviewArea";
        private const string Title = "Область обзора";

        public static Interop.Range Resolve(Interop.Document document, out bool configured)
            => Resolve(document, out configured, out _);

        public static Interop.Range Resolve(Interop.Document document, out bool configured, out string areaId)
        {
            areaId = null;
            var controls = document.SelectContentControlsByTag(Tag);
            var count = controls?.Count ?? 0;
            configured = count > 0 || document.Bookmarks.Exists(MarkerBookmark);
            if (count != 1)
                return null;

            var control = controls[1];
            var range = control.Range;
            if (control.Type != Interop.WdContentControlType.wdContentControlRichText ||
                range.StoryType != Interop.WdStoryType.wdMainTextStory)
                return null;

            if (control.ShowingPlaceholderText)
                range.Collapse(Interop.WdCollapseDirection.wdCollapseStart);
            areaId = control.ID;
            return range;
        }

        public static bool SetFromSelection(Interop.Application word)
        {
            var selection = word.Selection;
            if (selection.Type != Interop.WdSelectionType.wdSelectionNormal)
                return false;

            var range = selection.Range;
            if (range.StoryType != Interop.WdStoryType.wdMainTextStory || range.Start >= range.End)
                return false;

            var last = range.Duplicate;
            last.SetRange(range.End - 1, range.End - 1);
            var start = range.Paragraphs.First.Range.Start;
            var end = last.Paragraphs.First.Range.End;
            var document = word.ActiveDocument;
            ChangeArea(word, document, "Steam: задать область обзора", markChanged =>
            {
                RemoveControls(document, markChanged);
                range.SetRange(start, end);
                object target = range;
                var control = document.ContentControls.Add(Interop.WdContentControlType.wdContentControlRichText, ref target);
                markChanged();
                control.Tag = Tag;
                control.Title = Title;
                control.Appearance = Interop.WdContentControlAppearance.wdContentControlBoundingBox;
                control.LockContentControl = true;

                // An independent, undoable bookmark records intent if another editor removes the control.
                if (!document.Bookmarks.Exists(MarkerBookmark))
                {
                    var endOfText = document.Content.End - 1;
                    object marker = document.Range(endOfText, endOfText);
                    document.Bookmarks.Add(MarkerBookmark, ref marker);
                }
            });
            return true;
        }

        public static bool Clear(Interop.Application word)
        {
            var document = word.ActiveDocument;
            var hasMarker = document.Bookmarks.Exists(MarkerBookmark);
            if (!hasMarker && (document.SelectContentControlsByTag(Tag)?.Count ?? 0) == 0)
                return false;

            ChangeArea(word, document, "Steam: снять область обзора", markChanged =>
            {
                RemoveControls(document, markChanged);
                if (hasMarker)
                {
                    object marker = MarkerBookmark;
                    document.Bookmarks.get_Item(ref marker).Delete();
                }
            });
            return true;
        }

        private static void RemoveControls(Interop.Document document, Action markChanged)
        {
            var controls = document.SelectContentControlsByTag(Tag);
            for (var index = controls?.Count ?? 0; index >= 1; index--)
            {
                var control = controls[index];
                if (control.LockContentControl)
                {
                    control.LockContentControl = false;
                    markChanged();
                }
                control.Delete(false);
                markChanged();
            }
        }

        private static void ChangeArea(Interop.Application word, Interop.Document document, string name, Action<Action> change)
        {
            var changed = false;
            var undo = word.UndoRecord;
            undo.StartCustomRecord(name);
            try
            {
                change(() => changed = true);
            }
            catch
            {
                undo.EndCustomRecord();
                if (changed)
                    document.Undo();
                throw;
            }
            undo.EndCustomRecord();
        }
    }
}
