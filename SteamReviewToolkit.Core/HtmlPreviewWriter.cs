using System;
using System.Collections.Generic;
using System.Net;
using System.Text;

namespace SteamReviewToolkit.Core
{
    public enum PreviewStyle
    {
        StorePage,
        FullReview
    }

    public static class HtmlPreviewWriter
    {
        public static string WriteDocument(IEnumerable<ReviewParagraph> paragraphs, PreviewStyle style)
        {
            if (paragraphs == null)
                throw new ArgumentNullException(nameof(paragraphs));

            var html = new StringBuilder();
            html.Append("<!doctype html><html><head><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width,initial-scale=1\"><style>")
                .Append(style == PreviewStyle.StorePage ? StoreCss : FullReviewCss)
                .Append(CommonCss)
                .Append("</style></head><body><main class=\"review\">");

            var openListTag = (string)null;
            var listItemOpen = false;
            var previousParagraph = false;
            foreach (var paragraph in paragraphs)
            {
                var kind = paragraph.Kind;
                var isList = kind == ParagraphKind.Bullet || kind == ParagraphKind.Number;
                var listTag = kind == ParagraphKind.Bullet ? "ul" : "ol";
                if (!isList && openListTag != null)
                {
                    html.Append("</li></").Append(openListTag).Append('>');
                    openListTag = null;
                    listItemOpen = false;
                    previousParagraph = false;
                }
                else if (isList && openListTag != null && (listTag != openListTag || paragraph.StartsList))
                {
                    html.Append("</li></").Append(openListTag).Append('>');
                    openListTag = null;
                    listItemOpen = false;
                    previousParagraph = false;
                }

                if (previousParagraph)
                    html.Append("\n");
                previousParagraph = true;

                if (kind == ParagraphKind.Divider)
                {
                    html.Append("<hr>");
                    continue;
                }

                if (isList)
                {
                    if (openListTag == null)
                    {
                        html.Append('<').Append(listTag).Append('>');
                        openListTag = listTag;
                    }
                    if (listItemOpen)
                        html.Append("</li>");
                    var indent = Math.Max(0, paragraph.ListLevel - 1) * 18;
                    html.Append("<li style=\"margin-left:").Append(indent).Append("px\">");
                    WriteRuns(html, paragraph.Runs);
                    listItemOpen = true;
                    continue;
                }

                var block = kind == ParagraphKind.Heading1 ? "h1" : kind == ParagraphKind.Heading2 ? "h2" :
                    kind == ParagraphKind.Heading3 ? "h3" : kind == ParagraphKind.Quote ? "blockquote" :
                    kind == ParagraphKind.Code ? "pre" : "p";
                html.Append('<').Append(block).Append('>');
                if (kind == ParagraphKind.Code)
                {
                    foreach (var run in paragraph.Runs)
                        html.Append(WebUtility.HtmlEncode(run.Text));
                }
                else
                    WriteRuns(html, paragraph.Runs);
                html.Append("</").Append(block).Append('>');
            }

            if (openListTag != null)
                html.Append("</li></").Append(openListTag).Append('>');
            return html.Append("</main></body></html>").ToString();
        }

        private static void WriteRuns(StringBuilder html, IEnumerable<TextRun> runs)
        {
            var spoilerOpen = false;
            foreach (var run in WordFilter.MaskForPreview(runs))
            {
                var isSpoiler = (run.Style & TextStyle.Spoiler) != 0;
                if (isSpoiler != spoilerOpen)
                {
                    html.Append(isSpoiler ? "<span class=\"spoiler\">" : "</span>");
                    spoilerOpen = isSpoiler;
                }

                var text = WebUtility.HtmlEncode(run.Text).Replace("\n", "<br>");
                var safeLink = SafeLink(run.Link);
                if (safeLink != null)
                    html.Append("<a href=\"").Append(WebUtility.HtmlEncode(safeLink)).Append("\" rel=\"noreferrer noopener\">");
                if ((run.Style & TextStyle.Bold) != 0) html.Append("<strong>");
                if ((run.Style & TextStyle.Italic) != 0) html.Append("<em>");
                if ((run.Style & TextStyle.Underline) != 0) html.Append("<u>");
                if ((run.Style & TextStyle.Strikethrough) != 0) html.Append("<s>");
                html.Append(text);
                if ((run.Style & TextStyle.Strikethrough) != 0) html.Append("</s>");
                if ((run.Style & TextStyle.Underline) != 0) html.Append("</u>");
                if ((run.Style & TextStyle.Italic) != 0) html.Append("</em>");
                if ((run.Style & TextStyle.Bold) != 0) html.Append("</strong>");
                if (safeLink != null) html.Append("</a>");
            }

            if (spoilerOpen)
                html.Append("</span>");
        }

        private static string SafeLink(string link)
        {
            if (string.IsNullOrWhiteSpace(link)) return null;
            Uri uri;
            return Uri.TryCreate(link, UriKind.Absolute, out uri) &&
                (uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps)
                ? uri.AbsoluteUri : null;
        }

        private const string CommonCss = "h1,h2{color:#66c0f4}a{color:#66c0f4}hr{border:0;border-top:1px solid #43566b}" +
            ".spoiler{background:#000;color:transparent}.spoiler a{color:inherit}" +
            ".spoiler:hover,.spoiler:focus-within{color:#c6d4df}";
        private const string StoreCss = "html{background:#1b2838;color:#c6d4df;font:13px/1.45 Arial,sans-serif}body{margin:0;padding:12px}.review{max-width:560px;margin:auto;background:#16202d;padding:16px;border-radius:3px}p{margin:0 0 12px}h1,h2,h3{color:#fff;margin:10px 0 6px}h1{font-size:18px}h2{font-size:16px}h3{font-size:14px}blockquote{margin:8px 0;padding:8px 12px;background:#202d3d;border-left:3px solid #66c0f4}pre{white-space:pre-wrap;background:#101822;padding:8px}hr{margin:8px 0}ul,ol{padding-left:22px;margin:4px 0 10px}";
        private const string FullReviewCss = "html{background:#171a21;color:#c6d4df;font:15px/1.65 Arial,sans-serif}body{margin:0;padding:24px}.review{max-width:900px;margin:0 auto;background:#1b2838;padding:32px 40px;border-radius:4px}p{margin:0 0 18px}h1,h2,h3{color:#fff;line-height:1.25;margin:24px 0 10px}h1{font-size:30px}h2{font-size:25px}h3{font-size:20px}blockquote{margin:16px 0;padding:12px 18px;background:#202d3d;border-left:4px solid #66c0f4}pre{white-space:pre-wrap;background:#101822;padding:14px}hr{margin:12px 0}ul,ol{padding-left:28px;margin:8px 0 18px}";
    }
}
