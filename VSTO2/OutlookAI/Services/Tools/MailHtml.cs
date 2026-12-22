using System.Linq;
using System.Net;
using System.Text.RegularExpressions;

namespace OutlookAI.Services.Tools
{
    /// <summary>Adds plain text to an HTML email without touching the rest of it.</summary>
    internal static class MailHtml
    {
        private static readonly Regex BodyTag = new Regex("<body\\b(?:[^>\"']|\"[^\"]*\"|'[^']*')*>",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        public static string InsertAtStart(string html, string text)
        {
            html = html ?? "";
            var added = string.Concat((text ?? "").Trim().Replace("\r\n", "\n").Split('\n').Concat(new[] { "" })
                .Select(line => "<p class=\"MsoNormal\">" + (line.Trim().Length == 0 ? "&nbsp;" : WebUtility.HtmlEncode(line)) + "</p>\r\n"));
            var body = BodyTag.Match(html);
            return html.Insert(body.Success ? body.Index + body.Length : 0, added);
        }
    }
}
