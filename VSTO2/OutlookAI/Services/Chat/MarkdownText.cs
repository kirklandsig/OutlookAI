using System.Linq;
using System.Text.RegularExpressions;

namespace OutlookAI.Services.Chat
{
    /// <summary>A chat answer as the text of an email, which shows Markdown marks literally.</summary>
    internal static class MarkdownText
    {
        /// <summary>For chat prompts: the answer may be inserted into an email as it is.</summary>
        internal const string EmailTextRule =
            "When the user asks for the text of an email or reply, answer with only that text: plain text "
            + "without Markdown, and nothing before or after it. They can insert the answer into the email.";

        public static string ToPlain(string markdown)
        {
            bool inCode = false;
            var lines = (markdown ?? "").Replace("\r\n", "\n").Split('\n').Select(line =>
            {
                if (Regex.IsMatch(line, @"^```\w*\s*$"))
                {
                    inCode = !inCode;
                    return null;
                }
                return inCode ? line : Line(line);
            });
            return string.Join("\n", lines.Where(l => l != null)).Trim();
        }

        private static string Line(string line)
        {
            if (Regex.IsMatch(line, @"^\s*([-*_])(\s*\1){2,}\s*$")) return null;
            line = Regex.Replace(line, @"^#{1,6}\s+(.+?)\s*#*\s*$", "$1");
            line = Regex.Replace(line, @"^>\s?", "");
            line = Regex.Replace(line, @"^(\s*)\*\s+", "$1- ");
            line = Regex.Replace(line, @"`([^`]+)`", "$1");
            // Marks touch the words they format; "5 * 3 * 2" has none.
            line = Regex.Replace(line, @"\*\*(?=\S)([^*]+?)(?<=\S)\*\*", "$1");
            line = Regex.Replace(line, @"(?<![\w*])\*(?=\S)([^*]+?)(?<=\S)\*(?![\w*])", "$1");
            return Regex.Replace(line, @"\[([^\]]+)\]\(((?:https?:|mailto:)[^)\s]+)\)", m =>
            {
                string text = m.Groups[1].Value, address = m.Groups[2].Value;
                return address == text || address == "mailto:" + text ? text : text + " (" + address + ")";
            });
        }
    }
}
