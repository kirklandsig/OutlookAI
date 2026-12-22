namespace OutlookAI.Services.Tools
{
    internal static class MailText
    {
        private const int SnippetChars = 160;

        public static string Snippet(string body)
        {
            if (string.IsNullOrEmpty(body)) return "";
            var collapsed = body.Replace("\r\n", " ").Replace('\n', ' ').Replace('\r', ' ').Trim();
            return collapsed.Length <= SnippetChars
                ? collapsed
                : collapsed.Substring(0, SnippetChars) + "...";
        }
    }
}
