using System.Collections.Generic;
using System.Linq;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// How much of the requested scope a mailbox scan actually read, so a
    /// partial scan is never reported as the whole answer.
    /// </summary>
    public sealed class MailScanCoverage
    {
        private const int NamesShown = 5;
        private readonly List<string> _unreadable = new List<string>();

        public int FoldersTotal { get; internal set; }
        public int FoldersSearched { get; internal set; }
        public bool TimedOut { get; internal set; }
        public bool FolderLimitReached { get; internal set; }
        /// <summary>Recipients were matched against an address, but Outlook lists them by display name.</summary>
        public bool RecipientByAddress { get; internal set; }
        public IReadOnlyList<string> UnreadableFolders => _unreadable;

        public bool Complete => !TimedOut && !FolderLimitReached && !RecipientByAddress && _unreadable.Count == 0;

        internal void AddUnreadable(string folderName)
        {
            _unreadable.Add(string.IsNullOrWhiteSpace(folderName) ? "(unnamed folder)" : folderName);
        }

        public string Describe()
        {
            if (Complete) return "";
            var reasons = new List<string>();
            if (_unreadable.Count > 0)
            {
                reasons.Add(_unreadable.Count + (_unreadable.Count == 1 ? " folder" : " folders")
                    + " could not be read (" + string.Join(", ", _unreadable.Take(NamesShown))
                    + (_unreadable.Count > NamesShown ? ", ..." : "") + ")");
            }
            if (TimedOut)
            {
                reasons.Add("the time limit was reached after " + FoldersSearched + " of " + FoldersTotal
                    + " folders; narrow the search with folder_id, from or a date range");
            }
            if (FolderLimitReached)
            {
                reasons.Add("the mailbox has more folders than one search covers; search the rest by folder_id");
            }
            if (RecipientByAddress)
            {
                reasons.Add("Outlook lists recipients by display name, so mail sent to an address is found only where the address itself is shown; search again with the person's name");
            }
            return "Some mail may be missing: " + string.Join("; ", reasons) + ".";
        }

        internal void WriteTo(JObject json)
        {
            json["complete"] = Complete;
            if (!Complete) json["incomplete_reason"] = Describe();
        }
    }
}
