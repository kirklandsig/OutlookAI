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
        public IReadOnlyList<string> UnreadableFolders => _unreadable;

        public bool Complete => !TimedOut && !FolderLimitReached && _unreadable.Count == 0;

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
            return "Not everything was searched: " + string.Join("; ", reasons) + ".";
        }

        internal void WriteTo(JObject json)
        {
            json["complete"] = Complete;
            if (!Complete) json["incomplete_reason"] = Describe();
        }
    }
}
