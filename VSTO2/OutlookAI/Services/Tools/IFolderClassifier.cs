using System;
using System.Collections.Generic;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Decides whether a mailbox-wide search leaves a folder out because
    /// Outlook, not the user, fills it. The names only count where Outlook
    /// puts those folders: a client's own "Drafts" subfolder is searched.
    /// </summary>
    public interface IFolderClassifier
    {
        /// <param name="depth">1 for the folders directly under the mailbox.</param>
        bool IsSystemFolder(string name, string parentName, int depth);
    }

    public sealed class FolderClassifier : IFolderClassifier
    {
        // "Junk E-mail" uses a hyphen in modern Outlook; "Junk Email" appears
        // in older ones. Folders that hold no mail ("Files", "Feeds") are not
        // listed: every search asks for mail only, and a user may have a
        // folder by that name.
        private static readonly HashSet<string> _systemNames =
            new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "Deleted Items",
                "Junk E-mail",
                "Junk Email",
                "Drafts",
                "Outbox",
                "RSS Feeds",
                "RSS Subscriptions",
                "Conversation Action Settings",
                "Conversation History",
                "Quick Step Settings",
                "Yammer Root",
            };

        public bool IsSystemFolder(string name, string parentName, int depth)
        {
            if (depth == 1) return _systemNames.Contains((name ?? "").Trim()) || IsSyncIssues(name);
            // Conflicts, Local Failures and Server Failures.
            return depth == 2 && IsSyncIssues(parentName);
        }

        private static bool IsSyncIssues(string name)
            => (name ?? "").Trim().StartsWith("Sync Issues", StringComparison.OrdinalIgnoreCase);
    }
}
