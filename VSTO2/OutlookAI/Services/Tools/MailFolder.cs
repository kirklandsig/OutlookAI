namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// A mail folder by identity rather than by open COM object, so a whole
    /// folder tree can be remembered without holding server-side handles.
    /// </summary>
    internal sealed class MailFolder
    {
        public string EntryId { get; set; }
        public string StoreId { get; set; }
        public string ParentEntryId { get; set; }
        public string ParentName { get; set; }
        public string Name { get; set; }

        /// <summary>0 for the mailbox itself, or for the folder a subtree was read from.</summary>
        public int Depth { get; set; }
        public bool IsMail { get; set; }

        /// <summary>The folder (or its whole mailbox) could not be opened.</summary>
        public bool Unreadable { get; set; }

        /// <summary>The folder itself is fine but its subfolders could not be listed.</summary>
        public bool ChildrenUnreadable { get; set; }
    }
}
