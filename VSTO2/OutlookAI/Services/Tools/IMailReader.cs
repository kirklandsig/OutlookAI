using System;
using System.Collections.Generic;

namespace OutlookAI.Services.Tools
{
    internal enum MailField
    {
        EntryId,
        Subject,
        SenderName,
        SenderEmail,
        To,
        ReceivedTime,
        HasAttachments,
        BodyPreview,
        ConversationId,
        ConversationTopic,
    }

    /// <summary>
    /// The few Outlook operations mailbox scans are built from. Every member
    /// (and every step of a returned sequence) runs on the Outlook UI thread
    /// and may throw whatever Outlook throws.
    /// </summary>
    internal interface IMailReader
    {
        int StoreCount();

        /// <summary>Every folder of every mailbox, parents before children, one per step.</summary>
        IEnumerable<MailFolder> AllFolders();

        /// <summary>The same for the user's own mailbox only.</summary>
        IEnumerable<MailFolder> OwnMailbox();

        /// <summary>The folder and everything below it. Throws if it cannot be opened.</summary>
        IEnumerable<MailFolder> Subtree(string entryId, string storeId);

        MailFolder CurrentFolder();

        /// <summary>The default mailbox's Inbox and Sent Items.</summary>
        IReadOnlyList<MailFolder> PrimaryFolders();

        IMailTable OpenTable(MailFolder folder, string filter, IReadOnlyList<MailField> fields, bool? newestFirst);

        int CountItems(MailFolder folder);

        /// <summary>One text in full, read from the message itself.</summary>
        string ReadText(string entryId, string storeId, MailField field);
    }

    /// <summary>The messages of one folder that match a filter.</summary>
    internal interface IMailTable : IDisposable
    {
        /// <summary>False when the store refused to sort; rows then come in any order.</summary>
        bool Sorted { get; }

        int CountRows();

        /// <summary>The next rows, values in the order the fields were requested; empty at the end.</summary>
        IReadOnlyList<object[]> ReadRows(int max);
    }
}
