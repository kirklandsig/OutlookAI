using System;
using System.Collections.Generic;
using System.Linq;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI.TaskPane.InboxCopilot
{
    /// <summary>Replies in an Outlook main window. Never sends.</summary>
    internal sealed class ExplorerReplyWindow : IReplyWindow
    {
        private readonly Outlook.Explorer _explorer;

        public ExplorerReplyWindow(Outlook.Explorer explorer)
        {
            _explorer = explorer;
        }

        public string SelectedEmail()
        {
            var mail = Selected();
            return mail == null ? null : _explorer.CurrentFolder.StoreID + ":" + mail.EntryID;
        }

        public string ReplyGoesTo()
        {
            var mail = Selected();
            return mail == null || SentByUser(mail) ? "" : mail.SentOnBehalfOfName ?? "";
        }

        // Outlook addresses a reply to your own sent email to its recipients.
        private bool SentByUser(Outlook.MailItem mail)
        {
            var self = _explorer.Session.CurrentUser?.Address;
            return !string.IsNullOrEmpty(self) && string.Equals(mail.SenderEmailAddress, self, StringComparison.OrdinalIgnoreCase);
        }

        private Outlook.MailItem Selected()
        {
            var selection = _explorer.Selection;
            return selection.Count == 1 && selection[1] is Outlook.MailItem mail && mail.Sent && !string.IsNullOrEmpty(mail.EntryID)
                ? mail : null;
        }

        public ReplySource ReadSelectedEmail()
        {
            var mail = Selected();
            return new ReplySource { Subject = mail.Subject ?? "", Sender = mail.SenderName ?? "", Body = mail.Body ?? "" };
        }

        public int OpenReplyRecipients() => OpenReply()?.Recipients.Count ?? 0;

        // Outlook shows an inline forward the same way as an inline reply. A
        // reply is addressed to whoever wrote the selected email.
        private Outlook.MailItem OpenReply()
        {
            var draft = _explorer.ActiveInlineResponse as Outlook.MailItem;
            var mail = draft == null || draft.Sent ? null : Selected();
            return mail != null && AnswersTo(People(draft.Recipients), Writers(mail)) ? draft : null;
        }

        internal static bool AnswersTo(IEnumerable<string> recipients, IEnumerable<string> writers)
            => recipients.Where(r => !string.IsNullOrWhiteSpace(r)).Intersect(writers, StringComparer.OrdinalIgnoreCase).Any();

        private IEnumerable<string> Writers(Outlook.MailItem mail)
        {
            var writers = new[] { mail.SenderEmailAddress, mail.SenderName, mail.SentOnBehalfOfName }.Concat(People(mail.ReplyRecipients));
            return SentByUser(mail) ? writers.Concat(People(mail.Recipients)) : writers;
        }

        private static IEnumerable<string> People(Outlook.Recipients recipients)
            => recipients.Cast<Outlook.Recipient>().SelectMany(r => new[] { r.Address, r.Name }).ToList();

        public void Write(string text, bool toAll)
        {
            if (OpenReply() != null)
            {
                var editor = _explorer.ActiveInlineResponseWordEditor;
                if (editor == null)
                    throw new InvalidOperationException("The reply isn't ready yet. Click in it and try again.");
                WordDraft.InsertAtStart(editor, text);
                return;
            }
            var mail = Selected();
            var reply = toAll ? mail.ReplyAll() : mail.Reply();
            reply.Display(false);
            WordDraft.InsertAtStart(reply.GetInspector.WordEditor, text);
        }
    }
}
