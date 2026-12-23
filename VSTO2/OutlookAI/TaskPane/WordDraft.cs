using System;
using System.Runtime.InteropServices;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// Edits an open draft through its Word editor, so the signature, its images
    /// and the quoted thread stay as Outlook made them. Outlook marks where they
    /// start with hidden bookmarks; the user's own text is everything before.
    /// </summary>
    internal static class WordDraft
    {
        private const string Signature = "_MailAutoSig";
        private const string QuotedThread = "_MailOriginal";
        private const string Blank = " \r\n\t\v\u00a0";
        private const int WdBackward = -1073741823;
        private const int WdWithInTable = 12;
        private const int CommandNotAvailable = unchecked((int)0x800A11FD);

        /// <summary>The user's own text, or null when a reply's quoted thread isn't marked.</summary>
        public static string OwnText(dynamic document, bool answersAnEmail)
        {
            int? end = OwnTextEnd(document, answersAnEmail);
            return end == null ? null : ((string)document.Range(0, end.Value).Text ?? "").Replace("\r", "\r\n").Trim();
        }

        public static void InsertAtStart(dynamic document, string text)
            => Edit(document, new Action(() => Insert(document, Paragraphs(text) + "\r\r")));

        /// <summary>
        /// Puts the text where the user's own text is. False, with nothing
        /// changed, when that can't be told apart from the quoted thread.
        /// </summary>
        public static bool ReplaceOwnText(dynamic document, bool answersAnEmail, string text)
        {
            int? end = OwnTextEnd(document, answersAnEmail);
            if (end == null) return false;
            Edit(document, new Action(() =>
            {
                var own = document.Range(0, end.Value);
                // The blank lines above the signature stay.
                own.MoveEndWhile(Blank, WdBackward);
                // Empty, this range still touches what follows: the signature's
                // table, or the character a Delete would take.
                for (int tables = own.End > own.Start ? (int)own.Tables.Count : 0; tables > 0; tables--)
                    own.Tables[1].Delete();
                bool nothingLeft = own.End == own.Start;
                if (!nothingLeft) own.Delete();
                Insert(document, Paragraphs(text) + (nothingLeft ? "\r\r" : ""));
            }));
            return true;
        }

        private static int? OwnTextEnd(dynamic document, bool answersAnEmail)
        {
            int? end = null;
            foreach (var name in new[] { Signature, QuotedThread })
            {
                if (!(bool)document.Bookmarks.Exists(name)) continue;
                int start = document.Bookmarks[name].Range.Start;
                if (end == null || start < end) end = start;
            }
            if (end == null && !answersAnEmail) end = document.Content.End;
            return end;
        }

        private static void Insert(dynamic document, string text)
        {
            // At the top of a table (some signatures are one) text would land in
            // its first cell. Splitting there puts an empty line above the table.
            var start = document.Range(0, 0);
            if ((bool)start.Information[WdWithInTable])
            {
                start.Select();
                document.ActiveWindow.Selection.SplitTable();
            }
            document.Range(0, 0).InsertBefore(text);
            // The email's first line may be a bullet, which new text would take over.
            document.Range(0, text.Length - 1).ListFormat.RemoveNumbers();
        }

        private static string Paragraphs(string text)
            => text.Trim().Replace("\r\n", "\n").Replace('\n', '\r');

        // One step for Ctrl+Z.
        private static void Edit(dynamic document, Action change)
        {
            var undo = document.Application.UndoRecord;
            // Tracked, replaced text would stay in the email, struck out.
            bool tracked;
            try { tracked = document.TrackRevisions; }
            catch (COMException ex) when (ex.ErrorCode == CommandNotAvailable)
            {
                // Plain-text Outlook editors reject even reading TrackRevisions.
                // They support range edits and undo, but neither tracking accessor.
                tracked = false;
            }
            undo.StartCustomRecord("OutlookAI");
            try
            {
                if (tracked) document.TrackRevisions = false;
                try { change(); }
                finally { if (tracked) document.TrackRevisions = true; }
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }
    }
}
