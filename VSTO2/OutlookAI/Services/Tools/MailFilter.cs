using System;
using System.Collections.Generic;
using System.Globalization;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Builds the DASL filter for a mailbox scan. Property names are wrapped in
    /// double quotes because Folder.GetTable silently matches nothing without
    /// them. Every filter is limited to mail, so the row count Outlook reports
    /// is the number of matching messages.
    /// </summary>
    internal static class MailFilter
    {
        private const string MapiProperty = "http://schemas.microsoft.com/mapi/proptag/";

        private const string MailOnly       = "\"" + MapiProperty + "0x001A001F\" LIKE 'IPM.Note%'";
        private const string PropSubject    = "\"urn:schemas:httpmail:subject\"";
        private const string PropBody       = "\"urn:schemas:httpmail:textdescription\"";
        // The From header as Outlook resolves it: "Display Name" <smtp@domain>.
        private const string PropFrom       = "\"urn:schemas:httpmail:from\"";
        private const string PropFromEmail  = "\"urn:schemas:httpmail:fromemail\"";
        // Sender SMTP address; not populated for many Exchange-routed messages.
        // The raw transport headers (0x007D001F) stay out on purpose: matching
        // them reads every message in full and has frozen Outlook for minutes.
        private const string PropFromSmtp   = "\"" + MapiProperty + "0x5D01001F\"";
        private const string PropDisplayTo  = "\"urn:schemas:httpmail:displayto\"";
        private const string PropDisplayCc  = "\"urn:schemas:httpmail:displaycc\"";
        private const string PropHasAttach  = "\"urn:schemas:httpmail:hasattachment\"";
        private const string PropRead       = "\"urn:schemas:httpmail:read\"";
        private const string PropReceivedAt = "\"urn:schemas:httpmail:datereceived\"";
        private const string PropFlagStatus = "\"" + MapiProperty + "0x10900003\"";
        private const string PropImportance = "\"" + MapiProperty + "0x00170003\"";

        // Cheap property tests come first and the body last, so a date range
        // or sender spares Outlook from reading the other messages' bodies.
        public static string Build(SearchMessagesArgs args)
        {
            args = args ?? new SearchMessagesArgs();
            var clauses = new List<string> { MailOnly };

            if (args.DateFrom.HasValue) clauses.Add(PropReceivedAt + " >= " + DateLiteral(args.DateFrom.Value));
            if (args.DateTo.HasValue) clauses.Add(PropReceivedAt + " < " + DateLiteral(args.DateTo.Value));

            var read = Normalize(args.ReadStatus);
            if (read == "unread" || args.IsUnread == true) clauses.Add(PropRead + " = 0");
            else if (read == "read") clauses.Add(PropRead + " = 1");

            var flag = Normalize(args.FlagStatus);
            if (flag == "flagged" || args.IsFlagged == true) clauses.Add(PropFlagStatus + " = 2");
            // Mail that was never flagged has no flag status at all.
            else if (flag == "unflagged") clauses.Add("(" + PropFlagStatus + " IS NULL OR " + PropFlagStatus + " <> 2)");

            var importance = Normalize(args.ImportanceFilter);
            if (importance == "any" && !string.IsNullOrEmpty(args.Importance)) importance = Normalize(args.Importance);
            if (importance == "low") clauses.Add(PropImportance + " = 0");
            else if (importance == "normal") clauses.Add(PropImportance + " = 1");
            else if (importance == "high") clauses.Add(PropImportance + " = 2");

            var attachment = Normalize(args.AttachmentFilter);
            if (attachment == "with" || args.HasAttachment == true) clauses.Add(PropHasAttach + " = 1");
            else if (attachment == "without") clauses.Add(PropHasAttach + " = 0");

            if (!string.IsNullOrEmpty(args.From)) clauses.Add(AnyContains(args.From, PropFrom, PropFromEmail, PropFromSmtp));
            if (!string.IsNullOrEmpty(args.To)) clauses.Add(Contains(PropDisplayTo, args.To));
            if (!string.IsNullOrEmpty(args.SubjectContains)) clauses.Add(Contains(PropSubject, args.SubjectContains));
            if (!string.IsNullOrEmpty(args.Query)) clauses.Add(AnyContains(args.Query, PropSubject, PropBody));
            if (!string.IsNullOrEmpty(args.BodyContains)) clauses.Add(Contains(PropBody, args.BodyContains));

            return "@SQL=" + string.Join(" AND ", clauses);
        }

        public static string Build(AggregateMessagesArgs args) => Build(new SearchMessagesArgs
        {
            From = args.From,
            SubjectContains = args.SubjectContains,
            BodyContains = args.BodyContains,
            DateFrom = args.DateFrom,
            DateTo = args.DateTo,
        });

        /// <summary>Mail from, to or copied to one person.</summary>
        public static string BuildCorrespondent(string address)
            => "@SQL=" + MailOnly + " AND "
                + AnyContains(address, PropFrom, PropFromEmail, PropFromSmtp, PropDisplayTo, PropDisplayCc);

        private static string Contains(string property, string value)
            => property + " LIKE '%" + (value ?? "").Replace("'", "''") + "%'";

        private static string AnyContains(string value, params string[] properties)
        {
            var tests = new List<string>();
            foreach (var property in properties) tests.Add(Contains(property, value));
            return "(" + string.Join(" OR ", tests) + ")";
        }

        // DASL compares in UTC. GetTable ignores ISO-8601 literals; this form
        // was verified against a live mailbox.
        private static string DateLiteral(DateTimeOffset value)
            => "'" + value.UtcDateTime.ToString("M/d/yyyy h:mm:ss tt", CultureInfo.InvariantCulture) + "'";

        private static string Normalize(string value) => (value ?? "any").Trim().ToLowerInvariant();
    }
}
