using System;
using System.Collections.Generic;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Arguments accepted by outlook_aggregate_messages. Mirrors
    /// SearchMessagesArgs for the filter portion, plus group_by + top_n.
    /// </summary>
    public sealed class AggregateMessagesArgs
    {
        public string Scope { get; set; } = "auto";    // current_folder | my_mailbox | all_mail | auto
        public string FolderId { get; set; }            // optional explicit folder
        public DateTimeOffset? DateFrom { get; set; }
        public DateTimeOffset? DateTo { get; set; }
        public string From { get; set; }
        public string SubjectContains { get; set; }
        public string BodyContains { get; set; }
        /// <summary>Any of sender, day and folder; all are counted in one pass over the mail.</summary>
        public IReadOnlyList<string> GroupBy { get; set; } = new[] { "sender" };
        public int TopN { get; set; } = 10;
    }
}
