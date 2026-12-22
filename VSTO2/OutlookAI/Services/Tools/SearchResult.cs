using System.Collections.Generic;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// One page of search results. TotalMatches counts every match in the
    /// folders that were read; Coverage says whether that was all of them.
    /// </summary>
    public sealed class SearchResult
    {
        public IReadOnlyList<MessageSummary> Messages { get; set; } = new MessageSummary[0];
        public int TotalMatches { get; set; }
        public bool Truncated { get; set; }
        public MailScanCoverage Coverage { get; set; } = new MailScanCoverage();
    }

    public sealed class CountResult
    {
        public int Count { get; set; }
        public MailScanCoverage Coverage { get; set; } = new MailScanCoverage();
    }
}
