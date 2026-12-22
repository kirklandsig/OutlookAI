using System.Collections.Generic;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// One bucket in an aggregate-messages result. Label is the grouped
    /// key (sender name, "yyyy-MM-dd" date, or folder name depending on
    /// args.GroupBy). Count is the number of matching messages.
    /// </summary>
    public sealed class AggregationBucket
    {
        public string Label { get; set; }
        public int Count { get; set; }
    }

    /// <summary>
    /// The largest buckets plus the total over all of them, including the
    /// ones top_n left out.
    /// </summary>
    public sealed class AggregationResult
    {
        public IReadOnlyList<AggregationBucket> Buckets { get; set; } = new AggregationBucket[0];
        public int Total { get; set; }
        public MailScanCoverage Coverage { get; set; } = new MailScanCoverage();
    }
}
