using System.Collections.Generic;
using System.Threading;
using OutlookAI.Services.Export;
using OutlookAI.Services.Tools;

namespace OutlookAI.Tests.Services.Tools
{
    /// <summary>
    /// Base for per-tool test stubs. Each tool test overrides only the
    /// surface methods it needs; everything else throws NotImplementedException
    /// so a tool wandering into unrelated surface calls fails loudly.
    /// </summary>
    public abstract class MinimalSurface : IOutlookSurface
    {
        public virtual ComposeStateResult GetCurrentComposeState(bool includeFullBody)
            => throw new System.NotImplementedException();
        public virtual void BeginTurn() { }
        public virtual FolderListResult ListFolders(CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual SearchResult SearchMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual MessageDetail ReadMessage(string messageId, bool includeFullBody)
            => throw new System.NotImplementedException();
        public virtual IReadOnlyList<MessageDetail> ReadMessages(string[] ids, bool includeBody, int maxItems, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual CountResult CountMessages(SearchMessagesArgs args, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual AggregationResult AggregateMessages(AggregateMessagesArgs args, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual RecentThreadsResult ListRecentThreadsWith(string recipientEmail, int maxThreads, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual FileSavedResult ExportExcel(ExportExcelArgs args, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual FileSavedResult ExportPdf(ExportPdfArgs args, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual CreatedDraft CreateDraft(CreateDraftArgs args, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual void MarkAsRead(string messageId, bool read, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual void FlagMessage(string messageId, string flag, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual void SetCategory(string messageId, string category, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual CurrentSelectionResult GetCurrentSelection(bool includeFullBodies, int maxItems)
            => throw new System.NotImplementedException();
        public virtual CalendarResult ReadCalendar(CalendarQuery query, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual AppointmentDetail ReadAppointment(string appointmentId, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
        public virtual void OpenNewAppointment(NewAppointment appointment, CancellationToken ct = default(CancellationToken))
            => throw new System.NotImplementedException();
    }
}
