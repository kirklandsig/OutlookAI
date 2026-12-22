using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using OutlookAI.Diagnostics;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Runs every mailbox-wide operation (search, count, aggregate, export,
    /// folder list) as one kind of scan: list the folders, then read each
    /// folder's matching rows in bulk through Outlook's Table API. No message
    /// is opened unless its body preview is missing.
    ///
    /// Outlook is only reachable on its UI thread, so a scan is a sequence of
    /// small steps run by <see cref="UiSlices"/>.
    /// </summary>
    internal sealed class MailQueryEngine
    {
        internal const int MaxFolders = 5000;
        internal static readonly TimeSpan SearchTimeLimit = TimeSpan.FromSeconds(60);

        private const int MaxListedFolders = 200;
        private const int MaxListedDepth = 6;
        private const int DefaultMaxResults = 25;
        private const int ThreadRowsPerFolder = 200;
        private const int RowBatch = 50;
        private const int ProbeBatch = 5;
        private const int BulkBatch = 500;
        // Outlook cuts a table's text columns at 255 characters.
        private const int MaybeCutLength = 250;

        private static readonly MailField[] SummaryFields =
        {
            MailField.EntryId, MailField.Subject, MailField.SenderName, MailField.SenderEmail,
            MailField.To, MailField.ReceivedTime, MailField.HasAttachments,
        };
        private static readonly MailField[] SummaryFieldsWithPreview =
            SummaryFields.Concat(new[] { MailField.BodyPreview }).ToArray();
        private static readonly MailField[] ThreadFields =
        {
            MailField.EntryId, MailField.ConversationId, MailField.ConversationTopic,
            MailField.ReceivedTime, MailField.BodyPreview,
        };

        private readonly UiSlices _ui;
        private readonly IMailReader _reader;
        private readonly IdResolver _ids;
        private readonly MailFolderCache _folderCache;
        private readonly IFolderClassifier _classifier;

        public MailQueryEngine(
            OutlookThreadMarshaller marshaller,
            IMailReader reader,
            IdResolver ids,
            MailFolderCache folderCache,
            IFolderClassifier classifier)
        {
            _ui = new UiSlices(marshaller);
            _reader = reader;
            _ids = ids;
            _folderCache = folderCache;
            _classifier = classifier;
        }

        internal Func<DateTime> Clock { get; set; } = () => DateTime.UtcNow;

        public SearchResult Search(SearchMessagesArgs args, CancellationToken ct)
        {
            args = args ?? new SearchMessagesArgs();
            var scan = new Scan("search");
            var folders = ResolveFolders(args.FolderId, args.Scope, args.Exhaustive, scan, ct);

            var limit = args.MaxResults > 0 ? Math.Min(args.MaxResults, BulkExportRowCap.Max) : DefaultMaxResults;
            var hits = new TopHits(limit, newestFirst: !IsOldestFirst(args.SortOrder));
            Run(SearchSteps(args, folders, hits, scan), ct);
            hits.Trim();
            if (args.IncludeSnippets) Run(PreviewSteps(hits.Items, scan), ct);
            Run(LongTextSteps(hits.Items, scan), ct);
            scan.Coverage.RecipientByAddress = IsAddress(args.To);
            scan.WriteTrace(hits.Total);

            return new SearchResult
            {
                Messages = hits.Items.Select(ToSummary).ToList(),
                TotalMatches = hits.Total,
                Truncated = hits.Total > hits.Items.Count || !scan.Coverage.Complete,
                Coverage = scan.Coverage,
            };
        }

        public CountResult Count(SearchMessagesArgs args, CancellationToken ct)
        {
            args = args ?? new SearchMessagesArgs();
            var scan = new Scan("count");
            var folders = ResolveFolders(args.FolderId, args.Scope, false, scan, ct);
            var result = new CountResult { Coverage = scan.Coverage };
            Run(CountSteps(MailFilter.Build(args), folders, scan, (folder, rows) => result.Count += rows), ct);
            scan.Coverage.RecipientByAddress = IsAddress(args.To);
            scan.WriteTrace(result.Count);
            return result;
        }

        public AggregationResult Aggregate(AggregateMessagesArgs args, CancellationToken ct)
        {
            args = args ?? new AggregateMessagesArgs();
            var scan = new Scan("aggregate");
            var folders = ResolveFolders(args.FolderId, args.Scope, false, scan, ct);
            var filter = MailFilter.Build(args);
            var groups = args.GroupBy.ToDictionary(group => group, group => new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase));
            Dictionary<string, int> bySender, byDay, byFolder;
            groups.TryGetValue("sender", out bySender);
            groups.TryGetValue("day", out byDay);
            groups.TryGetValue("folder", out byFolder);
            var total = 0;

            if (bySender == null && byDay == null)
            {
                Run(CountSteps(filter, folders, scan, (folder, rows) =>
                {
                    total += rows;
                    if (rows > 0) Add(byFolder, folder.Name, rows);
                }), ct);
            }
            else
            {
                var fields = new List<MailField> { MailField.EntryId, MailField.ReceivedTime };
                if (bySender != null) fields.AddRange(new[] { MailField.SenderName, MailField.SenderEmail });
                Run(RowSteps(filter, fields, folders, scan, (folder, row) =>
                {
                    total++;
                    if (byFolder != null) Add(byFolder, folder.Name, 1);
                    if (byDay != null) Add(byDay, DateBucketFormatter.Format(ToOffset(row[1])), 1);
                    if (bySender != null) Add(bySender, SenderKeyNormalizer.Normalize(row[2] as string, row[3] as string), 1);
                }), ct);
            }

            scan.WriteTrace(total);
            return new AggregationResult
            {
                Groups = groups.ToDictionary(group => group.Key, group => TopNBucketSelector.TakeTop(
                    group.Value.Select(kv => new AggregationBucket { Label = kv.Key, Count = kv.Value }), args.TopN)),
                Total = total,
                Coverage = scan.Coverage,
            };
        }

        private static void Add(Dictionary<string, int> counts, string label, int count)
        {
            int existing;
            counts.TryGetValue(label, out existing);
            counts[label] = existing + count;
        }

        /// <summary>The next mailbox-wide operation reads the folder tree again.</summary>
        public void ForgetFolders() => _folderCache.Clear();

        public FolderListResult ListFolders(CancellationToken ct)
        {
            var scan = new Scan("list_folders");
            var all = AllFolders(false, scan, ct).Where(f => f.IsMail).ToList();
            // Nearest the top first, so a long list still shows every mailbox.
            var listed = all
                .Where(f => f.Depth <= MaxListedDepth)
                .OrderBy(f => f.Depth)
                .Take(MaxListedFolders)
                .ToList();
            var results = new List<FolderResult>(listed.Count);
            Run(ListSteps(listed, results, scan), ct);
            scan.WriteTrace(results.Count);
            return new FolderListResult { Folders = results, Total = all.Count, Coverage = scan.Coverage };
        }

        public RecentThreadsResult RecentThreads(string correspondent, int maxThreads, CancellationToken ct)
        {
            if (string.IsNullOrWhiteSpace(correspondent) || maxThreads < 1) return new RecentThreadsResult();
            var scan = new Scan("recent_threads");
            var folders = OnUi(() => _reader.PrimaryFolders(), ct);
            var threads = new Dictionary<string, MailThread>(StringComparer.Ordinal);
            Run(ThreadSteps(MailFilter.BuildCorrespondent(correspondent), folders, threads, scan), ct);

            var recent = threads.Values.OrderByDescending(t => t.Newest.ReceivedAt).Take(maxThreads).ToList();
            Run(PreviewSteps(recent.Select(t => t.Newest).ToList(), scan), ct);
            scan.Coverage.RecipientByAddress = IsAddress(correspondent);
            scan.WriteTrace(threads.Count);
            return new RecentThreadsResult
            {
                Threads = recent.Select(t => new ThreadSummary
                {
                    ThreadTopic = t.Newest.Subject,
                    LastMessageAt = t.Newest.ReceivedAt,
                    MessageCount = t.Count,
                    Snippet = MailText.Snippet(t.Newest.Preview),
                    ThreadId = _ids.Shorten(t.Key),
                }).ToList(),
                Coverage = scan.Coverage,
            };
        }

        // ---------- folders ----------

        private IReadOnlyList<MailFolder> ResolveFolders(
            string folderId, string scope, bool freshList, Scan scan, CancellationToken ct)
        {
            IReadOnlyList<MailFolder> folders;
            if (!string.IsNullOrEmpty(folderId))
            {
                folders = ExplicitFolder(folderId, scan, ct);
            }
            else if (string.Equals((scope ?? "").Trim(), "current_folder", StringComparison.OrdinalIgnoreCase))
            {
                MailFolder current = null;
                try { current = OnUi(() => _reader.CurrentFolder(), ct); }
                catch (Exception ex) when (IsOutlookFailure(ex)) { TraceFailure("current folder", ex); }
                if (current == null)
                    throw new MailAccessException("folder_not_found", "Outlook has no current folder to search. Use folder_id or scope all_mail.");
                folders = new[] { current };
            }
            else
            {
                // Inbox and Sent Items first: they usually hold the newest
                // mail, so later folders only need a glance to be ruled out.
                var primary = PrimaryIds(ct);
                var own = string.Equals((scope ?? "").Trim(), "my_mailbox", StringComparison.OrdinalIgnoreCase);
                folders = (own ? OwnFolders(scan, ct) : AllFolders(freshList, scan, ct))
                    .Where(f => f.IsMail && !_classifier.IsSystemFolder(f.Name, f.ParentName, f.Depth))
                    .OrderBy(f => primary.Contains(f.EntryId) ? 0 : 1)
                    .ToList();
                if (folders.Count == 0)
                    throw new MailAccessException("mailbox_unavailable", "Outlook has no readable mail folders right now. " + scan.Coverage.Describe());
            }
            scan.Coverage.FoldersTotal = folders.Count;
            return folders;
        }

        private IReadOnlyList<MailFolder> ExplicitFolder(string folderId, Scan scan, CancellationToken ct)
        {
            const string next = " Call outlook_list_folders for current folder ids.";
            MailItemId id;
            if (!_ids.TryResolve(folderId, out id))
                throw new MailAccessException("folder_not_found", "Unknown folder_id." + next);

            var subtree = new List<MailFolder>();
            try { Walk(_reader.Subtree(id.EntryId, id.StoreId), subtree, scan, ct); }
            catch (Exception ex) when (IsOutlookFailure(ex))
            {
                throw new MailAccessException("folder_not_found", "Outlook could not open that folder: " + ex.Message + next, ex);
            }
            // Everything in the folder that was asked for counts, also what a
            // mailbox-wide search would skip (Deleted Items, Drafts).
            return subtree.Where((f, i) => i == 0 || f.IsMail).ToList();
        }

        private IReadOnlyList<MailFolder> OwnFolders(Scan scan, CancellationToken ct)
        {
            var folders = new List<MailFolder>();
            try { Walk(_reader.OwnMailbox(), folders, scan, ct); }
            catch (Exception ex) when (IsOutlookFailure(ex))
            {
                throw new MailAccessException("mailbox_unavailable", "Outlook could not list the mail folders: " + ex.Message, ex);
            }
            return folders;
        }

        private IReadOnlyList<MailFolder> AllFolders(bool fresh, Scan scan, CancellationToken ct)
        {
            // Waiting here on the UI thread would block the walk being waited for.
            var wait = !_ui.OnUiThread;
            if (wait) _folderCache.Walking.Wait(ct);
            try
            {
                var stores = OnUi(() => _reader.StoreCount(), ct);
                var known = fresh ? null : _folderCache.Get(stores, Clock());
                scan.FolderListCached = known != null;
                if (known != null) return known;

                var folders = new List<MailFolder>();
                Walk(_reader.AllFolders(), folders, scan, ct);
                if (scan.Coverage.Complete) _folderCache.Set(stores, folders, Clock());
                return folders;
            }
            catch (Exception ex) when (IsOutlookFailure(ex))
            {
                throw new MailAccessException("mailbox_unavailable", "Outlook could not list the mail folders: " + ex.Message, ex);
            }
            finally
            {
                if (wait) _folderCache.Walking.Release();
            }
        }

        private HashSet<string> PrimaryIds(CancellationToken ct)
        {
            try
            {
                return new HashSet<string>(OnUi(() => _reader.PrimaryFolders(), ct).Select(f => f.EntryId), StringComparer.OrdinalIgnoreCase);
            }
            catch (Exception ex) when (IsOutlookFailure(ex))
            {
                TraceFailure("default folders", ex);
                return new HashSet<string>();
            }
        }

        private void Walk(IEnumerable<MailFolder> source, List<MailFolder> into, Scan scan, CancellationToken ct)
        {
            var clock = Stopwatch.StartNew();
            Run(WalkSteps(source, into, scan), ct);
            scan.ListMs += clock.ElapsedMilliseconds;
        }

        private static IEnumerable<bool> WalkSteps(IEnumerable<MailFolder> source, List<MailFolder> into, Scan scan)
        {
            foreach (var folder in source)
            {
                if (folder.Unreadable)
                {
                    scan.Coverage.AddUnreadable(folder.Name);
                }
                else
                {
                    if (into.Count >= MaxFolders)
                    {
                        scan.Coverage.FolderLimitReached = true;
                        yield break;
                    }
                    into.Add(folder);
                    if (folder.ChildrenUnreadable) scan.Coverage.AddUnreadable(folder.Name + " (subfolders)");
                }
                yield return true;
            }
        }

        // ---------- scans ----------

        private IEnumerable<bool> SearchSteps(
            SearchMessagesArgs args, IReadOnlyList<MailFolder> folders, TopHits hits, Scan scan)
        {
            var filter = MailFilter.Build(args);
            var fields = args.IncludeSnippets ? SummaryFieldsWithPreview : SummaryFields;
            var deadline = args.Exhaustive ? DateTime.MaxValue : Clock() + SearchTimeLimit;

            foreach (var folder in folders)
            {
                if (Clock() >= deadline)
                {
                    scan.Coverage.TimedOut = true;
                    yield break;
                }
                using (var table = OpenTable(folder, filter, fields, hits.NewestFirst, scan))
                {
                    yield return true;
                    int rows;
                    if (table == null || !TryCount(table, folder, scan, out rows)) continue;
                    hits.Total += rows;

                    // Sorted rows past the page size, or past the page's
                    // current last message, cannot make it onto the page.
                    var remaining = table.Sorted ? Math.Min(rows, hits.Limit) : rows;
                    var read = true;
                    while (remaining > 0)
                    {
                        yield return true;
                        IReadOnlyList<object[]> page;
                        read = TryRead(table, Math.Min(remaining, hits.IsFull ? ProbeBatch : RowBatch), folder, scan, out page);
                        if (!read || page.Count == 0) break;
                        foreach (var row in page) hits.Add(ToHit(row, folder));
                        remaining -= page.Count;
                        if (table.Sorted && !hits.WouldKeep(ToOffset(page[page.Count - 1][5]))) break;
                    }
                    hits.Trim();
                    if (read) scan.Coverage.FoldersSearched++;
                }
            }
        }

        private IEnumerable<bool> CountSteps(
            string filter, IReadOnlyList<MailFolder> folders, Scan scan, Action<MailFolder, int> counted)
        {
            foreach (var folder in folders)
            {
                using (var table = OpenTable(folder, filter, new[] { MailField.EntryId }, null, scan))
                {
                    yield return true;
                    int rows;
                    if (table == null || !TryCount(table, folder, scan, out rows)) continue;
                    counted(folder, rows);
                    scan.Coverage.FoldersSearched++;
                }
                yield return true;
            }
        }

        private IEnumerable<bool> RowSteps(
            string filter, IReadOnlyList<MailField> fields, IReadOnlyList<MailFolder> folders, Scan scan, Action<MailFolder, object[]> each)
        {
            foreach (var folder in folders)
            {
                using (var table = OpenTable(folder, filter, fields, null, scan))
                {
                    yield return true;
                    if (table == null) continue;
                    while (true)
                    {
                        IReadOnlyList<object[]> page;
                        if (!TryRead(table, BulkBatch, folder, scan, out page)) break;
                        if (page.Count == 0)
                        {
                            scan.Coverage.FoldersSearched++;
                            break;
                        }
                        foreach (var row in page) each(folder, row);
                        yield return true;
                    }
                }
            }
        }

        private IEnumerable<bool> ThreadSteps(
            string filter, IReadOnlyList<MailFolder> folders, Dictionary<string, MailThread> threads, Scan scan)
        {
            foreach (var folder in folders)
            {
                using (var table = OpenTable(folder, filter, ThreadFields, true, scan))
                {
                    yield return true;
                    if (table == null) continue;
                    var remaining = table.Sorted ? ThreadRowsPerFolder : int.MaxValue;
                    while (remaining > 0)
                    {
                        IReadOnlyList<object[]> page;
                        if (!TryRead(table, Math.Min(remaining, RowBatch), folder, scan, out page) || page.Count == 0) break;
                        foreach (var row in page)
                        {
                            var message = new Hit
                            {
                                EntryId = row[0] as string ?? "",
                                Folder = folder,
                                Subject = row[2] as string ?? "",
                                ReceivedAt = ToOffset(row[3]),
                                Preview = row[4] as string,
                            };
                            var conversation = row[1] as byte[];
                            var key = conversation != null && conversation.Length > 0 ? BitConverter.ToString(conversation)
                                : message.Subject.Length > 0 ? message.Subject
                                : message.EntryId;
                            if (key.Length == 0) continue;
                            MailThread thread;
                            if (!threads.TryGetValue(key, out thread))
                                threads[key] = thread = new MailThread { Key = key, Newest = message };
                            thread.Count++;
                            if (message.ReceivedAt > thread.Newest.ReceivedAt) thread.Newest = message;
                        }
                        remaining -= page.Count;
                        yield return true;
                    }
                }
            }
        }

        private IEnumerable<bool> ListSteps(List<MailFolder> folders, List<FolderResult> results, Scan scan)
        {
            foreach (var folder in folders)
            {
                var count = 0;
                try { count = _reader.CountItems(folder); }
                catch (Exception ex) when (IsOutlookFailure(ex))
                {
                    scan.Coverage.AddUnreadable(folder.Name);
                    TraceFailure("item count", ex);
                }
                results.Add(new FolderResult
                {
                    Id = _ids.Shorten(folder.EntryId, folder.StoreId),
                    Name = folder.Name,
                    ParentId = folder.ParentEntryId == null ? null : _ids.Shorten(folder.ParentEntryId, folder.StoreId),
                    ItemCount = count,
                });
                yield return true;
            }
        }

        // Stores that leave the preview column empty still get a snippet, at
        // the price of opening the message.
        private IEnumerable<bool> PreviewSteps(IReadOnlyList<Hit> hits, Scan scan)
        {
            foreach (var hit in hits)
            {
                if (!string.IsNullOrWhiteSpace(hit.Preview) || hit.EntryId.Length == 0) continue;
                var clock = Stopwatch.StartNew();
                try { hit.Preview = _reader.ReadText(hit.EntryId, hit.Folder.StoreId, MailField.BodyPreview); }
                catch (Exception ex) when (IsOutlookFailure(ex)) { TraceFailure("message body", ex); }
                scan.BodyMs += clock.ElapsedMilliseconds;
                scan.BodiesOpened++;
                yield return true;
            }
        }

        private IEnumerable<bool> LongTextSteps(IReadOnlyList<Hit> hits, Scan scan)
        {
            foreach (var hit in hits)
            {
                if (hit.To.Length >= MaybeCutLength)
                {
                    hit.To = InFull(hit, MailField.To, hit.To, scan);
                    yield return true;
                }
                if (hit.Subject.Length >= MaybeCutLength)
                {
                    hit.Subject = InFull(hit, MailField.Subject, hit.Subject, scan);
                    yield return true;
                }
            }
        }

        private string InFull(Hit hit, MailField field, string cut, Scan scan)
        {
            var clock = Stopwatch.StartNew();
            try { return _reader.ReadText(hit.EntryId, hit.Folder.StoreId, field) ?? cut; }
            catch (Exception ex) when (IsOutlookFailure(ex))
            {
                TraceFailure("long " + field, ex);
                return cut + "...";
            }
            finally
            {
                scan.BodyMs += clock.ElapsedMilliseconds;
                scan.BodiesOpened++;
            }
        }

        // ---------- steps ----------

        private IMailTable OpenTable(
            MailFolder folder, string filter, IReadOnlyList<MailField> fields, bool? newestFirst, Scan scan)
        {
            var clock = Stopwatch.StartNew();
            try { return _reader.OpenTable(folder, filter, fields, newestFirst); }
            catch (Exception ex) when (IsOutlookFailure(ex))
            {
                FolderFailed(folder, scan, ex);
                return null;
            }
            finally { scan.OpenMs += clock.ElapsedMilliseconds; }
        }

        private bool TryCount(IMailTable table, MailFolder folder, Scan scan, out int rows)
        {
            var clock = Stopwatch.StartNew();
            try
            {
                rows = table.CountRows();
                return true;
            }
            catch (Exception ex) when (IsOutlookFailure(ex))
            {
                FolderFailed(folder, scan, ex);
                rows = 0;
                return false;
            }
            finally
            {
                scan.CountMs += clock.ElapsedMilliseconds;
                scan.SlowestCountMs = Math.Max(scan.SlowestCountMs, clock.ElapsedMilliseconds);
            }
        }

        private bool TryRead(IMailTable table, int max, MailFolder folder, Scan scan, out IReadOnlyList<object[]> page)
        {
            var clock = Stopwatch.StartNew();
            try
            {
                page = table.ReadRows(max);
                scan.RowsRead += page.Count;
                return true;
            }
            catch (Exception ex) when (IsOutlookFailure(ex))
            {
                FolderFailed(folder, scan, ex);
                page = new object[0][];
                return false;
            }
            finally { scan.ReadMs += clock.ElapsedMilliseconds; }
        }

        // The cached tree may hold a folder that has since been deleted.
        private void FolderFailed(MailFolder folder, Scan scan, Exception ex)
        {
            scan.Coverage.AddUnreadable(folder.Name);
            _folderCache.Clear();
            TraceFailure("folder", ex);
        }

        private void Run(IEnumerable<bool> steps, CancellationToken ct) => _ui.Run(steps, ct);

        private T OnUi<T>(Func<T> read, CancellationToken ct) => _ui.Get(read, ct);

        // Outlook's failures arrive as COMException, but also as the .NET types
        // the runtime maps well-known HRESULTs to (access denied, bad argument,
        // out of memory), so the filter excludes instead of listing them.
        private static bool IsOutlookFailure(Exception ex)
            => !(ex is OperationCanceledException) && !(ex is MailAccessException);

        private static void TraceFailure(string what, Exception ex)
            => TraceLog.Write("could not read " + what + ": " + ex.GetType().Name + " 0x" + ex.HResult.ToString("X8"), "MailQuery");

        private static bool IsAddress(string recipient) => recipient != null && recipient.Contains("@");

        private static bool IsOldestFirst(string sortOrder)
            => string.Equals(sortOrder, "oldest", StringComparison.OrdinalIgnoreCase);

        // ---------- rows ----------

        private static Hit ToHit(object[] row, MailFolder folder)
        {
            var name = row[2] as string;
            return new Hit
            {
                EntryId = row[0] as string ?? "",
                Folder = folder,
                Subject = row[1] as string ?? "",
                From = !string.IsNullOrEmpty(name) ? name : row[3] as string ?? "",
                To = row[4] as string ?? "",
                ReceivedAt = ToOffset(row[5]),
                HasAttachments = row[6] is bool && (bool)row[6],
                Preview = row.Length > 7 ? row[7] as string : null,
            };
        }

        private MessageSummary ToSummary(Hit hit) => new MessageSummary
        {
            Id = hit.EntryId.Length > 0 ? _ids.Shorten(hit.EntryId, hit.Folder.StoreId) : "",
            Subject = hit.Subject,
            From = hit.From,
            To = hit.To.Split(';').Select(s => s.Trim()).Where(s => s.Length > 0).ToList(),
            ReceivedAt = hit.ReceivedAt,
            Snippet = MailText.Snippet(hit.Preview),
            HasAttachments = hit.HasAttachments,
            FolderName = hit.Folder.Name ?? "",
        };

        // Outlook's "ReceivedTime" column is local time.
        private static DateTimeOffset ToOffset(object value)
        {
            if (!(value is DateTime)) return DateTimeOffset.MinValue;
            var time = (DateTime)value;
            try
            {
                return time.Kind == DateTimeKind.Utc
                    ? new DateTimeOffset(time).ToLocalTime()
                    : new DateTimeOffset(DateTime.SpecifyKind(time, DateTimeKind.Local));
            }
            catch (ArgumentOutOfRangeException) { return DateTimeOffset.MinValue; }
        }

        private sealed class Hit
        {
            public string EntryId;
            public MailFolder Folder;
            public string Subject = "";
            public string From = "";
            public string To = "";
            public DateTimeOffset ReceivedAt;
            public bool HasAttachments;
            public string Preview;
        }

        private sealed class MailThread
        {
            public string Key;
            public Hit Newest;
            public int Count;
        }

        /// <summary>The best <see cref="Limit"/> messages seen so far, across all folders.</summary>
        private sealed class TopHits
        {
            private List<Hit> _items = new List<Hit>();
            private bool _dirty;
            private DateTimeOffset? _cutoff;

            public TopHits(int limit, bool newestFirst)
            {
                Limit = limit;
                NewestFirst = newestFirst;
            }

            public int Limit { get; }
            public bool NewestFirst { get; }
            public int Total { get; set; }
            public bool IsFull => _cutoff.HasValue;
            public IReadOnlyList<Hit> Items => _items;

            public bool WouldKeep(DateTimeOffset receivedAt)
                => !_cutoff.HasValue || (NewestFirst ? receivedAt > _cutoff.Value : receivedAt < _cutoff.Value);

            public void Add(Hit hit)
            {
                if (!WouldKeep(hit.ReceivedAt)) return;
                _items.Add(hit);
                _dirty = true;
                if (_items.Count >= Limit * 2) Trim();
            }

            public void Trim()
            {
                if (!_dirty) return;
                _dirty = false;
                var ordered = NewestFirst ? _items.OrderByDescending(h => h.ReceivedAt) : _items.OrderBy(h => h.ReceivedAt);
                _items = ordered.Take(Limit).ToList();
                if (_items.Count == Limit) _cutoff = _items[Limit - 1].ReceivedAt;
            }
        }

        private sealed class Scan
        {
            private readonly string _operation;
            private readonly Stopwatch _clock = Stopwatch.StartNew();

            public Scan(string operation)
            {
                _operation = operation;
            }

            public MailScanCoverage Coverage { get; } = new MailScanCoverage();
            public bool FolderListCached;
            public long ListMs, OpenMs, CountMs, SlowestCountMs, ReadMs, BodyMs;
            public int RowsRead, BodiesOpened;

            // Counts and times only: no search terms, names or subjects.
            public void WriteTrace(int matched)
            {
                TraceLog.Write(_operation
                    + " total_ms=" + _clock.ElapsedMilliseconds
                    + " folders=" + Coverage.FoldersSearched + "/" + Coverage.FoldersTotal
                    + " unreadable=" + Coverage.UnreadableFolders.Count
                    + " timed_out=" + Coverage.TimedOut
                    + " matched=" + matched
                    + " list_ms=" + ListMs + (FolderListCached ? " (cached)" : "")
                    + " open_ms=" + OpenMs
                    + " count_ms=" + CountMs + " (slowest " + SlowestCountMs + ")"
                    + " read_ms=" + ReadMs + " rows=" + RowsRead
                    + " body_ms=" + BodyMs + " bodies=" + BodiesOpened, "MailQuery");
            }
        }
    }
}
