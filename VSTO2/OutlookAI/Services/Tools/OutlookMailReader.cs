using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// <see cref="IMailReader"/> over the Outlook object model. Folders are
    /// opened by id for one read and released again: online-mode Exchange
    /// limits how many a session may hold open.
    /// </summary>
    internal sealed class OutlookMailReader : IMailReader
    {
        private readonly Outlook.Application _application;
        private readonly Outlook.Explorer _explorer;

        public OutlookMailReader(Outlook.Application application, Outlook.Explorer explorer)
        {
            _application = application;
            _explorer = explorer;
        }

        public int StoreCount()
        {
            var stores = _application.Session.Stores;
            try { return stores.Count; }
            finally { Release(stores); }
        }

        public IEnumerable<MailFolder> AllFolders()
        {
            var stores = _application.Session.Stores;
            try
            {
                var count = stores.Count;
                for (var i = 1; i <= count; i++)
                {
                    string storeId;
                    MailFolder failed;
                    var root = OpenStore(stores, i, out storeId, out failed);
                    if (root == null)
                    {
                        yield return failed;
                        continue;
                    }
                    foreach (var folder in Walk(root, storeId)) yield return folder;
                }
            }
            finally { Release(stores); }
        }

        public IEnumerable<MailFolder> OwnMailbox()
        {
            var store = _application.Session.DefaultStore;
            string storeId;
            Outlook.MAPIFolder root;
            try
            {
                storeId = store.StoreID;
                root = store.GetRootFolder();
            }
            finally { Release(store); }
            foreach (var folder in Walk(root, storeId)) yield return folder;
        }

        public IEnumerable<MailFolder> Subtree(string entryId, string storeId)
        {
            var root = OpenFolder(entryId, storeId);
            foreach (var folder in Walk(root, storeId ?? root.StoreID)) yield return folder;
        }

        public MailFolder CurrentFolder()
        {
            Outlook.MAPIFolder folder = null;
            try { folder = _explorer?.CurrentFolder as Outlook.MAPIFolder; }
            catch (COMException) { }
            return folder != null ? Identify(folder) : DefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
        }

        public IReadOnlyList<MailFolder> PrimaryFolders()
        {
            var folders = new List<MailFolder> { DefaultFolder(Outlook.OlDefaultFolders.olFolderInbox) };
            try { folders.Add(DefaultFolder(Outlook.OlDefaultFolders.olFolderSentMail)); }
            catch (COMException) { }
            return folders;
        }

        public IMailTable OpenTable(MailFolder folder, string filter, IReadOnlyList<MailField> fields, bool? newestFirst)
        {
            var source = OpenFolder(folder.EntryId, folder.StoreId);
            try { return new OutlookMailTable(source.GetTable(filter, Outlook.OlTableContents.olUserItems), fields, newestFirst); }
            finally { Release(source); }
        }

        public int CountItems(MailFolder folder)
        {
            var source = OpenFolder(folder.EntryId, folder.StoreId);
            Outlook.Items items = null;
            try
            {
                items = source.Items;
                return items.Count;
            }
            finally
            {
                Release(items);
                Release(source);
            }
        }

        public string ReadText(string entryId, string storeId, MailField field)
        {
            var item = _application.Session.GetItemFromID(entryId, Store(storeId));
            try
            {
                var mail = item as Outlook.MailItem;
                if (mail == null) return null;
                switch (field)
                {
                    case MailField.BodyPreview: return mail.Body;
                    case MailField.Subject: return mail.Subject;
                    case MailField.To: return mail.To;
                    default: throw new ArgumentOutOfRangeException(nameof(field));
                }
            }
            finally { Release(item); }
        }

        internal static object Store(string storeId) => string.IsNullOrEmpty(storeId) ? Type.Missing : storeId;

        internal static void Release(object com)
        {
            if (com != null && Marshal.IsComObject(com)) Marshal.ReleaseComObject(com);
        }

        private Outlook.MAPIFolder OpenFolder(string entryId, string storeId)
            => (Outlook.MAPIFolder)_application.Session.GetFolderFromID(entryId, Store(storeId));

        private MailFolder DefaultFolder(Outlook.OlDefaultFolders which)
            => Identify(_application.Session.GetDefaultFolder(which));

        private static MailFolder Identify(Outlook.MAPIFolder folder)
        {
            try
            {
                return new MailFolder { EntryId = folder.EntryID, StoreId = folder.StoreID, Name = folder.Name ?? "", IsMail = true };
            }
            finally { Release(folder); }
        }

        private static Outlook.MAPIFolder OpenStore(Outlook.Stores stores, int index, out string storeId, out MailFolder failed)
        {
            storeId = null;
            failed = null;
            var name = "mailbox " + index;
            Outlook.Store store = null;
            try
            {
                store = stores[index];
                name = store.DisplayName ?? name;
                storeId = store.StoreID;
                return store.GetRootFolder();
            }
            catch (Exception)
            {
                failed = new MailFolder { Name = name, Unreadable = true };
                return null;
            }
            finally { Release(store); }
        }

        private static IEnumerable<MailFolder> Walk(Outlook.MAPIFolder root, string storeId)
        {
            var levels = new Stack<Level>();
            try
            {
                Level children;
                var visited = Visit(root, null, null, 0, storeId, out children);
                if (children != null) levels.Push(children);
                yield return visited;

                while (levels.Count > 0)
                {
                    var level = levels.Peek();
                    if (level.Next > level.Count)
                    {
                        Release(levels.Pop().Folders);
                        continue;
                    }
                    visited = VisitNext(level, storeId, out children);
                    if (children != null) levels.Push(children);
                    yield return visited;
                }
            }
            finally
            {
                while (levels.Count > 0) Release(levels.Pop().Folders);
            }
        }

        private static MailFolder VisitNext(Level level, string storeId, out Level children)
        {
            children = null;
            try { return Visit(level.Folders[level.Next++], level.ParentId, level.ParentName, level.Depth, storeId, out children); }
            catch (Exception)
            {
                return new MailFolder { Name = level.ParentName + " (a subfolder)", Unreadable = true };
            }
        }

        private static MailFolder Visit(
            Outlook.MAPIFolder folder, string parentId, string parentName, int depth, string storeId, out Level children)
        {
            children = null;
            try
            {
                var visited = new MailFolder
                {
                    EntryId = folder.EntryID,
                    StoreId = storeId,
                    ParentEntryId = parentId,
                    ParentName = parentName,
                    Name = folder.Name ?? "",
                    Depth = depth,
                };
                // Unknown counts as mail: searching it is harmless, skipping it isn't.
                try { visited.IsMail = folder.DefaultItemType == Outlook.OlItemType.olMailItem; }
                catch (Exception) { visited.IsMail = true; }

                Outlook.Folders below = null;
                try
                {
                    below = folder.Folders;
                    var count = below.Count;
                    if (count > 0)
                    {
                        children = new Level { Folders = below, Count = count, ParentId = visited.EntryId, ParentName = visited.Name, Depth = depth + 1 };
                        below = null;
                    }
                }
                catch (Exception) { visited.ChildrenUnreadable = true; }
                finally { Release(below); }
                return visited;
            }
            finally { Release(folder); }
        }

        private sealed class Level
        {
            public Outlook.Folders Folders;
            public int Count;
            public int Next = 1;
            public string ParentId;
            public string ParentName;
            public int Depth;
        }
    }

    internal sealed class OutlookMailTable : IMailTable
    {
        // Built-in names give local times; the others are the documented
        // namespace names. Outlook cuts text columns off after 255 characters.
        private static readonly Dictionary<MailField, string> ColumnNames = new Dictionary<MailField, string>
        {
            { MailField.EntryId, "EntryID" },
            { MailField.Subject, "Subject" },
            { MailField.SenderName, "SenderName" },
            { MailField.SenderEmail, "SenderEmailAddress" },
            { MailField.To, "To" },
            { MailField.ReceivedTime, "ReceivedTime" },
            { MailField.HasAttachments, "urn:schemas:httpmail:hasattachment" },
            { MailField.BodyPreview, "urn:schemas:httpmail:textdescription" },
            { MailField.ConversationId, "http://schemas.microsoft.com/mapi/proptag/0x30130102" },
            { MailField.ConversationTopic, "http://schemas.microsoft.com/mapi/proptag/0x0070001F" },
        };
        private static readonly HashSet<MailField> Optional = new HashSet<MailField>
        {
            MailField.HasAttachments, MailField.BodyPreview, MailField.ConversationId, MailField.ConversationTopic,
        };

        // Which way round this Outlook returns GetArray results; learned from
        // the first single-row read, where the shape is unambiguous.
        private static bool? _rowsFirst;
        private static bool _rowByRow;

        private readonly Outlook.Table _table;
        private readonly int[] _columnOf;
        private readonly int _columns;
        private bool _started;

        public OutlookMailTable(Outlook.Table table, IReadOnlyList<MailField> fields, bool? newestFirst)
        {
            _table = table;
            _columnOf = new int[fields.Count];
            try
            {
                table.Columns.RemoveAll();
                for (var i = 0; i < fields.Count; i++)
                {
                    _columnOf[i] = -1;
                    try { table.Columns.Add(ColumnNames[fields[i]]); }
                    catch (Exception) when (Optional.Contains(fields[i])) { continue; }
                    _columnOf[i] = _columns++;
                }
                if (newestFirst.HasValue) Sorted = TrySort(newestFirst.Value);
            }
            catch
            {
                OutlookMailReader.Release(table);
                throw;
            }
        }

        public bool Sorted { get; }

        public int CountRows() => _table.GetRowCount();

        public IReadOnlyList<object[]> ReadRows(int max)
        {
            if (max < 1 || _table.EndOfTable) return new object[0][];
            if (!_rowByRow)
            {
                try
                {
                    var values = (Array)_table.GetArray(_rowsFirst.HasValue ? max : 1);
                    _started = true;
                    return ToRows(values, _columns, _columnOf, ref _rowsFirst);
                }
                catch (Exception) when (!_started)
                {
                    _rowByRow = true;
                    _table.MoveToStart();
                }
            }

            var rows = new List<object[]>();
            while (rows.Count < max && !_table.EndOfTable)
            {
                var row = _table.GetNextRow();
                if (row == null) break;
                var values = (Array)row.GetValues();
                rows.Add(Arrange(i => values.GetValue(values.GetLowerBound(0) + i), _columnOf));
                OutlookMailReader.Release(row);
            }
            return rows;
        }

        public void Dispose() => OutlookMailReader.Release(_table);

        internal static IReadOnlyList<object[]> ToRows(Array values, int columns, int[] columnOf, ref bool? rowsFirst)
        {
            if (values == null || values.Length == 0) return new object[0][];
            var first = values.GetLength(0);
            var second = values.GetLength(1);
            if (first != second) rowsFirst = second == columns;
            var byRow = rowsFirst ?? true;

            var count = byRow ? first : second;
            int low0 = values.GetLowerBound(0), low1 = values.GetLowerBound(1);
            var rows = new List<object[]>(count);
            for (var r = 0; r < count; r++)
            {
                var row = r;
                rows.Add(Arrange(c => byRow
                    ? values.GetValue(low0 + row, low1 + c)
                    : values.GetValue(low0 + c, low1 + row), columnOf));
            }
            return rows;
        }

        private static object[] Arrange(Func<int, object> column, int[] columnOf)
        {
            var row = new object[columnOf.Length];
            for (var i = 0; i < row.Length; i++) row[i] = columnOf[i] < 0 ? null : column(columnOf[i]);
            return row;
        }

        private bool TrySort(bool newestFirst)
        {
            try
            {
                // The second argument is "descending", not an OlSortOrder:
                // olAscending is 1 and would sort newest first.
                _table.Sort("ReceivedTime", newestFirst);
                return true;
            }
            catch (COMException) { return false; }
        }
    }
}
