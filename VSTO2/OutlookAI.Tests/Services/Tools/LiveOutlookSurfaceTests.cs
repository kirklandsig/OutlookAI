using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Moq;
using OutlookAI.Services;
using OutlookAI.Services.Tools;
using Xunit;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI.Tests.Services.Tools
{
    /// <summary>The Outlook side of the tools, against mocked Outlook objects.</summary>
    public class LiveOutlookSurfaceTests
    {
        private readonly Mock<Outlook.Application> _app = new Mock<Outlook.Application>();
        private readonly Mock<Outlook.NameSpace> _session = new Mock<Outlook.NameSpace>();
        private readonly Mock<Outlook.MailItem> _mail = new Mock<Outlook.MailItem>();
        private readonly IdResolver _ids = new IdResolver();
        private readonly string _id;

        public LiveOutlookSurfaceTests()
        {
            _app.Setup(a => a.Session).Returns(_session.Object);
            _session.Setup(s => s.GetItemFromID("entry", "shared")).Returns(_mail.Object);
            _id = _ids.Shorten("entry", "shared");
        }

        private LiveOutlookSurface Surface(OutlookThreadMarshaller marshaller = null)
            => new LiveOutlookSurface(_app.Object,
                marshaller ?? new OutlookThreadMarshaller(new SynchronizationContext(), Thread.CurrentThread.ManagedThreadId),
                _ids, null, null, new MailFolderCache());

        private async Task<string> Dispatch(string tool, string args, LiveOutlookSurface surface = null, CancellationToken ct = default(CancellationToken))
            => await new ToolDispatcher(
                new IOutlookTool[] { new OutlookMarkAsReadTool(), new OutlookFlagMessageTool(), new OutlookSetCategoryTool() },
                surface ?? Surface()).DispatchAsync(tool, args, ct);

        [Fact]
        public async Task Changes_AreSavedInTheMessagesOwnMailbox()
        {
            Assert.Equal("{\"ok\":true}", await Dispatch("outlook_mark_as_read", "{\"message_id\":\"" + _id + "\",\"read\":true}"));
            Assert.Equal("{\"ok\":true}", await Dispatch("outlook_flag_message", "{\"message_id\":\"" + _id + "\",\"flag\":\"todo\"}"));
            Assert.Equal("{\"ok\":true}", await Dispatch("outlook_set_category", "{\"message_id\":\"" + _id + "\",\"category\":\"Client\"}"));

            _mail.VerifySet(m => m.UnRead = false);
            _mail.VerifySet(m => m.FlagStatus = Outlook.OlFlagStatus.olFlagMarked);
            _mail.VerifySet(m => m.Categories = "Client");
            _mail.Verify(m => m.Save(), Times.Exactly(3));
        }

        [Theory]
        [InlineData("outlook_mark_as_read", "\"read\":true")]
        [InlineData("outlook_flag_message", "\"flag\":\"todo\"")]
        [InlineData("outlook_set_category", "\"category\":\"Client\"")]
        public async Task FailedChange_IsNeverReportedAsOk(string tool, string arg)
        {
            var args = "{\"message_id\":\"" + _id + "\"," + arg + "}";

            var unknown = await Dispatch(tool, args.Replace(_id, "made-up"));
            _mail.Setup(m => m.Save()).Throws(new COMException("read-only"));
            var notSaved = await Dispatch(tool, args);
            _session.Setup(s => s.GetItemFromID("entry", "shared")).Throws(new COMException("moved"));
            var gone = await Dispatch(tool, args);
            _session.Setup(s => s.GetItemFromID("entry", "shared")).Returns(new object());
            var meeting = await Dispatch(tool, args);

            Assert.Contains("\"code\":\"message_not_found\"", unknown);
            Assert.Contains("\"code\":\"change_not_saved\"", notSaved);
            Assert.Contains("\"code\":\"message_not_found\"", gone);
            Assert.Contains("\"code\":\"not_an_email\"", meeting);
        }

        [Fact]
        public async Task ChangeStillQueuedWhenStopIsPressed_IsDropped()
        {
            var ui = new QueuedContext();
            var surface = Surface(new OutlookThreadMarshaller(ui, uiThreadId: -1));
            using (var stop = new CancellationTokenSource())
            {
                var change = Task.Run(() => Dispatch(
                    "outlook_mark_as_read", "{\"message_id\":\"" + _id + "\",\"read\":true}", surface, stop.Token));
                Assert.True(ui.Queued.Wait(TimeSpan.FromSeconds(10)));

                stop.Cancel();
                ui.RunQueued();

                await Assert.ThrowsAnyAsync<OperationCanceledException>(() => change);
            }
            _mail.Verify(m => m.Save(), Times.Never);
        }

        [Fact]
        public void ReplyDraft_ToAMessageThatIsGone_IsAnErrorNotANewEmail()
        {
            var error = Assert.Throws<MailAccessException>(() => Surface().CreateDraft(
                new CreateDraftArgs { Subject = "Re: lease", BodyPlaintext = "Hi", InReplyToMessageId = "made-up" }));

            Assert.Equal("message_not_found", error.Code);
            _app.Verify(a => a.CreateItem(It.IsAny<Outlook.OlItemType>()), Times.Never);
        }

        [Fact]
        public void Search_WalksEveryMailboxAndReadsItsTables()
        {
            var smith = Folder("Smith", "f-smith", new object[,] { { "m1", "Lease", "Alice", "alice@example.com", "Bob", new DateTime(2026, 5, 1), true, "Hello there" } });
            var root = Folder("Mailbox", "f-root", new object[0, 0], smith);
            var stores = new Mock<Outlook.Stores>();
            stores.Setup(s => s.Count).Returns(2);
            stores.Setup(s => s[1]).Returns(StoreWith("Main", "store-1", root).Object);
            var offline = StoreWith("Shared mailbox", "store-2", null);
            offline.Setup(s => s.GetRootFolder()).Throws(new COMException("offline"));
            stores.Setup(s => s[2]).Returns(offline.Object);
            _session.Setup(s => s.Stores).Returns(stores.Object);

            var result = Surface().SearchMessages(new SearchMessagesArgs { From = "alice" });

            var message = Assert.Single(result.Messages);
            Assert.Equal("Lease", message.Subject);
            Assert.Equal("Smith", message.FolderName);
            Assert.Equal("Hello there", message.Snippet);
            Assert.True(message.HasAttachments);
            Assert.Equal(new[] { "Shared mailbox" }, result.Coverage.UnreadableFolders);
            MailItemId id;
            Assert.True(_ids.TryResolve(message.Id, out id));
            Assert.Equal("store-1", id.StoreId);
        }

        [Fact]
        public void EachQuestion_FindsFoldersMadeSinceTheLastOne()
        {
            var below = new System.Collections.Generic.List<Mock<Outlook.MAPIFolder>>();
            var store = new Mock<Outlook.Store>();
            store.Setup(s => s.StoreID).Returns("store-1");
            store.Setup(s => s.GetRootFolder()).Returns(() => Folder("Mailbox", "f-root", new object[0, 0], below.ToArray()).Object as Outlook.Folder);
            var stores = new Mock<Outlook.Stores>();
            stores.Setup(s => s.Count).Returns(1);
            stores.Setup(s => s[1]).Returns(store.Object);
            _session.Setup(s => s.Stores).Returns(stores.Object);
            var surface = Surface();
            IToolHost pane = new OutlookToolHost(surface, includeWriteTools: false);

            pane.BeginTurn();
            Assert.Empty(surface.SearchMessages(new SearchMessagesArgs()).Messages);
            below.Add(Folder("New matter", "f-new", new object[,] { { "m1", "Moved", "Alice", "alice@example.com", "Bob", new DateTime(2026, 5, 1), true, "Hi" } }));
            pane.BeginTurn();

            Assert.Equal("Moved", Assert.Single(surface.SearchMessages(new SearchMessagesArgs()).Messages).Subject);
        }

        [Fact]
        public void Search_CoversAFolderWhoseTypeCannotBeRead_AndSkipsSyncFailures()
        {
            Func<string, object[,]> row = subject => new object[,] { { subject, subject, "Alice", "alice@example.com", "Bob", new DateTime(2026, 5, 1), true, "Hi" } };
            var odd = Folder("Odd", "f-odd", row("found"));
            odd.Setup(f => f.DefaultItemType).Throws(new COMException("busy"));
            var sync = Folder("Sync Issues", "f-sync", new object[0, 0], Folder("Conflicts", "f-conflicts", row("sync copy")));
            var stores = new Mock<Outlook.Stores>();
            stores.Setup(s => s.Count).Returns(1);
            stores.Setup(s => s[1]).Returns(StoreWith("Main", "store-1", Folder("Mailbox", "f-root", new object[0, 0], odd, sync)).Object);
            _session.Setup(s => s.Stores).Returns(stores.Object);

            var result = Surface().SearchMessages(new SearchMessagesArgs());

            Assert.Equal("found", Assert.Single(result.Messages).Subject);
        }

        private static Mock<Outlook.Store> StoreWith(string name, string id, Mock<Outlook.MAPIFolder> root)
        {
            var store = new Mock<Outlook.Store>();
            store.Setup(s => s.DisplayName).Returns(name);
            store.Setup(s => s.StoreID).Returns(id);
            if (root != null) store.Setup(s => s.GetRootFolder()).Returns(root.Object as Outlook.Folder);
            return store;
        }

        private Mock<Outlook.MAPIFolder> Folder(string name, string id, object[,] rows, params Mock<Outlook.MAPIFolder>[] below)
        {
            var folder = new Mock<Outlook.MAPIFolder>();
            folder.As<Outlook.Folder>();
            var children = new Mock<Outlook.Folders>();
            children.Setup(f => f.Count).Returns(below.Length);
            for (var i = 0; i < below.Length; i++)
            {
                object index = i + 1;
                children.Setup(f => f[index]).Returns(below[i].Object);
            }
            folder.Setup(f => f.Name).Returns(name);
            folder.Setup(f => f.EntryID).Returns(id);
            folder.Setup(f => f.DefaultItemType).Returns(Outlook.OlItemType.olMailItem);
            folder.Setup(f => f.Folders).Returns(children.Object);

            var table = new Mock<Outlook.Table>();
            var read = false;
            table.Setup(t => t.Columns).Returns(new Mock<Outlook.Columns>().Object);
            table.Setup(t => t.GetRowCount()).Returns(rows.GetLength(0));
            table.Setup(t => t.EndOfTable).Returns(() => read || rows.GetLength(0) == 0);
            table.Setup(t => t.GetArray(It.IsAny<int>())).Returns(() => { read = true; return rows; });
            folder.Setup(f => f.GetTable(It.IsAny<object>(), It.IsAny<object>())).Returns(table.Object);
            _session.Setup(s => s.GetFolderFromID(id, It.IsAny<object>())).Returns(folder.Object);
            return folder;
        }

        private sealed class QueuedContext : SynchronizationContext
        {
            private readonly System.Collections.Concurrent.ConcurrentQueue<Action> _queue = new System.Collections.Concurrent.ConcurrentQueue<Action>();
            public ManualResetEventSlim Queued { get; } = new ManualResetEventSlim();

            public override void Post(SendOrPostCallback callback, object state)
            {
                _queue.Enqueue(() => callback(state));
                Queued.Set();
            }

            public void RunQueued()
            {
                Action next;
                while (_queue.TryDequeue(out next)) next();
            }
        }
    }

    public class OutlookMailTableTests
    {
        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void ToRows_ReadsEitherArrayLayout_OnceASingleRowHasShownIt(bool rowsFirst)
        {
            bool? learned = null;
            var columns = new[] { 0, 1, -1 };

            var probe = OutlookMailTable.ToRows(Values(rowsFirst, 1), 2, columns, ref learned);
            var square = OutlookMailTable.ToRows(Values(rowsFirst, 2), 2, columns, ref learned);

            Assert.Equal(rowsFirst, learned);
            Assert.Equal(new object[] { "id0", "subject0", null }, Assert.Single(probe));
            Assert.Equal(new object[] { "id1", "subject1", null }, square[1]);
        }

        [Theory]
        [InlineData(true)]
        [InlineData(false)]
        public void Sort_TellsOutlookWhetherToDescend(bool newestFirst)
        {
            var table = new Mock<Outlook.Table>();
            table.Setup(t => t.Columns).Returns(new Mock<Outlook.Columns>().Object);

            Assert.True(new OutlookMailTable(table.Object, new[] { MailField.ReceivedTime }, newestFirst).Sorted);

            table.Verify(t => t.Sort("ReceivedTime", newestFirst));
        }

        [Fact]
        public void ToRows_EmptyResult_IsNoRows()
        {
            bool? learned = null;
            Assert.Empty(OutlookMailTable.ToRows(null, 2, new[] { 0, 1 }, ref learned));
            Assert.Empty(OutlookMailTable.ToRows(new object[0, 0], 2, new[] { 0, 1 }, ref learned));
            Assert.Null(learned);
        }

        private static Array Values(bool rowsFirst, int rows)
        {
            var values = rowsFirst ? new object[rows, 2] : new object[2, rows];
            for (var r = 0; r < rows; r++)
            {
                if (rowsFirst) { values[r, 0] = "id" + r; values[r, 1] = "subject" + r; }
                else { values[0, r] = "id" + r; values[1, r] = "subject" + r; }
            }
            return values;
        }
    }
}
