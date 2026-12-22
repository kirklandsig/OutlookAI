using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using OutlookAI.Services;
using OutlookAI.Services.Tools;
using Xunit;
using static OutlookAI.Tests.Services.Tools.FakeMailbox;

namespace OutlookAI.Tests.Services.Tools
{
    public class MailQueryEngineTests
    {
        private static readonly CancellationToken None = CancellationToken.None;

        private static string[] Subjects(SearchResult result) => result.Messages.Select(m => m.Subject).ToArray();

        // ---------- which messages ----------

        [Fact]
        public void Search_ReturnsTheNewestAcrossAllFolders_NotJustTheFirstOnes()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Archive", messages: new[] { Mail("old-1", 1), Mail("old-2", 2) });
            mailbox.Add("Inbox", store: "store-2", messages: new[] { Mail("new", 9) });

            var result = mailbox.Engine().Search(new SearchMessagesArgs { To = "bob", MaxResults = 2 }, None);

            Assert.Equal(new[] { "new", "old-2" }, Subjects(result));
        }

        [Fact]
        public void Search_OldestFirst_ReturnsTheOldestAcrossAllFolders()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("b", 5), Mail("c", 6) });
            mailbox.Add("Archive", messages: new[] { Mail("a", 1), Mail("d", 8) });

            var result = mailbox.Engine().Search(new SearchMessagesArgs { SortOrder = "oldest", MaxResults = 1 }, None);

            Assert.Equal(new[] { "a" }, Subjects(result));
        }

        [Fact]
        public void Search_CountsEveryMatch_WhenOneFolderHasMoreThanAPage()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: Enumerable.Range(0, 80).Select(i => Mail("m" + i, i)).ToArray());

            var result = mailbox.Engine().Search(new SearchMessagesArgs { From = "Alice", MaxResults = 25 }, None);

            Assert.Equal(25, result.Messages.Count);
            Assert.Equal(80, result.TotalMatches);
            Assert.True(result.Truncated);
            Assert.True(result.Coverage.Complete);
        }

        [Fact]
        public void Search_AllMatchesOnThePage_IsNotTruncated()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("a", 1), Mail("b", 2) });

            var result = mailbox.Engine().Search(new SearchMessagesArgs(), None);

            Assert.Equal(2, result.TotalMatches);
            Assert.False(result.Truncated);
        }

        [Fact]
        public void Search_ReadsEverything_WhenTheStoreCannotSort()
        {
            var mailbox = new FakeMailbox();
            var folder = mailbox.Add("Inbox", messages: Enumerable.Range(0, 120).Select(i => Mail("m" + i, i)).ToArray());
            folder.CannotSort = true;

            var result = mailbox.Engine().Search(new SearchMessagesArgs { MaxResults = 1 }, None);

            Assert.Equal(new[] { "m119" }, Subjects(result));
        }

        [Fact]
        public void Search_SkipsSystemAndNonMailFolders()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("keep", 1) });
            mailbox.Add("Deleted Items", messages: new[] { Mail("deleted", 2) });
            mailbox.Add("Calendar", mail: false, messages: new[] { Mail("meeting", 3) });

            var result = mailbox.Engine().Search(new SearchMessagesArgs { Scope = "all_mail" }, None);

            Assert.Equal(new[] { "keep" }, Subjects(result));
            Assert.Equal(1, result.TotalMatches);
        }

        [Fact]
        public void Search_ProjectsTheMessage()
        {
            var ids = new IdResolver();
            var mailbox = new FakeMailbox();
            mailbox.Add("Clients", store: "shared-store", messages: new[] { Mail("Hello", 1, preview: "line one\r\nline two") });

            var message = Assert.Single(mailbox.Engine(ids).Search(new SearchMessagesArgs(), None).Messages);

            Assert.Equal("Alice", message.From);
            Assert.Equal(new[] { "bob@example.com", "carol@example.com" }, message.To);
            Assert.Equal(new DateTime(2026, 5, 2), message.ReceivedAt.LocalDateTime);
            Assert.True(message.HasAttachments);
            Assert.Equal("Clients", message.FolderName);
            Assert.Equal("line one line two", message.Snippet);
            MailItemId id;
            Assert.True(ids.TryResolve(message.Id, out id));
            Assert.Equal("msg-Hello", id.EntryId);
            Assert.Equal("shared-store", id.StoreId);
        }

        // ---------- scope ----------

        [Fact]
        public void ExplicitFolder_CoversItsSubfolders_ForEveryOperation()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Clients", messages: new[] { Mail("parent", 1) });
            mailbox.Add("Smith", "Clients", messages: new[] { Mail("child", 2) });
            mailbox.Add("Other", messages: new[] { Mail("elsewhere", 3) });
            var ids = new IdResolver();
            var folderId = ids.Shorten("folder-Clients", "store-1");
            var engine = mailbox.Engine(ids);

            var search = engine.Search(new SearchMessagesArgs { FolderId = folderId }, None);
            var count = engine.Count(new SearchMessagesArgs { FolderId = folderId }, None);
            var byFolder = engine.Aggregate(new AggregateMessagesArgs { FolderId = folderId, GroupBy = new[] { "folder" } }, None);

            Assert.Equal(new[] { "child", "parent" }, Subjects(search));
            Assert.Equal(2, search.TotalMatches);
            Assert.Equal(2, count.Count);
            Assert.Equal(2, byFolder.Total);
        }

        [Fact]
        public void ExplicitFolder_IsSearchedEvenIfMailboxWideSearchesSkipIt()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Deleted Items", messages: new[] { Mail("gone", 1) });
            var ids = new IdResolver();

            var result = mailbox.Engine(ids).Search(
                new SearchMessagesArgs { FolderId = ids.Shorten("folder-Deleted Items", "store-1") }, None);

            Assert.Equal(new[] { "gone" }, Subjects(result));
        }

        [Fact]
        public void ClientFoldersNamedLikeSystemFolders_AreSearched()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Smith", messages: new[] { Mail("matter", 1) });
            mailbox.Add("Drafts", "Smith", messages: new[] { Mail("lease draft", 2) });
            mailbox.Add("Conflicts", "Smith", messages: new[] { Mail("conflict check", 3) });
            mailbox.Add("Files", messages: new[] { Mail("filed", 4) });
            mailbox.Add("Sync Issues", messages: new[] { Mail("sync log", 5) });
            mailbox.Add("Server Failures", "Sync Issues", messages: new[] { Mail("sync failure", 6) });
            var ids = new IdResolver();
            var engine = mailbox.Engine(ids);

            var everywhere = engine.Search(new SearchMessagesArgs(), None);
            var smith = engine.Search(new SearchMessagesArgs { FolderId = ids.Shorten("folder-Smith", "store-1") }, None);

            Assert.Equal(new[] { "filed", "conflict check", "lease draft", "matter" }, Subjects(everywhere));
            Assert.Equal(new[] { "conflict check", "lease draft", "matter" }, Subjects(smith));
        }

        [Theory]
        [InlineData(false)] // never handed out
        [InlineData(true)]  // handed out, since deleted
        public void ExplicitFolder_ThatCannotBeOpened_IsAnErrorNotZero(bool known)
        {
            var ids = new IdResolver();
            var folderId = known ? ids.Shorten("folder-gone", "store-1") : "made-up";
            var engine = new FakeMailbox().Engine(ids);

            Assert.Equal("folder_not_found", Assert.Throws<MailAccessException>(
                () => engine.Search(new SearchMessagesArgs { FolderId = folderId }, None)).Code);
            Assert.Equal("folder_not_found", Assert.Throws<MailAccessException>(
                () => engine.Count(new SearchMessagesArgs { FolderId = folderId }, None)).Code);
        }

        [Fact]
        public void CurrentFolder_ExcludesSubfoldersAndTheRest()
        {
            var mailbox = new FakeMailbox { Current = "Inbox" };
            mailbox.Add("Inbox", messages: new[] { Mail("here", 1) });
            mailbox.Add("Sub", "Inbox", messages: new[] { Mail("below", 2) });

            var result = mailbox.Engine().Search(new SearchMessagesArgs { Scope = "current_folder" }, None);

            Assert.Equal(new[] { "here" }, Subjects(result));
            Assert.Equal(0, mailbox.Walks);
        }

        [Fact]
        public void EveryOperation_CoversMoreThan200FoldersAndDeepOnes()
        {
            var mailbox = new FakeMailbox();
            string parent = null;
            for (var depth = 0; depth < 10; depth++) parent = mailbox.Add("Level" + depth, parent).Info.Name;
            for (var i = 0; i < 250; i++) mailbox.Add("F" + i);
            mailbox.Folders.Single(f => f.Info.Name == "Level9").Messages.Add(Mail("deep", 1));
            mailbox.Folders.Last().Messages.Add(Mail("last", 2));
            var engine = mailbox.Engine();

            Assert.Equal(new[] { "last", "deep" }, Subjects(engine.Search(new SearchMessagesArgs(), None)));
            Assert.Equal(2, engine.Count(new SearchMessagesArgs(), None).Count);
            Assert.Equal(2, engine.Aggregate(new AggregateMessagesArgs(), None).Total);
        }

        // ---------- partial results are said to be partial ----------

        [Fact]
        public void UnreadableFolder_IsReported_AndTheRestStillSearched()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("found", 1) });
            mailbox.Add("Shared").OpenFails = new COMException("offline");
            var engine = mailbox.Engine();

            var search = engine.Search(new SearchMessagesArgs(), None);
            var count = engine.Count(new SearchMessagesArgs(), None);
            var aggregate = engine.Aggregate(new AggregateMessagesArgs(), None);

            Assert.Equal(new[] { "found" }, Subjects(search));
            Assert.True(search.Truncated);
            Assert.All(new[] { search.Coverage, count.Coverage, aggregate.Coverage }, coverage =>
            {
                Assert.False(coverage.Complete);
                Assert.Equal(new[] { "Shared" }, coverage.UnreadableFolders);
                Assert.Contains("Shared", coverage.Describe());
            });
        }

        [Theory]
        [MemberData(nameof(OutlookFailures))]
        public void FailureWhileReadingRows_MakesTheResultIncomplete(Exception failure)
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("a", 1) }).ReadFails = failure;

            var result = mailbox.Engine().Search(new SearchMessagesArgs(), None);

            Assert.False(result.Coverage.Complete);
            Assert.True(result.Truncated);
            Assert.Equal(0, mailbox.OpenTables);
        }

        // HRESULTs the runtime turns into ordinary .NET exceptions.
        public static IEnumerable<object[]> OutlookFailures() => new[]
        {
            new object[] { new COMException("failed") },
            new object[] { new UnauthorizedAccessException() },
            new object[] { new ArgumentException() },
            new object[] { new OutOfMemoryException() },
        };

        [Fact]
        public void UnreadableMailbox_IsReported()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox");
            mailbox.Broken.Add(new MailFolder { Name = "Shared mailbox", Unreadable = true });

            var count = mailbox.Engine().Count(new SearchMessagesArgs(), None);

            Assert.Equal(0, count.Count);
            Assert.Equal(new[] { "Shared mailbox" }, count.Coverage.UnreadableFolders);
        }

        [Fact]
        public void NoReadableFolderAtAll_IsAnError()
        {
            var mailbox = new FakeMailbox();
            mailbox.Broken.Add(new MailFolder { Name = "Main mailbox", Unreadable = true });

            var error = Assert.Throws<MailAccessException>(() => mailbox.Engine().Count(new SearchMessagesArgs(), None));

            Assert.Equal("mailbox_unavailable", error.Code);
            Assert.Contains("Main mailbox", error.Message);
        }

        [Fact]
        public void Search_StopsAtTheTimeLimit_AndSaysSo()
        {
            var now = new DateTime(2026, 5, 1);
            var mailbox = new FakeMailbox { OnOpen = _ => now += TimeSpan.FromSeconds(25) };
            for (var i = 0; i < 6; i++) mailbox.Add("F" + i, messages: new[] { Mail("m" + i, i) });
            var engine = mailbox.Engine();
            engine.Clock = () => now;

            var limited = engine.Search(new SearchMessagesArgs(), None);
            var exhaustive = engine.Search(new SearchMessagesArgs { Exhaustive = true }, None);

            Assert.True(limited.Coverage.TimedOut);
            Assert.Equal(3, limited.Coverage.FoldersSearched);
            Assert.Contains("3 of 6 folders", limited.Coverage.Describe());
            Assert.True(exhaustive.Coverage.Complete);
            Assert.Equal(6, exhaustive.TotalMatches);
        }

        // ---------- speed ----------

        [Fact]
        public void Search_OpensNoMessages_WhenTheTableHasPreviews()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: Enumerable.Range(0, 30).Select(i => Mail("m" + i, i)).ToArray());

            mailbox.Engine().Search(new SearchMessagesArgs(), None);

            Assert.Equal(0, mailbox.BodiesOpened);
        }

        [Fact]
        public void Search_OpensOnlyReturnedMessagesWithoutAPreview()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("a", 3), Mail("b", 2, preview: null), Mail("c", 1, preview: null) });
            mailbox.Bodies["msg-b"] = "from the body";

            var result = mailbox.Engine().Search(new SearchMessagesArgs { MaxResults = 2 }, None);

            Assert.Equal(1, mailbox.BodiesOpened);
            Assert.Equal("from the body", result.Messages[1].Snippet);
        }

        [Fact]
        public void Search_WithoutSnippets_NeverTouchesBodies()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("a", 1, preview: null) });

            var result = mailbox.Engine().Search(new SearchMessagesArgs { IncludeSnippets = false }, None);

            Assert.Equal("", result.Messages[0].Snippet);
            Assert.Equal(0, mailbox.BodiesOpened);
            Assert.DoesNotContain(MailField.BodyPreview, mailbox.LastFields);
        }

        [Fact]
        public void Search_StartsWithInboxAndSent_AndBarelyReadsOlderFolders()
        {
            var mailbox = new FakeMailbox();
            mailbox.PrimaryNames.Add("Inbox");
            mailbox.PrimaryNames.Add("Sent Items");
            for (var f = 0; f < 10; f++)
                mailbox.Add("Archive" + f, messages: Enumerable.Range(0, 100).Select(i => Mail("a" + f + "-" + i, i)).ToArray());
            mailbox.Add("Inbox", messages: Enumerable.Range(0, 100).Select(i => Mail("i" + i, 500 + i)).ToArray());
            mailbox.Add("Sent Items");

            var result = mailbox.Engine().Search(new SearchMessagesArgs { MaxResults = 25 }, None);

            Assert.Equal(new[] { "Inbox", "Sent Items" }, mailbox.Opened.Take(2));
            Assert.All(result.Messages, m => Assert.Equal("Inbox", m.FolderName));
            Assert.Equal(1100, result.TotalMatches);
            Assert.Equal(25 + 10 * 5, mailbox.RowsRead);
        }

        [Fact]
        public void FolderList_IsReused_UntilItExpiresOrAMailboxIsAdded()
        {
            var now = new DateTime(2026, 5, 1);
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox");
            var cache = new MailFolderCache();
            var first = mailbox.Engine(cache: cache);
            var otherPane = mailbox.Engine(cache: cache);
            first.Clock = otherPane.Clock = () => now;

            first.Search(new SearchMessagesArgs(), None);
            otherPane.Count(new SearchMessagesArgs(), None);
            Assert.Equal(1, mailbox.Walks);

            mailbox.Stores = 2;
            first.Count(new SearchMessagesArgs(), None);
            Assert.Equal(2, mailbox.Walks);

            now += MailFolderCache.Lifetime;
            first.Count(new SearchMessagesArgs(), None);
            Assert.Equal(3, mailbox.Walks);
        }

        [Fact]
        public void NewFolder_IsFoundByTheNextQuestion()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox");
            var engine = mailbox.Engine();
            Assert.Equal(0, engine.Count(new SearchMessagesArgs(), None).Count);

            mailbox.Add("New matter", messages: new[] { Mail("moved", 1) });
            engine.ForgetFolders();

            Assert.Equal(1, engine.Count(new SearchMessagesArgs(), None).Count);
        }

        [Fact]
        public void FolderList_IsReadAfresh_ForExports_AndAfterAFolderFailed()
        {
            var mailbox = new FakeMailbox();
            var folder = mailbox.Add("Inbox");
            var engine = mailbox.Engine();

            engine.Count(new SearchMessagesArgs(), None);
            engine.Search(new SearchMessagesArgs { Exhaustive = true }, None);
            Assert.Equal(2, mailbox.Walks);

            folder.OpenFails = new COMException("deleted");
            engine.Count(new SearchMessagesArgs(), None);
            engine.Count(new SearchMessagesArgs(), None);
            Assert.Equal(3, mailbox.Walks);
        }

        [Fact]
        public void PartialFolderList_IsNotRemembered()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox");
            mailbox.Broken.Add(new MailFolder { Name = "Shared", Unreadable = true });
            var engine = mailbox.Engine();

            engine.Count(new SearchMessagesArgs(), None);
            engine.Count(new SearchMessagesArgs(), None);

            Assert.Equal(2, mailbox.Walks);
        }

        [Fact]
        public void CountAndFolderTotals_ReadNoRows()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("a", 1), Mail("b", 2) });
            var engine = mailbox.Engine();

            Assert.Equal(2, engine.Count(new SearchMessagesArgs(), None).Count);
            Assert.Equal(2, engine.Aggregate(new AggregateMessagesArgs { GroupBy = new[] { "folder" } }, None).Total);

            Assert.Equal(0, mailbox.RowsRead);
        }

        // ---------- aggregate, threads, folders ----------

        [Fact]
        public void Aggregate_TotalCoversTheBucketsTopNLeavesOut()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("a", 1), Mail("b", 1), Mail("c", 2, from: "Bob") });

            var bySender = mailbox.Engine().Aggregate(new AggregateMessagesArgs { TopN = 1 }, None);
            var byDay = mailbox.Engine().Aggregate(new AggregateMessagesArgs { GroupBy = new[] { "day" } }, None);

            var top = Assert.Single(bySender.Groups["sender"]);
            Assert.Equal("Alice", top.Label);
            Assert.Equal(2, top.Count);
            Assert.Equal(3, bySender.Total);
            Assert.Equal(new[] { 2, 1 }, byDay.Groups["day"].Select(b => b.Count));
        }

        [Fact]
        public void Aggregate_CountsEveryGroupInOnePass()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("a", 1), Mail("b", 1), Mail("c", 2, from: "Bob") });
            mailbox.Add("Clients", messages: new[] { Mail("d", 2, from: "Bob") });

            var result = mailbox.Engine().Aggregate(new AggregateMessagesArgs { GroupBy = new[] { "sender", "day", "folder" } }, None);

            Assert.Equal(new[] { "Inbox", "Clients" }, mailbox.Opened);
            Assert.Equal(4, result.Total);
            Assert.Equal(new[] { 2, 2 }, result.Groups["sender"].Select(b => b.Count));
            Assert.Equal(new[] { 2, 2 }, result.Groups["day"].Select(b => b.Count));
            Assert.Equal(new[] { "Inbox:3", "Clients:1" }, result.Groups["folder"].Select(b => b.Label + ":" + b.Count));
        }

        [Fact]
        public void MyMailbox_LeavesOutSharedMailboxes_AndSystemFolders()
        {
            var mailbox = new FakeMailbox { Stores = 2 };
            mailbox.Add("Inbox", messages: new[] { Mail("mine", 1) });
            mailbox.Add("Junk Email", messages: new[] { Mail("junk", 1) });
            mailbox.Add("Office Inbox", store: "store-2", messages: new[] { Mail("shared", 2) });
            var engine = mailbox.Engine();

            Assert.Equal(new[] { "mine" }, Subjects(engine.Search(new SearchMessagesArgs { Scope = "my_mailbox" }, None)));
            Assert.Equal(1, engine.Count(new SearchMessagesArgs { Scope = "my_mailbox" }, None).Count);
            Assert.Equal(1, engine.Aggregate(new AggregateMessagesArgs { Scope = "my_mailbox" }, None).Total);
            Assert.Equal(0, mailbox.Walks);
            Assert.Equal(2, engine.Count(new SearchMessagesArgs(), None).Count);
        }

        [Fact]
        public void RecentThreads_GroupsByConversation_WithoutOpeningMessages()
        {
            var mailbox = new FakeMailbox();
            mailbox.PrimaryNames.Add("Inbox");
            mailbox.PrimaryNames.Add("Sent Items");
            var one = new byte[] { 1 };
            mailbox.Add("Inbox", messages: new[]
            {
                new Message { Subject = "Lease", Received = new DateTime(2026, 5, 1), Conversation = one },
                new Message { Subject = "Lease", Received = new DateTime(2026, 5, 9), Conversation = new byte[] { 2 } },
            });
            mailbox.Add("Sent Items", messages: new[]
            {
                new Message { Subject = "Lease", Received = new DateTime(2026, 5, 3), Conversation = one, Preview = "my reply" },
            });

            var threads = mailbox.Engine().RecentThreads("Alice", 5, None).Threads;

            Assert.Equal(2, threads.Count);
            Assert.Equal(1, threads[0].MessageCount);
            Assert.Equal(2, threads[1].MessageCount);
            Assert.Equal("my reply", threads[1].Snippet);
            Assert.Equal(new DateTime(2026, 5, 3), threads[1].LastMessageAt.LocalDateTime);
            Assert.Equal(0, mailbox.BodiesOpened);
        }

        [Fact]
        public void RecentThreads_AreTheNewest_EvenWhenTheStoreCannotSort()
        {
            var mailbox = new FakeMailbox();
            mailbox.PrimaryNames.Add("Inbox");
            var inbox = mailbox.Add("Inbox", messages: Enumerable.Range(0, 300).Select(i => Mail("m" + i, i)).ToArray());
            inbox.CannotSort = true;

            Assert.Equal("m299", mailbox.Engine().RecentThreads("Alice", 1, None).Threads.Single().ThreadTopic);
        }

        [Fact]
        public void ListFolders_ReturnsTheTreeWithCounts()
        {
            var ids = new IdResolver();
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { Mail("a", 1) });
            mailbox.Add("Sub", "Inbox");

            var folders = mailbox.Engine(ids).ListFolders(None).Folders;

            Assert.Equal(new[] { "Inbox", "Sub" }, folders.Select(f => f.Name));
            Assert.Equal(new[] { 1, 0 }, folders.Select(f => f.ItemCount));
            Assert.Null(folders[0].ParentId);
            Assert.Equal(folders[0].Id, folders[1].ParentId);
            Assert.Equal("folder-Inbox", ids.Resolve(folders[0].Id));
        }

        [Fact]
        public void ListFolders_ALongList_ShowsEveryMailbox_AndIsNotPassedOffAsAll()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Clients");
            for (var i = 0; i < 250; i++) mailbox.Add("Client" + i, "Clients");
            mailbox.Add("Shared Inbox", store: "store-2");
            mailbox.Add("Calendar", mail: false);

            var result = mailbox.Engine().ListFolders(None);

            Assert.Equal(200, result.Folders.Count);
            Assert.Equal(252, result.Total);
            Assert.Equal(new[] { "Clients", "Shared Inbox" }, result.Folders.Take(2).Select(f => f.Name));
        }

        [Fact]
        public void ListFolders_ReportsAMailboxItCouldNotOpen()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox");
            mailbox.Broken.Add(new MailFolder { Name = "Shared", Unreadable = true });

            Assert.Equal(new[] { "Shared" }, mailbox.Engine().ListFolders(None).Coverage.UnreadableFolders);
        }

        // ---------- recipients ----------

        [Fact]
        public void RecipientGivenAsAnAddress_IsNeverCalledComplete()
        {
            var mailbox = new FakeMailbox();
            mailbox.PrimaryNames.Add("Inbox");
            mailbox.Add("Inbox");
            var engine = mailbox.Engine();

            foreach (var to in new[] { "bob@example.com", "Bob" })
            {
                var complete = to == "Bob";
                Assert.Equal(complete, engine.Search(new SearchMessagesArgs { To = to }, None).Coverage.Complete);
                Assert.Equal(complete, engine.Count(new SearchMessagesArgs { To = to }, None).Coverage.Complete);
                Assert.Equal(complete, engine.RecentThreads(to, 5, None).Coverage.Complete);
            }
            Assert.Equal(1, mailbox.Walks);
        }

        [Fact]
        public void LongRecipientListsAndSubjects_AreReadInFull()
        {
            var full = string.Join("; ", Enumerable.Range(0, 40).Select(i => "Person " + i));
            var mailbox = new FakeMailbox();
            var inbox = mailbox.Add("Inbox", messages: new[] { Mail("short", 1), Mail(new string('s', 255), 2) });
            inbox.Messages[1].To = full.Substring(0, 255);
            mailbox.FullTexts[MailField.To] = full;
            mailbox.FullTexts[MailField.Subject] = new string('s', 300);

            var messages = mailbox.Engine().Search(new SearchMessagesArgs { IncludeSnippets = false }, None).Messages;

            Assert.Equal(40, messages[0].To.Count);
            Assert.Equal(300, messages[0].Subject.Length);
            Assert.Equal(2, mailbox.BodiesOpened);
        }

        [Fact]
        public void LongRecipientList_ThatCannotBeReadInFull_ShowsItIsCut()
        {
            var mailbox = new FakeMailbox();
            mailbox.Add("Inbox", messages: new[] { new Message { Subject = "a", To = new string('x', 255) } });

            var message = Assert.Single(mailbox.Engine().Search(new SearchMessagesArgs(), None).Messages);

            Assert.EndsWith("x...", Assert.Single(message.To));
        }

        // ---------- stop ----------

        [Fact]
        public void Stop_EndsTheScan_AndReleasesTheOpenFolder()
        {
            using (var stop = new CancellationTokenSource())
            {
                var mailbox = new FakeMailbox();
                for (var i = 0; i < 5; i++) mailbox.Add("F" + i, messages: new[] { Mail("m" + i, i) });
                mailbox.OnOpen = folder => { if (folder.Name == "F1") stop.Cancel(); };

                Assert.ThrowsAny<OperationCanceledException>(
                    () => mailbox.Engine().Search(new SearchMessagesArgs(), stop.Token));

                Assert.Equal(new[] { "F0", "F1" }, mailbox.Opened);
                Assert.Equal(0, mailbox.OpenTables);
            }
        }
    }
}
