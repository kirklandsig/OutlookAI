using OutlookAI.Services.Tools;
using Xunit;

namespace OutlookAI.Tests.Services.Tools
{
    public class FolderClassifierTests
    {
        private readonly IFolderClassifier _classifier = new FolderClassifier();

        [Theory]
        [InlineData("Deleted Items")]
        [InlineData("Junk E-mail")]      // real Outlook name, with hyphen
        [InlineData("Junk Email")]       // older variant
        [InlineData("JUNK E-MAIL")]
        [InlineData("Drafts")]
        [InlineData("Outbox")]
        [InlineData("Sync Issues")]
        [InlineData("Sync Issues (This computer only)")]
        [InlineData("RSS Feeds")]
        [InlineData("RSS Subscriptions")]
        [InlineData("Conversation Action Settings")]
        [InlineData("Conversation History")]
        [InlineData("Quick Step Settings")]
        [InlineData("Yammer Root")]
        public void SystemNames_CountOnlyDirectlyUnderTheMailbox(string name)
        {
            Assert.True(_classifier.IsSystemFolder(name, "Mailbox", 1));
            Assert.False(_classifier.IsSystemFolder(name, "Smith", 2));
        }

        [Theory]
        [InlineData("Conflicts")]
        [InlineData("Local Failures")]
        [InlineData("Server Failures")]
        public void SyncFolders_CountOnlyUnderSyncIssues(string name)
        {
            Assert.True(_classifier.IsSystemFolder(name, "Sync Issues", 2));
            Assert.True(_classifier.IsSystemFolder(name, "Sync Issues (This computer only)", 2));
            Assert.False(_classifier.IsSystemFolder(name, "Mailbox", 1));
            Assert.False(_classifier.IsSystemFolder(name, "Clients", 2));
        }

        [Theory]
        [InlineData("Inbox")]
        [InlineData("Sent Items")]
        [InlineData("Projects")]
        [InlineData("Files")]
        [InlineData("Feeds")]
        [InlineData("")]
        [InlineData(null)]
        public void UserFolders_AreNeverSystemFolders(string name)
        {
            Assert.False(_classifier.IsSystemFolder(name, "Mailbox", 1));
        }
    }
}
