using OutlookAI.TaskPane.InboxCopilot;
using Xunit;

namespace OutlookAI.Tests.TaskPane.InboxCopilot
{
    public class QuickActionChipTests
    {
        [Fact]
        public void NoSelection_ReturnsThreeStaticChips()
        {
            var chips = QuickActionChip.ComputeChipsForSelectionCount(0);
            Assert.Equal(3, chips.Count);
            Assert.Contains(chips, c => c.Label == "What needs my attention?");
            Assert.Contains(chips, c => c.Label == "Summarize unread");
            Assert.Contains(chips, c => c.Label == "Today's emails");
        }

        [Fact]
        public void SingleSelection_AddsSingleSelectionChips()
        {
            var chips = QuickActionChip.ComputeChipsForSelectionCount(1);
            Assert.Equal(5, chips.Count);
            Assert.Contains(chips, c => c.Label == "Summarize this thread");
            Assert.Contains(chips, c => c.Label == "Draft a reply" && c.Action == "replyAi");
            Assert.Single(chips, c => c.Action != null);
            // Static three still present:
            Assert.Contains(chips, c => c.Label == "Today's emails");
        }

        [Fact]
        public void MultiSelection_AddsMultiSelectionChips()
        {
            var chips = QuickActionChip.ComputeChipsForSelectionCount(3);
            Assert.Equal(5, chips.Count);
            Assert.Contains(chips, c => c.Label == "Summarize all selected");
            Assert.Contains(chips, c => c.Label == "Triage selected");
            Assert.Contains(chips, c => c.Label == "What needs my attention?");
            Assert.DoesNotContain(chips, c => c.Label == "Summarize this thread");
            Assert.DoesNotContain(chips, c => c.Label == "Draft a reply");
        }

        [Fact]
        public void InsertionRequiresSameSelectionAndSameEditorSession()
        {
            var draft = new object();
            Assert.True(InboxCopilotController.SameReplyTarget("A", "A", draft, draft));
            Assert.True(InboxCopilotController.SameReplyTarget("A", "A", null, null));
            Assert.False(InboxCopilotController.SameReplyTarget("A", "B", draft, draft));
            Assert.False(InboxCopilotController.SameReplyTarget("A", "A", draft, new object()));
            Assert.False(InboxCopilotController.SameReplyTarget("A", "A", draft, null));
            Assert.False(InboxCopilotController.SameReplyTarget("A", "A", null, draft));
            Assert.False(InboxCopilotController.SameReplyTarget(null, null, null, null));
        }

        [Fact]
        public void InsertAtStart_PrependsToExistingDraftWithoutReplacingIt()
        {
            var document = new DraftDocument();
            InboxCopilotController.InsertAtStart(document, "Hi Alex,\r\n\r\nConfirmed.\n");
            Assert.Equal("Hi Alex,\r\rConfirmed.\r\rExisting text\rSignature\rOriginal", document.Body);
        }

        public sealed class DraftDocument
        {
            public string Body = "Existing text\rSignature\rOriginal";
            public DraftDocument Range(int start, int end)
            {
                Assert.Equal(0, start);
                Assert.Equal(0, end);
                return this;
            }
            public void InsertBefore(string text) => Body = text + Body;
        }

        [Fact]
        public void Prompts_AreNotEmpty()
        {
            foreach (var n in new[] { 0, 1, 5 })
            {
                var chips = QuickActionChip.ComputeChipsForSelectionCount(n);
                Assert.All(chips, c => Assert.False(string.IsNullOrWhiteSpace(c.Prompt)));
                Assert.All(chips, c => Assert.False(string.IsNullOrWhiteSpace(c.Label)));
            }
        }
    }
}
