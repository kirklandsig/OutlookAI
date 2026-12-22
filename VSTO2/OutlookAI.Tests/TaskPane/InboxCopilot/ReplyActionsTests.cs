using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using OutlookAI.Services;
using OutlookAI.TaskPane.InboxCopilot;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests.TaskPane.InboxCopilot
{
    public class ReplyActionsTests
    {
        private sealed class FakeWindow : IReplyWindow
        {
            public string Selected = "A";
            public int OpenRecipients;
            public string Body = "Can you come on Tuesday?";
            public readonly List<string> Written = new List<string>();

            public string SelectedEmail() => Selected;
            public string ReplyGoesTo() => "Writer of " + Selected;
            public ReplySource ReadSelectedEmail() => new ReplySource { Subject = "About " + Selected, Sender = "Alice", Body = Body };
            public int OpenReplyRecipients() => OpenRecipients;
            public void Write(string text, bool toAll) => Written.Add(Selected + (toAll ? " all: " : ": ") + text);
        }

        private readonly FakeWindow _window = new FakeWindow();
        private readonly FakeMicrophone _mic = new FakeMicrophone();
        private readonly List<string> _statuses = new List<string>();
        private readonly List<ReplySource> _drafted = new List<ReplySource>();
        private readonly TaskCompletionSource<string> _words = new TaskCompletionSource<string>();
        private readonly TaskCompletionSource<string> _reply = new TaskCompletionSource<string>();
        private readonly ReplyActions _actions;

        public ReplyActionsTests()
        {
            _actions = new ReplyActions(_window, () => DictationRecorder.Start(_mic),
                (pcm, ct) => Cancellable(_words.Task, ct),
                (source, ct) => { _drafted.Add(source); return Cancellable(_reply.Task, ct); },
                (state, message, words) =>
                {
                    lock (_statuses) _statuses.Add(state + "|" + message + "|" + words);
                    return Task.CompletedTask;
                },
                action => { action(); return Task.CompletedTask; });
        }

        private static async Task<string> Cancellable(Task<string> task, CancellationToken ct)
        {
            await Task.WhenAny(task, Task.Delay(Timeout.Infinite, ct));
            ct.ThrowIfCancellationRequested();
            return await task;
        }

        private string LastStatus { get { lock (_statuses) return _statuses.Last(); } }

        private static async Task Ends(Task task)
        {
            Assert.Same(task, await Task.WhenAny(task, Task.Delay(10000)));
            await task;
        }

        private async Task UntilStatus(string part)
        {
            for (int i = 0; i < 500; i++)
            {
                lock (_statuses) if (_statuses.Any(s => s.Contains(part))) return;
                await Task.Delay(10);
            }
            Assert.Fail("no status with: " + part);
        }

        [Theory]
        [InlineData("replyAi", "A: Yes, Tuesday.")]
        [InlineData("replyAllAi", "A all: Yes, Tuesday.")]
        public async Task Reply_IsWrittenForTheSelectedEmail(string action, string written)
        {
            _reply.SetResult("Yes, Tuesday.");
            await Ends(_actions.RunAsync(action, " say yes ", "High"));

            Assert.Equal(written, Assert.Single(_window.Written));
            var source = Assert.Single(_drafted);
            Assert.Equal("say yes", source.Instructions);
            Assert.Equal("High", source.ReasoningEffort);
            Assert.StartsWith("done|Reply opened", LastStatus);
            Assert.False(_actions.Busy);
        }

        [Fact]
        public async Task Reply_WhenAnotherEmailIsSelectedMeanwhile_WritesNothing()
        {
            var run = _actions.RunAsync("replyAi", "say yes", null);
            _window.Selected = "B";
            _reply.SetResult("Yes, Tuesday.");
            await Ends(run);

            Assert.Empty(_window.Written);
            Assert.Contains("switched to another email", LastStatus);
        }

        [Fact]
        public async Task Reply_WithAnOpenReply_FollowsItsRecipients()
        {
            _window.OpenRecipients = 3;
            _reply.SetResult("Yes, Tuesday.");
            await Ends(_actions.RunAsync("replyAi", "", null));

            Assert.True(_drafted.Single().ToAll);
            Assert.Contains("Added to your open reply", LastStatus);
        }

        [Fact]
        public async Task Reply_WithoutOneSelectedEmail_AsksForOne()
        {
            _window.Selected = null;
            await Ends(_actions.RunAsync("replyAi", "say yes", null));

            Assert.Empty(_drafted);
            Assert.Contains("Select one received email", LastStatus);
        }

        [Fact]
        public async Task Reply_CutsALongEmailBetweenCharacters()
        {
            _window.Body = new string('x', 23999) + "\U0001F600 and more";
            _reply.SetResult("ok");
            await Ends(_actions.RunAsync("replyAi", "", null));
            Assert.Equal(new string('x', 23999), _drafted.Single().Body);
        }

        [Fact]
        public async Task Dictation_PutsTheWordsInTheTextBox()
        {
            var run = _actions.RunAsync("dictate", "", null);
            Assert.True(_mic.Recording);
            Assert.True(_actions.Busy);
            await _actions.RunAsync("dictate", "", null);
            _mic.ReportStopped();
            _words.SetResult("say yes");
            await Ends(run);

            Assert.Contains(_statuses, s => s == "idle|Dictation ready.|say yes");
            Assert.Empty(_window.Written);
            Assert.False(_actions.Busy);
        }

        [Fact]
        public async Task ReplyWhileRecording_StopsAndWritesTheReply()
        {
            _reply.SetResult("Yes, Tuesday.");
            var run = _actions.RunAsync("dictate", "", null);
            await _actions.RunAsync("replyAllAi", "Politely:", "Low");
            _mic.ReportStopped();
            _words.SetResult("say yes");
            await Ends(run);

            Assert.Equal("Politely: say yes", _drafted.Single().Instructions);
            Assert.Equal("Low", _drafted.Single().ReasoningEffort);
            Assert.Equal("A all: Yes, Tuesday.", Assert.Single(_window.Written));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task SwitchingEmailsWhileDictating_KeepsTheWordsButRepliesToNeither(bool thenReply)
        {
            _reply.SetResult("Yes, Tuesday.");
            var run = _actions.RunAsync("dictate", "", null);
            _window.Selected = "B";
            await _actions.RunAsync(thenReply ? "replyAi" : "dictate", "", null);
            _mic.ReportStopped();
            _words.SetResult("say yes");
            await Ends(run);

            Assert.Contains(_statuses, s => s.EndsWith("|say yes"));
            Assert.Empty(_drafted);
            Assert.Empty(_window.Written);
            Assert.Contains("switched emails while dictating", LastStatus);
        }

        [Fact]
        public async Task HidingThePane_TurnsTheMicrophoneOffAndKeepsNothing()
        {
            var run = _actions.RunAsync("dictate", "", null);
            _mic.Hear(1, 2);
            _actions.OnHidden();

            Assert.False(_mic.Recording);
            await Ends(run);
            Assert.Contains("panel was closed", LastStatus);
            Assert.False(_actions.Busy);
        }

        [Fact]
        public async Task HidingThePane_StopsTheReplyBeingWritten()
        {
            var run = _actions.RunAsync("replyAi", "say yes", null);
            _actions.OnHidden();
            await Ends(run);
            _reply.SetResult("Yes, Tuesday.");

            Assert.Empty(_window.Written);
        }

        [Fact]
        public async Task ANewRecording_WorksAfterOneThatFailed()
        {
            _mic.StartFails = new InvalidOperationException("in use");
            await Ends(_actions.RunAsync("dictate", "", null));
            Assert.Equal("idle|in use|", LastStatus);

            _mic.StartFails = null;
            var run = _actions.RunAsync("dictate", "", null);
            await UntilStatus("Listening");
            Assert.True(_mic.Recording);
            _actions.Stop();
            await Ends(run);
        }

        [Fact]
        public void ChatAnswer_IsInsertedForTheEmailItWasWrittenFor()
        {
            Assert.True(_actions.KeepAnswer(_actions.BeginAnswer(), "asst_1", "Yes, Tuesday."));
            _window.Selected = "B";
            _actions.OnSelectionChanged();
            Assert.Throws<InvalidOperationException>(() => _actions.InsertAnswer("asst_1"));
            Assert.Empty(_window.Written);

            _window.Selected = "A";
            Assert.NotNull(_actions.InsertAnswer("asst_1"));
            Assert.Equal("A: Yes, Tuesday.", Assert.Single(_window.Written));
            Assert.Null(_actions.InsertAnswer("asst_1"));
        }

        [Fact]
        public void ChatAnswer_AfterLookingAtAnotherEmail_CannotBeInserted()
        {
            var start = _actions.BeginAnswer();
            _window.Selected = "B";
            _actions.OnSelectionChanged();
            _window.Selected = "A";
            _actions.OnSelectionChanged();

            Assert.False(_actions.KeepAnswer(start, "asst_1", "About B."));
            Assert.Null(_actions.InsertAnswer("asst_1"));
        }

        [Fact]
        public void ChatAnswer_AfterQuestionsAboutAnotherEmail_NamesTheRecipientAndAsksForACheck()
        {
            _actions.KeepAnswer(_actions.BeginAnswer(), "asst_1", "No, sorry. (about A)");
            Assert.DoesNotContain("check the text", _actions.InsertAnswer("asst_1"));

            // "Make it shorter", with B selected: the answer may still be about A.
            _window.Selected = "B";
            var start = _actions.BeginAnswer();
            Assert.Equal("Writer of B", start.ReplyGoesTo);
            _actions.KeepAnswer(start, "asst_2", "No. (about A)");
            Assert.Contains("check the text", _actions.InsertAnswer("asst_2"));

            _actions.ForgetAnswers();
            _actions.KeepAnswer(_actions.BeginAnswer(), "asst_3", "Yes.");
            Assert.DoesNotContain("check the text", _actions.InsertAnswer("asst_3"));
        }

        [Fact]
        public void ChatAnswer_IsInsertedWithoutMarkdown()
        {
            _actions.KeepAnswer(_actions.BeginAnswer(), "asst_1", "Hi **Alice**,\n\nYes.");
            _actions.InsertAnswer("asst_1");
            Assert.Equal("A: Hi Alice,\n\nYes.", Assert.Single(_window.Written));
        }

        [Fact]
        public async Task ANewRecording_CannotStartBeforeTheLastOneShowsItsEnd()
        {
            int microphones = 0, clicks = 0;
            ReplyActions actions = null;
            actions = new ReplyActions(_window, () => { microphones++; return DictationRecorder.Start(new FakeMicrophone { StartFails = new InvalidOperationException("in use") }); },
                (pcm, ct) => _words.Task, (source, ct) => _reply.Task,
                (state, message, words) => Task.CompletedTask,
                action =>
                {
                    // A click that was already waiting on the UI thread.
                    if (clicks++ == 0) _ = actions.RunAsync("dictate", "", null);
                    action();
                    return Task.CompletedTask;
                });
            await Ends(actions.RunAsync("dictate", "", null));
            Assert.True(clicks > 0);
            Assert.Equal(1, microphones);
        }

        [Fact]
        public void ChatAnswer_ReselectingTheSameEmail_StaysInsertable()
        {
            var start = _actions.BeginAnswer();
            _actions.OnSelectionChanged();
            Assert.True(_actions.KeepAnswer(start, "asst_1", "Yes."));
        }

        [Fact]
        public void ChatAnswer_IsGoneAfterClear()
        {
            _actions.KeepAnswer(_actions.BeginAnswer(), "asst_1", "Yes.");
            _actions.ForgetAnswers();
            Assert.Null(_actions.InsertAnswer("asst_1"));
        }

        [Fact]
        public void ADraftAnswersAnEmail_WhenItGoesToItsWriter()
        {
            var alice = new[] { "alice@example.com", "Alice" };
            Assert.True(ExplorerReplyWindow.AnswersTo(new[] { "carol@example.com", "Carol", "ALICE@example.com", "Alice" }, alice));
            // An inline forward looks the same to Outlook, but goes to someone else, or nobody yet.
            Assert.False(ExplorerReplyWindow.AnswersTo(new[] { "bob@example.com", "Bob" }, alice));
            Assert.False(ExplorerReplyWindow.AnswersTo(new string[0], alice));
            Assert.False(ExplorerReplyWindow.AnswersTo(new[] { "", null }, new[] { "", null }));
        }
    }
}
