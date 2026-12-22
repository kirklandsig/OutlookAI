using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using OutlookAI.Services;
using OutlookAI.Services.Chat;

namespace OutlookAI.TaskPane.InboxCopilot
{
    /// <summary>What a reply is written from.</summary>
    internal sealed class ReplySource
    {
        public string Subject;
        public string Sender;
        public string Body;
        public string Instructions;
        public bool ToAll;
        public string ReasoningEffort;
    }

    /// <summary>The Outlook window the replies are for. UI thread only.</summary>
    internal interface IReplyWindow
    {
        /// <summary>Identifies the selected email; null unless it is one received email.</summary>
        string SelectedEmail();
        /// <summary>Who a reply to the selected email goes to; "" when that isn't one person.</summary>
        string ReplyGoesTo();
        ReplySource ReadSelectedEmail();
        /// <summary>The recipients of the open inline reply to the selected email, or 0 without one.</summary>
        int OpenReplyRecipients();
        /// <summary>Adds the text to the open reply to the selected email, or opens a new one.</summary>
        void Write(string text, bool toAll);
    }

    /// <summary>
    /// Dictation, "Reply with AI" and "Insert into reply" of the Inbox Copilot.
    /// Text only ever goes to the email it was written for.
    /// </summary>
    internal sealed class ReplyActions : IDisposable
    {
        private const int MaxBodyChars = 24000;
        private static readonly TimeSpan TimeLimit = TimeSpan.FromMinutes(2);

        private sealed class Request
        {
            public string Email;
            public string Instructions;
            public string ReasoningEffort;
            public bool ToAll;
        }

        /// <summary>The selection a chat answer started from.</summary>
        internal sealed class AnswerStart
        {
            public string Email;
            public string ReplyGoesTo;
            public int Selections;
            /// <summary>Earlier questions in this chat were asked with another email selected.</summary>
            public bool MixedChat;
        }

        private sealed class Answer
        {
            public string Email;
            public string Text;
            public bool MixedChat;
        }

        private readonly IReplyWindow _window;
        private readonly Func<DictationRecorder> _record;
        private readonly Func<byte[], CancellationToken, Task<string>> _transcribe;
        private readonly Func<ReplySource, CancellationToken, Task<string>> _draft;
        private readonly Func<string, string, string, Task> _status;
        private readonly Func<Action, Task> _onUi;

        private readonly Dictionary<string, Answer> _answers = new Dictionary<string, Answer>();
        private readonly HashSet<string> _askedAbout = new HashSet<string>();
        private CancellationTokenSource _cts;
        private DictationRecorder _recorder;
        private Request _afterRecording;
        private bool _hidden;
        private string _selected;
        private int _selections;

        public ReplyActions(IReplyWindow window, Func<DictationRecorder> record,
            Func<byte[], CancellationToken, Task<string>> transcribe,
            Func<ReplySource, CancellationToken, Task<string>> draft,
            Func<string, string, string, Task> status, Func<Action, Task> onUi)
        {
            _window = window;
            _record = record;
            _transcribe = transcribe;
            _draft = draft;
            _status = status;
            _onUi = onUi;
        }

        /// <summary>Recording, transcribing or writing a reply.</summary>
        public bool Busy => _cts != null;

        /// <summary>"dictate", "replyAi" or "replyAllAi", from the UI thread.</summary>
        public async Task RunAsync(string action, string instructions, string reasoningEffort)
        {
            var request = action == "dictate" ? null : new Request
            {
                Email = SelectedEmail(),
                Instructions = (instructions ?? "").Trim(),
                ReasoningEffort = reasoningEffort,
                ToAll = action == "replyAllAi"
            };
            if (_recorder != null)
            {
                // The button that ends a recording also says what happens to it.
                _afterRecording = request;
                _recorder.Stop();
                return;
            }
            if (Busy) return;

            _hidden = false;
            var cts = _cts = new CancellationTokenSource();
            string end = "idle", message = null;
            try
            {
                if (request == null)
                {
                    var recordedFor = SelectedEmail();
                    var words = await DictateAsync(cts).ConfigureAwait(false);
                    request = _afterRecording;
                    string selected = null;
                    await _onUi(() => selected = SelectedEmail()).ConfigureAwait(false);
                    bool switched = selected != recordedFor || (request != null && request.Email != recordedFor);
                    // The words are the user's either way: they always reach the text box.
                    await _status(request == null || switched ? "idle" : "busy", "Dictation ready.", words).ConfigureAwait(false);
                    if (switched)
                        throw new InvalidOperationException("You switched emails while dictating. Check the text before you use it here.");
                    if (request == null) return;
                    request.Instructions = (request.Instructions + " " + words).Trim();
                }
                cts.CancelAfter(TimeLimit);
                message = await ReplyAsync(request, cts.Token).ConfigureAwait(false);
                end = "done";
            }
            catch (OperationCanceledException)
            {
                message = _hidden ? "Stopped because the panel was closed. Nothing was kept or sent."
                    : "Cancelled or timed out. Nothing sent.";
            }
            catch (Exception ex)
            {
                message = ex.Message;
            }
            finally
            {
                await EndAsync(cts, end, message).ConfigureAwait(false);
            }
        }

        // In one step on the UI thread: a click in between would start a
        // recording and then have this run's status shown over it.
        private async Task EndAsync(CancellationTokenSource cts, string end, string message)
        {
            Task shown = null;
            await _onUi(() =>
            {
                _recorder = null;
                _afterRecording = null;
                _cts = null;
                cts.Dispose();
                if (message != null) shown = _status(end, message, "");
            }).ConfigureAwait(false);
            if (shown != null) await shown.ConfigureAwait(false);
        }

        private async Task<string> DictateAsync(CancellationTokenSource cts)
        {
            var recorder = _recorder = _record();
            await _status("recording", "Listening… Stop to edit, or choose a reply. Max 2 min.", "").ConfigureAwait(false);
            var audio = await recorder.Completion.ConfigureAwait(false);
            _recorder = null;
            await _status("busy", "Transcribing…", "").ConfigureAwait(false);
            cts.CancelAfter(TimeLimit);
            return await _transcribe(audio, cts.Token).ConfigureAwait(false);
        }

        private async Task<string> ReplyAsync(Request request, CancellationToken ct)
        {
            ReplySource source = null;
            await _onUi(() =>
            {
                if (request.Email == null) throw new InvalidOperationException("Select one received email to reply to.");
                RequireSelected(request.Email);
                source = _window.ReadSelectedEmail();
                if (source.Body.Length > MaxBodyChars)
                    source.Body = source.Body.Substring(0, char.IsHighSurrogate(source.Body[MaxBodyChars - 1]) ? MaxBodyChars - 1 : MaxBodyChars);
                source.Instructions = request.Instructions;
                source.ReasoningEffort = request.ReasoningEffort;
                // An open reply keeps its recipients, whichever button was pressed.
                var recipients = _window.OpenReplyRecipients();
                source.ToAll = recipients == 0 ? request.ToAll : recipients > 1;
            }).ConfigureAwait(false);

            await _status("busy", source.ToAll ? "Writing a reply to all…" : "Writing a reply…", "").ConfigureAwait(false);
            var text = await _draft(source, ct).ConfigureAwait(false);
            if (string.IsNullOrWhiteSpace(text))
                throw new InvalidOperationException("No reply was written. Please try again.");

            string message = null;
            await _onUi(() =>
            {
                ct.ThrowIfCancellationRequested();
                RequireSelected(request.Email);
                message = Write(text, source.ToAll);
            }).ConfigureAwait(false);
            return message;
        }

        private string Write(string text, bool toAll)
        {
            bool intoOpenReply = _window.OpenReplyRecipients() > 0;
            _window.Write(text, toAll);
            return intoOpenReply ? "Added to your open reply. Recipients unchanged. Nothing sent."
                : "Reply opened for review. Nothing sent.";
        }

        private void RequireSelected(string email)
        {
            if (SelectedEmail() != email)
                throw new InvalidOperationException("You switched to another email, so nothing was inserted. Select the first one and try again.");
        }

        // -- Chat answers -------------------------------------------------

        /// <summary>Call before the chat reads the selection.</summary>
        public AnswerStart BeginAnswer()
        {
            OnSelectionChanged();
            _askedAbout.Add(_selected ?? "");
            string to = "";
            try { to = _window.ReplyGoesTo(); }
            catch (Exception) { /* only a label */ }
            return new AnswerStart { Email = _selected, ReplyGoesTo = to, Selections = _selections, MixedChat = _askedAbout.Count > 1 };
        }

        /// <summary>
        /// True when the answer can be inserted: one email was selected the
        /// whole time. The chat reads the live selection while it works, so
        /// after A, B, A the answer may be about B.
        /// </summary>
        public bool KeepAnswer(AnswerStart start, string id, string text)
        {
            OnSelectionChanged();
            if (start.Email == null || start.Selections != _selections || string.IsNullOrWhiteSpace(text)) return false;
            _answers[id] = new Answer { Email = start.Email, Text = MarkdownText.ToPlain(text), MixedChat = start.MixedChat };
            return true;
        }

        /// <summary>The status to show, or null when there is nothing to insert.</summary>
        public string InsertAnswer(string id)
        {
            if (Busy || id == null || !_answers.TryGetValue(id, out var answer)) return null;
            if (SelectedEmail() != answer.Email)
                throw new InvalidOperationException("Select the email this answer was written for, then insert it.");
            var message = Write(answer.Text, toAll: false);
            _answers.Remove(id);
            return answer.MixedChat ? message + " This chat was also about other emails, so check the text." : message;
        }

        public void ForgetAnswers()
        {
            _answers.Clear();
            _askedAbout.Clear();
        }

        public void OnSelectionChanged()
        {
            var selected = SelectedEmail();
            if (selected == _selected) return;
            _selected = selected;
            _selections++;
        }

        private string SelectedEmail()
        {
            try { return _window.SelectedEmail(); }
            catch (Exception) { return null; }
        }

        // -- Ending early -------------------------------------------------

        public void Stop()
        {
            _recorder?.Cancel();
            try { _cts?.Cancel(); }
            catch (ObjectDisposedException) { }
        }

        /// <summary>Nothing keeps recording or writing behind a hidden pane.</summary>
        public void OnHidden()
        {
            if (!Busy) return;
            _hidden = true;
            Stop();
        }

        public void Dispose() => Stop();
    }
}
