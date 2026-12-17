using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using NAudio.Wave;
using OutlookAI.Services;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAI.TaskPane.InboxCopilot
{
    public sealed partial class InboxCopilotController
    {
        private WaveInEvent _recording;
        private MemoryStream _audio;
        private readonly object _audioLock = new object();
        private readonly System.Windows.Forms.Timer _limit = new System.Windows.Forms.Timer { Interval = 120000 };
        private string _recordingSelection;
        private object _recordingDraft;
        // Only allow insertion of a completed response for the same selected email.
        private readonly Dictionary<string, (string Key, string Text)> _chatReplies =
            new Dictionary<string, (string, string)>();

        private string SelectionKey()
        {
            var selection = _explorer.Selection;
            if (selection.Count != 1 || !(selection[1] is Outlook.MailItem mail) ||
                !mail.Sent || string.IsNullOrEmpty(mail.EntryID)) return null;
            return _explorer.CurrentFolder.StoreID + ":" + mail.EntryID;
        }

        private void OnVisibilityChanged(object sender, EventArgs e)
        {
            if (_hostContainer.Visible || _isDisposed) return;
            if (_turnInFlight && _inboxAction) _activeCts?.Cancel();
            if (_recording == null) return;
            CancelRecording();
            _ = StatusAsync("idle", "Recording discarded because the panel was hidden.");
        }

        private Task StatusAsync(string state, string message, string transcript = "")
            => RunScript("outlookai.inboxStatus(" + JsString(state) + "," + JsString(message) + "," + JsString(transcript) + ");");

        private void OnLimit(object sender, EventArgs e)
        {
            if (_recording != null) _ = RunInboxActionAsync("dictate", "");
        }

        private void OnSamples(object sender, WaveInEventArgs args)
        {
            lock (_audioLock)
            {
                if (_audio != null && sender == _recording && _audio.Length < RealtimeVoiceService.SampleRate * 2 * 120)
                    _audio.Write(args.Buffer, 0, args.BytesRecorded);
            }
        }

        private void OnRecordingStopped(object sender, StoppedEventArgs args)
        {
            if (sender != _recording || _isDisposed) return;
            CancelRecording();
            _ = StatusAsync("idle", args.Exception?.Message ?? "Recording stopped unexpectedly. Please try again.");
        }

        private void CancelRecording()
        {
            if (!_isDisposed) _limit.Stop();
            _limit.Tick -= OnLimit;
            var recorder = _recording;
            _recording = null;
            _recordingDraft = null;
            if (recorder != null)
            {
                recorder.DataAvailable -= OnSamples;
                recorder.RecordingStopped -= OnRecordingStopped;
                try { recorder.Dispose(); } catch { }
            }
            lock (_audioLock)
            {
                _audio?.Dispose();
                _audio = null;
            }
        }

        private bool _inboxAction;

        private async Task RunInboxActionAsync(string action, string instructions)
        {
            if (_isDisposed || !_isReady || _turnInFlight || !_hostContainer.Visible) return;
            _turnInFlight = true;
            _inboxAction = true;
            _activeCts = new CancellationTokenSource(TimeSpan.FromMinutes(2));
            var ct = _activeCts.Token;
            try
            {
                bool dictate = action == "dictate";
                bool all = action == "replyAllAi";
                if (dictate && _recording == null)
                {
                    _recordingSelection = SelectionKey();
                    _recordingDraft = _explorer.ActiveInlineResponse;
                    _audio = new MemoryStream();
                    _recording = new WaveInEvent {
                        WaveFormat = new WaveFormat(RealtimeVoiceService.SampleRate, 16, 1),
                        BufferMilliseconds = 50
                    };
                    _recording.DataAvailable += OnSamples;
                    _recording.RecordingStopped += OnRecordingStopped;
                    _recording.StartRecording();
                    _limit.Tick += OnLimit;
                    _limit.Start();
                    await StatusAsync("recording", "Listening… Stop to edit or choose a reply. Max 2 min.");
                    return;
                }

                string key = dictate ? null : SelectionKey();
                object inline = dictate ? null : _explorer.ActiveInlineResponse;
                if (_recording != null)
                {
                    bool sameDraft = ReferenceEquals(_recordingDraft, inline);
                    _recording.StopRecording();
                    byte[] bytes;
                    lock (_audioLock) bytes = _audio.ToArray();
                    CancelRecording();
                    if (bytes.Length < RealtimeVoiceService.SampleRate)
                        throw new InvalidOperationException("Recording too short. Please try again.");
                    await StatusAsync("busy", "Transcribing…");
                    string words;
                    using (var stream = new MemoryStream(bytes, false))
                        words = await Globals.ThisAddIn.VoiceService.TranscribeAsync(stream, ct);
                    if (string.IsNullOrWhiteSpace(words))
                        throw new InvalidOperationException("No speech detected. Please try again.");
                    instructions = (instructions.Trim() + " " + words).Trim();
                    await StatusAsync(dictate ? "idle" : "busy", dictate ? "Dictation ready." : "Preparing reply…", words);
                    if (dictate) return;
                    if (_recordingSelection != key || !sameDraft)
                        throw new InvalidOperationException("Selection changed. Check the message and click Reply again.");
                }

                if (key == null || key != SelectionKey())
                    throw new InvalidOperationException("Select one received email to reply.");
                EnsureTarget(key, inline);
                // An already addressed draft owns its recipient list, including any manual edits.
                if (inline is Outlook.MailItem existing)
                    all = existing.Recipients.Count > 1;
                var original = (Outlook.MailItem)_explorer.Selection[1];
                string body = original.Body ?? "";
                if (body.Length > 24000)
                    body = body.Substring(0, char.IsHighSurrogate(body[23999]) ? 23999 : 24000);
                string subject = original.Subject ?? "";
                string sender = original.SenderName ?? "";
                await StatusAsync("busy", all ? "Writing a reply to all…" : "Writing a reply…");
                var answer = await _chat.DraftReplyAsync(subject, sender, body, instructions, all, ct);
                ct.ThrowIfCancellationRequested();
                if (string.IsNullOrWhiteSpace(answer))
                    throw new InvalidOperationException("No reply generated. Please try again.");

                await Globals.ThisAddIn.OutlookMarshaller.RunAsync(() =>
                {
                    ct.ThrowIfCancellationRequested();
                    WriteReply(key, inline, all, answer);
                }, ct);
                await StatusAsync("done", ReplyStatus(inline));
            }
            catch (OperationCanceledException)
            {
                await StatusAsync("idle", "Cancelled or timed out. Nothing sent.");
            }
            catch (Exception ex)
            {
                if (!_isDisposed) CancelRecording();
                await StatusAsync("idle", ex.Message);
            }
            finally
            {
                _activeCts.Dispose();
                _activeCts = null;
                _turnInFlight = false;
                _inboxAction = false;
            }
        }

        private static string ReplyStatus(object inline) => inline == null
            ? "Reply opened for review. Nothing sent."
            : "Inserted in your reply. Recipients unchanged. Nothing sent.";

        private void InsertChatReply(string id)
        {
            if (_turnInFlight || _recording != null || _isDisposed || !_hostContainer.Visible) return;
            if (id == null || !_chatReplies.TryGetValue(id, out var reply)) return;
            try
            {
                var inline = _explorer.ActiveInlineResponse;
                WriteReply(reply.Key, inline, false, reply.Text);
                _chatReplies.Remove(id);
                _ = RunScript("outlookai.replyInserted(" + JsString(id) + ");");
                _ = StatusAsync("idle", ReplyStatus(inline));
            }
            catch (Exception ex) { _ = StatusAsync("idle", ex.Message); }
        }

        internal static bool SameReplyTarget(string key, string currentKey, object draft, object currentDraft)
            => !string.IsNullOrEmpty(key) && key == currentKey && ReferenceEquals(draft, currentDraft);

        private void EnsureTarget(string key, object inline)
        {
            if (_isDisposed || !_hostContainer.Visible ||
                !SameReplyTarget(key, SelectionKey(), inline, _explorer.ActiveInlineResponse))
                throw new InvalidOperationException("The message or draft changed. Nothing inserted. Check your selection.");
        }

        private void WriteReply(string key, object inline, bool all, string text)
        {
            EnsureTarget(key, inline);
            if (inline != null)
            {
                var editor = _explorer.ActiveInlineResponseWordEditor;
                if (!(inline is Outlook.MailItem mail) || mail.Sent || editor == null)
                    throw new InvalidOperationException("The reply editor is not ready. Click in the reply and try again.");
                InsertAtStart(editor, text);
                return;
            }

            var original = (Outlook.MailItem)_explorer.Selection[1];
            var draft = all ? original.ReplyAll() : original.Reply();
            draft.Display(false);
            InsertAtStart(draft.GetInspector.WordEditor, text);
        }

        internal static void InsertAtStart(dynamic document, string text)
        {
            // A collapsed Word range preserves the HTML signature, images and quoted thread.
            var start = document.Range(0, 0);
            start.InsertBefore(text.Trim().Replace("\r\n", "\n").Replace('\n', '\r') + "\r\r");
        }
    }
}
