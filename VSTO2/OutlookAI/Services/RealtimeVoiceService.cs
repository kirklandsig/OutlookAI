using System;
using System.IO;
using System.Net.WebSockets;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services
{
    /// <summary>One manually committed turn of mono PCM16 audio per recording.</summary>
    public sealed class RealtimeVoiceService : IDisposable
    {
        public const string RealtimeBaseUrl = "wss://api.openai.com/v1/realtime";
        public const int SampleRate = 24000;
        private const int AudioChunkBytes = 16 * 1024;
        private readonly CodexAuthService _auth;
        private readonly string _baseUrl;

        public RealtimeVoiceService(CodexAuthService auth) : this(auth, RealtimeBaseUrl) { }

        internal RealtimeVoiceService(CodexAuthService auth, string baseUrl)
        {
            _baseUrl = baseUrl;
            _auth = auth ?? throw new ArgumentNullException(nameof(auth));
        }

        public async Task<string> TranscribeAsync(byte[] pcm, CancellationToken cancellationToken)
        {
            if (pcm.Length < SampleRate) // half a second
                throw new InvalidOperationException("Recording too short. Please try again.");
            var token = await _auth.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);
            using (var ws = new ClientWebSocket())
            using (var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken))
            {
                var ct = timeout.Token;
                ws.Options.SetRequestHeader("Authorization", "Bearer " + token);
                try
                {
                    timeout.CancelAfter(TimeSpan.FromSeconds(20));
                    await ws.ConnectAsync(new Uri(_baseUrl + "?intent=transcription"), ct).ConfigureAwait(false);
                    await SendAsync(ws, SessionUpdate(Config.VoiceModel), ct).ConfigureAwait(false);
                    // Confirm the format and manual turn detection before sending any audio.
                    await WaitForAsync(ws, "session.updated", ct).ConfigureAwait(false);
                    timeout.CancelAfter(TimeSpan.FromSeconds(90));
                    for (var sent = 0; sent < pcm.Length; sent += AudioChunkBytes)
                    {
                        await SendAsync(ws, new JObject {
                            ["type"] = "input_audio_buffer.append",
                            ["audio"] = Convert.ToBase64String(pcm, sent, Math.Min(AudioChunkBytes, pcm.Length - sent))
                        }, ct).ConfigureAwait(false);
                    }
                    await SendAsync(ws, new JObject { ["type"] = "input_audio_buffer.commit" }, ct).ConfigureAwait(false);
                    var result = await WaitForAsync(ws, "conversation.item.input_audio_transcription.completed", ct).ConfigureAwait(false);
                    var words = ((string)result["transcript"] ?? "").Trim();
                    if (words.Length == 0) throw new InvalidOperationException("No speech detected. Please try again.");
                    return words;
                }
                catch (Exception) when (ct.IsCancellationRequested)
                {
                    // .NET Framework reports a cancelled connect as a WebSocketException.
                    cancellationToken.ThrowIfCancellationRequested();
                    throw new TimeoutException("Transcription timed out. Please try again.");
                }
                finally
                {
                    if (ws.State == WebSocketState.Open || ws.State == WebSocketState.CloseReceived)
                    {
                        using (var close = new CancellationTokenSource(TimeSpan.FromSeconds(2)))
                        {
                            try { await ws.CloseOutputAsync(WebSocketCloseStatus.NormalClosure, "", close.Token).ConfigureAwait(false); }
                            catch (Exception) { /* Closing must not mask the result. */ }
                        }
                    }
                }
            }
        }

        internal static JObject SessionUpdate(string model) => new JObject {
            ["type"] = "session.update",
            ["session"] = new JObject {
                ["type"] = "transcription",
                ["audio"] = new JObject {
                    ["input"] = new JObject {
                        ["format"] = new JObject { ["type"] = "audio/pcm", ["rate"] = SampleRate },
                        ["transcription"] = new JObject { ["model"] = model },
                        ["turn_detection"] = JValue.CreateNull()
                    }
                }
            }
        };

        private static Task SendAsync(ClientWebSocket ws, JObject payload, CancellationToken ct)
        {
            var bytes = Encoding.UTF8.GetBytes(payload.ToString(Newtonsoft.Json.Formatting.None));
            return ws.SendAsync(new ArraySegment<byte>(bytes), WebSocketMessageType.Text, true, ct);
        }

        private static async Task<JObject> WaitForAsync(ClientWebSocket ws, string expected, CancellationToken ct)
        {
            var buffer = new ArraySegment<byte>(new byte[16384]);
            using (var message = new MemoryStream())
            {
                while (true)
                {
                    message.SetLength(0);
                    WebSocketReceiveResult part;
                    do
                    {
                        part = await ws.ReceiveAsync(buffer, ct).ConfigureAwait(false);
                        if (part.MessageType == WebSocketMessageType.Close)
                            throw new InvalidOperationException("Voice connection closed before " + expected + ".");
                        if (message.Length + part.Count > 4 * 1024 * 1024)
                            throw new InvalidDataException("Voice response too large.");
                        message.Write(buffer.Array, 0, part.Count);
                    } while (!part.EndOfMessage);

                    var evt = JObject.Parse(Encoding.UTF8.GetString(message.GetBuffer(), 0, (int)message.Length));
                    var type = (string)evt["type"];
                    if (type == expected) return evt;
                    if (type == "error" || type == "conversation.item.input_audio_transcription.failed")
                        throw new InvalidOperationException((string)evt["error"]?["message"] ?? "Transcription failed.");
                }
            }
        }

        public void Dispose() { }
    }
}
