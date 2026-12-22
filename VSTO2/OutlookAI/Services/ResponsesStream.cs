using System;
using System.IO;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services
{
    /// <summary>ChatGPT did not finish its answer; the message says why.</summary>
    internal sealed class UnfinishedAnswerException : InvalidOperationException
    {
        public UnfinishedAnswerException(string message, Exception inner = null) : base(message, inner) { }
    }

    /// <summary>
    /// Reads a Responses API event stream. An answer is finished only when
    /// <c>response.completed</c> arrives; a stream that ends, fails or falls
    /// silent before that throws <see cref="UnfinishedAnswerException"/>.
    /// </summary>
    internal static class ResponsesStream
    {
        public static Task ReadAsync(
            HttpResponseMessage response, Action<string, JObject> onEvent, TimeSpan silenceLimit, CancellationToken ct)
            => GuardAsync(response, silenceLimit, ct, async heard =>
            {
                using (var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                using (var reader = new StreamReader(stream, Encoding.UTF8))
                {
                    string line;
                    while ((line = await reader.ReadLineAsync().ConfigureAwait(false)) != null)
                    {
                        heard();
                        ct.ThrowIfCancellationRequested();
                        if (!line.StartsWith("data:", StringComparison.Ordinal)) continue;
                        var payload = line.Substring(5).TrimStart();
                        if (payload == "[DONE]") break;
                        JObject evt;
                        try { evt = JObject.Parse(payload); }
                        catch (JsonException) { continue; }

                        var type = evt["type"]?.ToString() ?? "";
                        var details = evt["response"] as JObject;
                        switch (type)
                        {
                            case "response.completed":
                                return true;
                            case "response.failed":
                                throw new UnfinishedAnswerException("ChatGPT could not finish the answer: " + Describe(details, payload));
                            case "response.incomplete":
                                var reason = (details?["incomplete_details"] as JObject)?["reason"]?.ToString();
                                throw new UnfinishedAnswerException("ChatGPT cut the answer off"
                                    + (string.IsNullOrEmpty(reason) ? "" : " (" + reason + ")") + ". Try again, or ask for less at once.");
                            case "error":
                                throw new UnfinishedAnswerException("ChatGPT Codex backend error: " + Describe(evt, payload));
                            default:
                                onEvent(type, evt);
                                break;
                        }
                    }
                }
                throw new UnfinishedAnswerException("The answer from ChatGPT was cut off before it was complete. Try again.");
            });

        /// <summary>The body of an error response, or "" when it can't be read.</summary>
        public static async Task<string> ReadErrorAsync(HttpResponseMessage response, TimeSpan silenceLimit, CancellationToken ct)
        {
            try
            {
                return await GuardAsync(response, silenceLimit, ct, _ => response.Content.ReadAsStringAsync()).ConfigureAwait(false);
            }
            catch (UnfinishedAnswerException)
            {
                return "";
            }
        }

        // On .NET Framework a pending read on the response stream ignores its
        // token; only disposing the response ends it. Off the caller's thread:
        // Stop is pressed on Outlook's UI thread, and closing can take a moment.
        private static async Task<T> GuardAsync<T>(
            HttpResponseMessage response, TimeSpan silenceLimit, CancellationToken ct, Func<Action, Task<T>> read)
        {
            using (var silence = new CancellationTokenSource(silenceLimit))
            using (ct.Register(() => Task.Run(() => response.Dispose())))
            using (silence.Token.Register(() => Task.Run(() => response.Dispose())))
            {
                try
                {
                    return await read(() => silence.CancelAfter(silenceLimit)).ConfigureAwait(false);
                }
                catch (Exception) when (ct.IsCancellationRequested)
                {
                    throw new OperationCanceledException(ct);
                }
                catch (UnfinishedAnswerException)
                {
                    throw;
                }
                catch (Exception ex) when (silence.IsCancellationRequested)
                {
                    throw new UnfinishedAnswerException("ChatGPT stopped answering. Try again.", ex);
                }
                catch (Exception ex) when (ex is IOException || ex is System.Net.WebException || ex is HttpRequestException)
                {
                    throw new UnfinishedAnswerException("The connection to ChatGPT was lost before the answer was complete. Try again.", ex);
                }
            }
        }

        private static string Describe(JObject source, string payload)
            => (source?["error"] as JObject)?["message"]?.ToString() ?? source?["message"]?.ToString() ?? payload;
    }
}
