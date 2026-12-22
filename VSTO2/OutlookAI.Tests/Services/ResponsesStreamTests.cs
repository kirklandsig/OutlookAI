using System;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using OutlookAI.Services;
using OutlookAI.Services.Chat;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests.Services
{
    /// <summary>An answer counts as finished only if ChatGPT says so, and Stop always ends it.</summary>
    [Collection("Config")]
    public sealed class ResponsesStreamTests : IDisposable
    {
        private const string Text = "data: {\"type\":\"response.output_text.delta\",\"delta\":\"Dear client, we \"}\n\n";
        private const string Call = "data: {\"type\":\"response.output_item.added\",\"item\":{\"type\":\"function_call\",\"id\":\"i1\",\"call_id\":\"c1\",\"name\":\"outlook_create_draft\",\"arguments\":\"{}\"}}\n\n";
        private const string Call2 = "data: {\"type\":\"response.output_item.added\",\"item\":{\"type\":\"function_call\",\"id\":\"i2\",\"call_id\":\"c2\",\"name\":\"outlook_search_messages\",\"arguments\":\"{}\"}}\n\n";
        private const string Done = "data: {\"type\":\"response.completed\"}\n\n";
        private const string Failed = "data: {\"type\":\"response.failed\",\"response\":{\"error\":{\"code\":\"server_error\",\"message\":\"model overloaded\"}}}\n\n";
        private const string Incomplete = "data: {\"type\":\"response.incomplete\",\"response\":{\"incomplete_details\":{\"reason\":\"max_output_tokens\"}}}\n\n";
        private const string Error = "data: {\"type\":\"error\",\"code\":\"rate_limit\",\"message\":\"slow down\"}\n\n";

        private readonly string _dir;
        private readonly FakeHttpMessageHandler _server = new FakeHttpMessageHandler();
        private readonly HttpClient _http;
        private readonly HttpClient _authHttp = new HttpClient(new FakeHttpMessageHandler());
        private readonly CodexAuthService _auth;
        private readonly CodexChatService _chat;
        private readonly ConversationContext _context = new ConversationContext();
        private readonly CapturingChatEventSink _sink = new CapturingChatEventSink();

        public ResponsesStreamTests()
        {
            _dir = Path.Combine(Path.GetTempPath(), "outlookai-stream", Path.GetRandomFileName());
            Directory.CreateDirectory(_dir);
            var path = Path.Combine(_dir, "auth.json");
            File.WriteAllText(path, "{\"tokens\":{\"access_token\":\"test\",\"refresh_token\":\"r1\",\"access_token_expires_at\":\""
                + DateTimeOffset.UtcNow.AddHours(1).ToString("o") + "\"}}");
            _http = new HttpClient(_server);
            _auth = new CodexAuthService(path, _authHttp);
            _chat = new CodexChatService(_auth, _http);
        }

        public void Dispose()
        {
            _chat.Dispose();
            _auth.Dispose();
            _http.Dispose();
            _authHttp.Dispose();
            try { Directory.Delete(_dir, recursive: true); } catch { }
        }

        [Theory]
        [InlineData("", "cut off")]
        [InlineData("data: [DONE]\n\n", "cut off")]
        [InlineData(Failed, "model overloaded")]
        [InlineData(Incomplete, "max_output_tokens")]
        [InlineData(Error, "slow down")]
        public async Task UnfinishedAnswer_IsAnError(string ending, string reason)
        {
            _server.QueueSse(HttpStatusCode.OK, Text + ending);
            _server.QueueSse(HttpStatusCode.OK, Text + ending);

            var turn = await _chat.RunTurnAsync(_context, "write it", new FakeToolHost(), _sink, CancellationToken.None);
            var oneShot = await Assert.ThrowsAnyAsync<InvalidOperationException>(
                () => _chat.ProcessEmailAsync(CodexChatService.ActionType.Shorten, "Dear client, we agree."));

            Assert.Equal(StopReason.Error, turn.StopReason);
            Assert.Contains(reason, turn.ErrorMessage);
            Assert.Equal(new[] { turn.ErrorMessage }, _sink.Errors);
            Assert.Equal("", turn.FinalAssistantText);
            Assert.Contains(reason, oneShot.Message);
            // Kept in the conversation, so "continue" has something to go on.
            Assert.Equal("Dear client, we ", (string)_context.History[1]["content"]);
        }

        [Fact]
        public async Task ToolCallInACutOffAnswer_IsNotRun()
        {
            _server.QueueSse(HttpStatusCode.OK, Call);
            var tools = new FakeToolHost();

            var turn = await _chat.RunTurnAsync(_context, "draft it", tools, _sink, CancellationToken.None);

            Assert.Equal(StopReason.Error, turn.StopReason);
            Assert.Empty(tools.Calls);
        }

        [Theory]
        [InlineData(HttpStatusCode.OK)]
        [InlineData(HttpStatusCode.BadGateway)]
        public async Task Stop_EndsAStalledTurn(HttpStatusCode status)
        {
            _server.QueueRaw(status, new StreamContent(new StallingStream(Encoding.UTF8.GetBytes(Text))));
            using (var stop = new CancellationTokenSource(TimeSpan.FromMilliseconds(200)))
            {
                var turn = await Finished(() => _chat.RunTurnAsync(_context, "write it", new FakeToolHost(), _sink, stop.Token));

                Assert.Equal(StopReason.Cancelled, turn.StopReason);
                Assert.Equal(status == HttpStatusCode.OK ? "Dear client, we " : "", turn.FinalAssistantText);
            }
        }

        [Fact]
        public async Task SilentStream_IsAnError_NotAStop()
        {
            _chat.SilenceLimit = TimeSpan.FromMilliseconds(200);
            _server.QueueRaw(HttpStatusCode.OK, new StreamContent(new StallingStream(Encoding.UTF8.GetBytes(Text))));
            _server.QueueRaw(HttpStatusCode.OK, new StreamContent(new StallingStream(Encoding.UTF8.GetBytes(Text))));

            var turn = await Finished(() => _chat.RunTurnAsync(_context, "write it", new FakeToolHost(), _sink, CancellationToken.None));

            Assert.Equal(StopReason.Error, turn.StopReason);
            Assert.Contains("stopped answering", turn.ErrorMessage);
            await Assert.ThrowsAnyAsync<InvalidOperationException>(() => Finished(
                () => _chat.ProcessEmailAsync(CodexChatService.ActionType.Shorten, "text")));
        }

        [Fact]
        public async Task ServerThatNeverAnswers_IsAnError_NotAStop()
        {
            _server.QueueException(new TaskCanceledException()); // HttpClient's own timeout
            _server.QueueException(new TaskCanceledException());

            var turn = await _chat.RunTurnAsync(_context, "write it", new FakeToolHost(), _sink, CancellationToken.None);

            Assert.Equal(StopReason.Error, turn.StopReason);
            Assert.Contains("did not answer", turn.ErrorMessage);
            await Assert.ThrowsAnyAsync<InvalidOperationException>(
                () => _chat.ProcessEmailAsync(CodexChatService.ActionType.Shorten, "text"));
        }

        // A draft that was created must stay in the conversation, or the model
        // creates it again next turn.
        [Fact]
        public async Task Stop_KeepsTheToolCallsThatFinished()
        {
            _server.QueueSse(HttpStatusCode.OK, Call + Call2 + Done);
            using (var stop = new CancellationTokenSource())
            {
                var turn = await _chat.RunTurnAsync(_context, "draft it", new StoppedDuringSearch(stop), _sink, stop.Token);

                Assert.Equal(StopReason.Cancelled, turn.StopReason);
                Assert.Equal(new[] { "function_call", "function_call_output" },
                    new[] { (string)_context.History[1]["type"], (string)_context.History[2]["type"] });
                Assert.Equal("c1", (string)_context.History[2]["call_id"]);
                Assert.Equal(3, _context.History.Count);
                Assert.Equal(2, turn.AppendedItems.Count);
            }
        }

        [Fact]
        public async Task ToolThatTimesOutByItself_IsAToolError_NotAStop()
        {
            _server.QueueSse(HttpStatusCode.OK, Call + Done);
            _server.QueueSse(HttpStatusCode.OK, Text + Done);
            var tools = new FakeToolHost();
            tools.QueueThrow("outlook_create_draft", new OperationCanceledException());

            var turn = await _chat.RunTurnAsync(_context, "draft it", tools, _sink, CancellationToken.None);

            Assert.Equal(StopReason.Completed, turn.StopReason);
            Assert.False(Assert.Single(_sink.ToolResults).Ok);
        }

        [Theory]
        [InlineData("{\"messages\":[{\"subject\":\"the \\\"error\\\" log\",\"error\":\"x\"}]}", true)]
        [InlineData("{ \"error\": {\"code\":\"folder_not_found\",\"message\":\"gone\"}}", false)]
        public async Task ToolResult_IsAFailure_OnlyIfItIsAnErrorEnvelope(string output, bool ok)
        {
            _server.QueueSse(HttpStatusCode.OK, Call + Done);
            _server.QueueSse(HttpStatusCode.OK, Text + Done);
            var tools = new FakeToolHost();
            tools.Queue("outlook_create_draft", output);

            await _chat.RunTurnAsync(_context, "find it", tools, _sink, CancellationToken.None);

            Assert.Equal(ok, Assert.Single(_sink.ToolResults).Ok);
        }

        private static async Task<T> Finished<T>(Func<Task<T>> call)
        {
            var running = Task.Run(call);
            Assert.Same(running, await Task.WhenAny(running, Task.Delay(TimeSpan.FromSeconds(5))));
            return await running;
        }

        private sealed class StoppedDuringSearch : IToolHost
        {
            private readonly CancellationTokenSource _stop;
            public StoppedDuringSearch(CancellationTokenSource stop) { _stop = stop; }
            public void BeginTurn() { }

            public Task<string> DispatchAsync(string toolName, string argsJson, CancellationToken ct)
            {
                if (toolName == "outlook_create_draft") return Task.FromResult("{\"id\":\"d1\"}");
                _stop.Cancel();
                return Task.FromCanceled<string>(ct);
            }
        }
    }
}
