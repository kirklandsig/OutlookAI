using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using OutlookAI.Services;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests.Services
{
    /// <summary>
    /// One auth.json serves every RDS session, and each renewal replaces the
    /// refresh token. Two service instances stand in for two sessions.
    /// </summary>
    public sealed class SharedSignInTests : IDisposable
    {
        private const string Renewed = "{\"access_token\":\"new\",\"refresh_token\":\"r2\",\"expires_in\":3600}";
        private const string Reused = "{\"error\":{\"code\":\"refresh_token_reused\"}}";

        private readonly string _dir;
        private readonly string _path;
        private readonly FakeHttpMessageHandler _server = new FakeHttpMessageHandler();
        private readonly HttpClient _http;

        public SharedSignInTests()
        {
            _dir = Path.Combine(Path.GetTempPath(), "outlookai-auth", Path.GetRandomFileName());
            Directory.CreateDirectory(_dir);
            _path = Path.Combine(_dir, "auth.json");
            _http = new HttpClient(_server);
        }

        public void Dispose()
        {
            _http.Dispose();
            try { Directory.Delete(_dir, recursive: true); } catch { }
        }

        [Fact]
        public async Task TwoSessions_RenewOnce_AndBothUseTheResult()
        {
            Store("old", "r1", expiresInHours: -1);
            using (var asked = new ManualResetEventSlim())
            using (var answer = new ManualResetEventSlim())
            using (var first = Session())
            using (var second = Session())
            {
                _server.Queue(_ => { asked.Set(); answer.Wait(TimeSpan.FromSeconds(10)); return Json(HttpStatusCode.OK, Renewed); });
                _server.Queue(_ => Json(HttpStatusCode.Unauthorized, Reused));

                var one = Task.Run(() => first.GetAccessTokenAsync());
                Assert.True(asked.Wait(TimeSpan.FromSeconds(10)));
                var two = Task.Run(() => second.GetAccessTokenAsync());
                await Task.Delay(200);
                answer.Set();

                Assert.Equal("new", await one);
                Assert.Equal("new", await two);
                Assert.Single(_server.Requests);
                Assert.Equal("r2", Saved("refresh_token"));
            }
        }

        [Fact]
        public async Task RunningSession_FollowsASignInAndASignOutMadeElsewhere()
        {
            Store("first", "r1", expiresInHours: 1, account: "account-1");
            using (var session = Session())
            {
                Assert.Equal("first", await session.GetAccessTokenAsync());

                Store("second", "r9", expiresInHours: 1, account: "account-2");
                Assert.Equal("second", await session.GetAccessTokenAsync());
                Assert.Equal("account-2", session.GetStatus().AccountId);

                File.Delete(_path);
                await Assert.ThrowsAsync<NotSignedInException>(() => session.GetAccessTokenAsync());
                Assert.Equal(AuthState.Unauthenticated, session.GetStatus().State);
            }
        }

        [Fact]
        public async Task Stop_EndsTheWait_ButTheRenewalIsStillSaved()
        {
            Store("old", "r1", expiresInHours: -1);
            using (var asked = new ManualResetEventSlim())
            using (var answer = new ManualResetEventSlim())
            using (var stop = new CancellationTokenSource())
            using (var session = Session())
            {
                _server.Queue(_ => { asked.Set(); answer.Wait(TimeSpan.FromSeconds(10)); return Json(HttpStatusCode.OK, Renewed); });

                var waiting = Task.Run(() => session.GetAccessTokenAsync(stop.Token));
                Assert.True(asked.Wait(TimeSpan.FromSeconds(10)));
                stop.Cancel();

                var ended = await Task.WhenAny(waiting, Task.Delay(TimeSpan.FromSeconds(5)));
                answer.Set();
                Assert.Same(waiting, ended);
                await Assert.ThrowsAnyAsync<OperationCanceledException>(() => waiting);

                Assert.Equal("new", await session.GetAccessTokenAsync());
                Assert.Single(_server.Requests);
                Assert.Equal("r2", Saved("refresh_token"));
            }
        }

        [Fact]
        public async Task Renewal_KeepsTheAccount_WhenTheAnswerLeavesItOut()
        {
            Store("old", "r1", expiresInHours: -1, account: "account-1", email: "admin@example.com");
            _server.QueueJson(HttpStatusCode.OK, Renewed);
            using (var session = Session())
            {
                await session.GetAccessTokenAsync();

                Assert.Equal("account-1", session.GetStatus().AccountId);
                Assert.Equal("admin@example.com", session.GetStatus().Email);
                Assert.Equal("account-1", Saved("account_id"));
                Assert.Equal("id-token", Saved("id_token"));
            }
        }

        [Fact]
        public async Task Renewal_IsSaved_EvenIfAnotherProgramIsReadingTheFile()
        {
            Store("old", "r1", expiresInHours: -1);
            var reader = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.Read);
            _server.Queue(_ =>
            {
                Task.Delay(300).ContinueWith(t => reader.Dispose());
                return Json(HttpStatusCode.OK, Renewed);
            });
            using (reader)
            using (var session = Session())
            {
                Assert.Equal("new", await session.GetAccessTokenAsync());

                Assert.Equal("r2", Saved("refresh_token"));
                Assert.Equal(new[] { _path }, Directory.GetFiles(_dir));
            }
        }

        [Fact]
        public async Task Renewal_ThatCannotBeSavedYet_IsUsedAndSavedLater()
        {
            Store("old", "r1", expiresInHours: -1);
            _server.QueueJson(HttpStatusCode.OK, Renewed);
            using (var session = Session())
            {
                using (new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    Assert.Equal("new", await session.GetAccessTokenAsync());
                    Assert.Equal("r1", Saved("refresh_token"));
                }

                Assert.Equal("new", await session.GetAccessTokenAsync());
                Assert.Equal("r2", Saved("refresh_token"));
                Assert.Single(_server.Requests);
            }
        }

        [Fact]
        public async Task RefusedRenewal_AsksForAnAdminSignIn()
        {
            Store("old", "r1", expiresInHours: -1);
            _server.QueueJson(HttpStatusCode.Unauthorized, Reused);
            using (var session = Session())
            {
                var ex = await Assert.ThrowsAsync<NotSignedInException>(() => session.GetAccessTokenAsync());

                Assert.Equal("Sign-in expired", ex.Status);
                Assert.Contains("Settings in the AI Assistant group on the ribbon", ex.Message);
            }
        }

        [Fact]
        public async Task RefusedRenewal_UsesATokenAnotherProgramSavedMeanwhile()
        {
            Store("old", "r1", expiresInHours: -1);
            _server.Queue(_ =>
            {
                Store("theirs", "r5", expiresInHours: 1);
                return Json(HttpStatusCode.Unauthorized, Reused);
            });
            using (var session = Session())
            {
                Assert.Equal("theirs", await session.GetAccessTokenAsync());
                Assert.Equal("r5", Saved("refresh_token"));
            }
        }

        [Fact]
        public async Task ServerThatDoesNotAnswer_IsATimeout_NotAStop()
        {
            Store("old", "r1", expiresInHours: -1);
            _server.QueueException(new TaskCanceledException());
            using (var session = Session())
            {
                await Assert.ThrowsAsync<TimeoutException>(() => session.GetAccessTokenAsync());
            }
        }

        [Fact]
        public async Task SignOut_DuringARenewal_StaysSignedOut()
        {
            Store("old", "r1", expiresInHours: -1);
            using (var asked = new ManualResetEventSlim())
            using (var answer = new ManualResetEventSlim())
            using (var first = Session())
            using (var second = Session())
            {
                _server.Queue(_ => { asked.Set(); answer.Wait(TimeSpan.FromSeconds(10)); return Json(HttpStatusCode.OK, Renewed); });
                var renewing = Task.Run(() => first.GetAccessTokenAsync());
                Assert.True(asked.Wait(TimeSpan.FromSeconds(10)));
                var signingOut = Task.Run(() => second.SignOutAsync());
                await Task.Delay(200);
                answer.Set();
                await renewing;
                await signingOut;

                Assert.False(File.Exists(_path));
                Assert.Equal(AuthState.Unauthenticated, first.GetStatus().State);
            }
        }

        [Fact]
        public async Task SignOut_ThatCannotDeleteTheFile_SaysSo()
        {
            Store("token", "r1", expiresInHours: 1);
            using (var session = Session())
            using (new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                await Assert.ThrowsAnyAsync<Exception>(() => session.SignOutAsync());
                Assert.Equal(AuthState.Authenticated, session.GetStatus().State);
            }
        }

        [Theory]
        [InlineData("{}")]
        [InlineData("{\"tokens\":{}}")]
        [InlineData("{\"tokens\":{\"access_tok")]
        public void FileWithoutTokens_IsNotASignIn(string json)
        {
            File.WriteAllText(_path, json);
            using (var session = Session())
            {
                Assert.Equal(AuthState.Unauthenticated, session.GetStatus().State);
            }
        }

        [Fact]
        public void FileThatCannotBeRead_IsAnError_NotASignOut()
        {
            Store("token", "r1", expiresInHours: 1);
            using (new FileStream(_path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            using (var session = Session())
            {
                Assert.Equal(AuthState.Error, session.GetStatus().State);
            }
        }

        // Day and month that swap (fr, en-GB) or a different calendar (ar-SA, th-TH).
        [Theory]
        [InlineData("en-US")]
        [InlineData("fr-FR")]
        [InlineData("en-GB")]
        [InlineData("ar-SA")]
        [InlineData("th-TH")]
        public async Task Expiry_IsReadTheSameInEveryRegionalFormat(string culture)
        {
            var before = Thread.CurrentThread.CurrentCulture;
            Thread.CurrentThread.CurrentCulture = new CultureInfo(culture);
            try
            {
                File.WriteAllText(_path, "{\"tokens\":{\"access_token\":\"old\",\"refresh_token\":\"r1\","
                    + "\"access_token_expires_at\":\"2026-01-12T09:00:00.0000000+08:00\"}}");
                _server.QueueJson(HttpStatusCode.OK, Renewed);
                using (var session = Session())
                {
                    Assert.Equal(new DateTimeOffset(2026, 1, 12, 1, 0, 0, TimeSpan.Zero),
                        CodexAuthService.ParseStoredJson(File.ReadAllText(_path)).AccessTokenExpiresAt);
                    Assert.Equal("new", await session.GetAccessTokenAsync());
                }
            }
            finally { Thread.CurrentThread.CurrentCulture = before; }
        }

        private CodexAuthService Session() => new CodexAuthService(_path, _http);

        private void Store(string access, string refresh, double expiresInHours, string account = "", string email = "")
            => File.WriteAllText(_path, new JObject(new JProperty("tokens", new JObject(
                new JProperty("access_token", access),
                new JProperty("refresh_token", refresh),
                new JProperty("id_token", "id-token"),
                new JProperty("account_id", account),
                new JProperty("email", email),
                new JProperty("access_token_expires_at", DateTimeOffset.UtcNow.AddHours(expiresInHours).ToString("o"))))).ToString());

        private string Saved(string name)
        {
            using (var stream = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var reader = new StreamReader(stream))
                return (string)JObject.Parse(reader.ReadToEnd())["tokens"][name];
        }

        private static HttpResponseMessage Json(HttpStatusCode status, string body)
            => new HttpResponseMessage(status) { Content = new StringContent(body, Encoding.UTF8, "application/json") };
    }
}
