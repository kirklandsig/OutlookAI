using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using OutlookAI.Diagnostics;

namespace OutlookAI.Services
{
    /// <summary>
    /// Authentication mode reported by <see cref="CodexAuthService"/>.
    /// </summary>
    public enum AuthState
    {
        Unauthenticated,
        Authenticated,
        Error
    }

    /// <summary>
    /// Snapshot of the current auth state plus the user-facing email/error,
    /// surfaced to the Settings UI through <see cref="CodexAuthService.GetStatus"/>
    /// and <see cref="CodexAuthService.StatusChanged"/>.
    /// </summary>
    public sealed class AuthStatus
    {
        public AuthState State { get; }
        public string Email { get; }
        public string AccountId { get; }
        public string Message { get; }

        public AuthStatus(AuthState state, string email, string accountId, string message)
        {
            State = state;
            Email = email ?? "";
            AccountId = accountId ?? "";
            Message = message ?? "";
        }

        public static AuthStatus Unauthenticated(string message = "Not signed in")
            => new AuthStatus(AuthState.Unauthenticated, "", "", message);

        public static AuthStatus FromTokens(StoredTokens tokens)
            => new AuthStatus(AuthState.Authenticated, tokens.Email, tokens.AccountId, "");

        public static AuthStatus Error(string message)
            => new AuthStatus(AuthState.Error, "", "", message);
    }

    /// <summary>
    /// No usable ChatGPT sign-in: none is stored, or it expired and can't be
    /// renewed. Its message tells pane users where an admin signs in;
    /// Settings shows <see cref="Status"/> instead.
    /// </summary>
    public sealed class NotSignedInException : InvalidOperationException
    {
        public NotSignedInException(string message, string status) : base(message)
        {
            Status = status;
        }

        public string Status { get; }
    }

    /// <summary>
    /// Persisted token bundle. Mirrors the shape of <c>~/.codex/auth.json</c>
    /// produced by Codex CLI; OutlookAI writes it to <c>C:\ProgramData\OutlookAI\auth.json</c>.
    /// </summary>
    public sealed class StoredTokens
    {
        public string AccessToken { get; set; } = "";
        public string IdToken { get; set; } = "";
        public string RefreshToken { get; set; } = "";
        public string AccountId { get; set; } = "";
        public string Email { get; set; } = "";
        public DateTimeOffset? AccessTokenExpiresAt { get; set; }
        public DateTimeOffset SavedAt { get; set; } = DateTimeOffset.UtcNow;
    }

    /// <summary>
    /// Owns the embedded ChatGPT/Codex OAuth flow, on-disk token persistence,
    /// and refresh. Both the chat and voice services consume the OAuth
    /// <c>access_token</c> returned by <see cref="GetAccessTokenAsync"/>.
    ///
    /// Every RDS session shares one auth.json, and each renewal replaces the
    /// refresh token. So sessions renew one at a time under a file lock, and
    /// follow the file whenever another session has changed it.
    ///
    /// Phase 1 reuses the public Codex CLI <c>client_id</c>; the OAuth grant
    /// covers ChatGPT consumer-subscription routing for both
    /// <c>chatgpt.com/backend-api/codex/responses</c> and
    /// <c>wss://api.openai.com/v1/realtime</c>.
    /// </summary>
    public sealed class CodexAuthService : IDisposable
    {
        public const string NotSignedInMessage =
            "OutlookAI is not signed in to ChatGPT. An admin signs in once for everyone: Settings in the AI Assistant group on the ribbon.";

        public const string ClientId = "app_EMoamEEZ73f0CkXaXp7hrann";
        public const string AuthorizeEndpoint = "https://auth.openai.com/oauth/authorize";
        public const string TokenEndpoint = "https://auth.openai.com/oauth/token";
        public const string Scopes = "openid profile email offline_access api.connectors.read api.connectors.invoke";

        // Refresh slightly before the server-side expiry to absorb clock skew.
        private static readonly TimeSpan RefreshSkew = TimeSpan.FromSeconds(60);
        private static readonly int[] CallbackPorts = { 1455, 1457 };

        private readonly string _authPath;
        private readonly string _lockPath;
        private readonly HttpClient _http;
        private readonly bool _ownsHttp;
        private readonly SemaphoreSlim _gate = new SemaphoreSlim(1, 1);

        // Token endpoints can be slow, and giving up on a renewal the server
        // has already carried out would lose the new refresh token.
        private static readonly TimeSpan ServerTimeout = TimeSpan.FromSeconds(120);
        private static readonly TimeSpan LockTimeout = ServerTimeout + TimeSpan.FromSeconds(10);
        private const int BusyRetries = 20;
        private const int BusyDelayMs = 50;

        private readonly object _sync = new object();
        private StoredTokens _cached;   // these three under _sync
        private string _fileStamp;
        private bool _unsaved;
        private Task<StoredTokens> _renewal;
        private bool _disposed;

        public event EventHandler<AuthStatus> StatusChanged;

        public CodexAuthService(string authPath)
            : this(authPath, BuildDefaultHttpClient(), ownsHttp: true)
        {
        }

        // Test seam.
        public CodexAuthService(string authPath, HttpClient httpClient, bool ownsHttp = false)
        {
            if (string.IsNullOrWhiteSpace(authPath))
            {
                throw new ArgumentException("Auth file path must be provided.", nameof(authPath));
            }
            _authPath = authPath;
            _lockPath = authPath + ".refresh.lock";
            _http = httpClient ?? throw new ArgumentNullException(nameof(httpClient));
            _ownsHttp = ownsHttp;
        }

        private static HttpClient BuildDefaultHttpClient()
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            return new HttpClient
            {
                Timeout = ServerTimeout
            };
        }

        /// <summary>
        /// Returns the current ChatGPT OAuth access token. Refreshes
        /// transparently when expired. Throws <see cref="InvalidOperationException"/>
        /// when no tokens are persisted (caller should prompt for sign-in).
        /// </summary>
        public async Task<string> GetAccessTokenAsync(CancellationToken cancellationToken = default(CancellationToken))
        {
            Task<StoredTokens> renewal;
            await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
            try
            {
                var tokens = Load();
                if (tokens == null) throw NotSignedIn();
                if (!NeedsRefresh(tokens) && !Unsaved) return tokens.AccessToken;
                if (_renewal == null || _renewal.IsCompleted) _renewal = Task.Run(() => RenewAsync());
                renewal = _renewal;
            }
            finally
            {
                _gate.Release();
            }

            // Stop ends this wait, never the renewal: the server may already
            // have replaced the refresh token, and the answer has to be saved.
            var stopped = new TaskCompletionSource<bool>();
            using (cancellationToken.Register(() => stopped.TrySetResult(true)))
            {
                await Task.WhenAny(renewal, stopped.Task).ConfigureAwait(false);
            }
            cancellationToken.ThrowIfCancellationRequested();
            return (await renewal.ConfigureAwait(false)).AccessToken;
        }

        private async Task<StoredTokens> RenewAsync()
        {
            StoredTokens fresh;
            using (await FileLock.AcquireAsync(_lockPath, LockTimeout).ConfigureAwait(false))
            {
                var tokens = Load();
                if (tokens == null) throw NotSignedIn();
                if (!NeedsRefresh(tokens))
                {
                    if (Unsaved) KeepAndTrySave(tokens);
                    return tokens;
                }

                try
                {
                    fresh = await RefreshAsync(tokens).ConfigureAwait(false);
                }
                catch (NotSignedInException)
                {
                    // A program that doesn't take the lock (Codex CLI on the
                    // same file) may have renewed it first.
                    var theirs = Load();
                    if (theirs == null || theirs.RefreshToken == tokens.RefreshToken || NeedsRefresh(theirs)) throw;
                    return theirs;
                }
                KeepAndTrySave(fresh);
            }
            RaiseStatusChanged(AuthStatus.FromTokens(fresh));
            return fresh;
        }

        private static NotSignedInException NotSignedIn() => new NotSignedInException(NotSignedInMessage, "Not signed in");

        public AuthStatus GetStatus()
        {
            try
            {
                var tokens = Load();
                return tokens == null
                    ? AuthStatus.Unauthenticated()
                    : AuthStatus.FromTokens(tokens);
            }
            catch (Exception ex)
            {
                return AuthStatus.Error(ex.Message);
            }
        }

        /// <summary>
        /// Runs the embedded browser OAuth + authorization-code exchange and
        /// persists the result. Process-wide single-flight via <see cref="_gate"/>.
        /// </summary>
        public async Task SignInAsync(CancellationToken cancellationToken = default(CancellationToken))
        {
            await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
            try
            {
                var (port, listener) = StartCallbackListener();
                try
                {
                    var redirectUri = "http://localhost:" + port + "/auth/callback";
                    var state = RandomBase64Url(32);
                    var verifier = RandomBase64Url(64);
                    var challenge = ComputeCodeChallenge(verifier);
                    var url = BuildAuthorizeUrl(redirectUri, state, challenge);

                    Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });

                    var callback = await WaitForCallbackAsync(listener, TimeSpan.FromMinutes(5), cancellationToken).ConfigureAwait(false);
                    if (!StringComparer.Ordinal.Equals(callback.State, state))
                    {
                        throw new InvalidOperationException("OAuth state mismatch.");
                    }

                    var tokens = await ExchangeCodeAsync(callback.Code, redirectUri, verifier, cancellationToken).ConfigureAwait(false);
                    var dir = Path.GetDirectoryName(_authPath);
                    if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                    using (await FileLock.AcquireAsync(_lockPath, LockTimeout).ConfigureAwait(false))
                    {
                        Save(tokens);
                    }
                    RaiseStatusChanged(AuthStatus.FromTokens(tokens));
                }
                finally
                {
                    try { listener.Stop(); } catch { /* ignore */ }
                    try { listener.Close(); } catch { /* ignore */ }
                }
            }
            catch (Exception ex)
            {
                RaiseStatusChanged(AuthStatus.Error(ex.Message));
                throw;
            }
            finally
            {
                _gate.Release();
            }
        }

        public async Task SignOutAsync()
        {
            await _gate.WaitAsync().ConfigureAwait(false);
            try
            {
                // Under the lock, so a renewal in another session can't put the
                // file back afterwards.
                if (File.Exists(_authPath))
                {
                    using (await FileLock.AcquireAsync(_lockPath, LockTimeout).ConfigureAwait(false))
                    {
                        WhenNotBusy(() => File.Delete(_authPath));
                    }
                }
                lock (_sync)
                {
                    _cached = null;
                    _fileStamp = null;
                    _unsaved = false;
                }
            }
            finally
            {
                _gate.Release();
            }

            RaiseStatusChanged(AuthStatus.Unauthenticated("Signed out"));
        }

        // -------------------------------------------------------------------
        // OAuth helpers
        // -------------------------------------------------------------------

        private static (int Port, HttpListener Listener) StartCallbackListener()
        {
            Exception last = null;
            foreach (var port in CallbackPorts)
            {
                try
                {
                    var listener = new HttpListener();
                    listener.Prefixes.Add("http://localhost:" + port + "/auth/");
                    listener.Start();
                    return (port, listener);
                }
                catch (Exception ex)
                {
                    last = ex;
                }
            }
            throw new InvalidOperationException(
                "Could not bind any OAuth callback port (" + string.Join(", ", CallbackPorts) + "): " + (last == null ? "" : last.Message),
                last);
        }

        private static async Task<CallbackResult> WaitForCallbackAsync(HttpListener listener, TimeSpan timeout, CancellationToken cancellationToken)
        {
            var contextTask = listener.GetContextAsync();
            using (var delayCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken))
            {
                var delayTask = Task.Delay(timeout, delayCts.Token);
                var winner = await Task.WhenAny(contextTask, delayTask).ConfigureAwait(false);
                if (winner != contextTask)
                {
                    throw new TimeoutException("Timed out waiting for OAuth callback.");
                }
                delayCts.Cancel();
            }

            var context = await contextTask.ConfigureAwait(false);
            var query = context.Request.QueryString;
            var result = new CallbackResult
            {
                Code = query["code"] ?? "",
                State = query["state"] ?? ""
            };

            var body = Encoding.UTF8.GetBytes(
                "<html><head><title>OutlookAI</title></head>" +
                "<body style=\"font-family:Segoe UI,Arial;padding:32px;\">" +
                "<h2>OutlookAI sign-in complete.</h2>" +
                "<p>You can close this tab and return to Outlook.</p>" +
                "</body></html>");
            try
            {
                context.Response.ContentType = "text/html";
                context.Response.ContentLength64 = body.Length;
                context.Response.OutputStream.Write(body, 0, body.Length);
            }
            finally
            {
                try { context.Response.Close(); } catch { /* ignore */ }
            }

            if (string.IsNullOrEmpty(result.Code))
            {
                throw new InvalidOperationException("OAuth callback did not include an authorization code.");
            }
            return result;
        }

        private static string BuildAuthorizeUrl(string redirectUri, string state, string codeChallenge)
        {
            var values = new Dictionary<string, string>
            {
                { "client_id", ClientId },
                { "response_type", "code" },
                { "redirect_uri", redirectUri },
                { "scope", Scopes },
                { "state", state },
                { "code_challenge", codeChallenge },
                { "code_challenge_method", "S256" }
            };
            var query = string.Join("&", values.Select(kv => Uri.EscapeDataString(kv.Key) + "=" + Uri.EscapeDataString(kv.Value)));
            return AuthorizeEndpoint + "?" + query;
        }

        private async Task<StoredTokens> ExchangeCodeAsync(string code, string redirectUri, string codeVerifier, CancellationToken cancellationToken)
        {
            var body = new FormUrlEncodedContent(new Dictionary<string, string>
            {
                { "grant_type", "authorization_code" },
                { "client_id", ClientId },
                { "code", code },
                { "redirect_uri", redirectUri },
                { "code_verifier", codeVerifier }
            });

            using (var response = await _http.PostAsync(TokenEndpoint, body, cancellationToken).ConfigureAwait(false))
            {
                var text = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                if (!response.IsSuccessStatusCode)
                {
                    throw new InvalidOperationException("OAuth code exchange failed: " + (int)response.StatusCode + " " + text);
                }
                return ParseTokenResponse(text);
            }
        }

        private async Task<StoredTokens> RefreshAsync(StoredTokens current)
        {
            if (string.IsNullOrEmpty(current.RefreshToken)) throw SignInExpired();

            var body = new FormUrlEncodedContent(new Dictionary<string, string>
            {
                { "grant_type", "refresh_token" },
                { "client_id", ClientId },
                { "refresh_token", current.RefreshToken }
            });

            try
            {
                using (var response = await _http.PostAsync(TokenEndpoint, body).ConfigureAwait(false))
                {
                    var text = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    if (response.StatusCode == HttpStatusCode.Unauthorized
                        || (response.StatusCode == HttpStatusCode.BadRequest && text.Contains("invalid_grant")))
                    {
                        throw SignInExpired();
                    }
                    if (!response.IsSuccessStatusCode)
                    {
                        throw new InvalidOperationException("OAuth refresh failed: " + (int)response.StatusCode + " " + text);
                    }
                    // OpenAI sometimes leaves refresh_token or id_token (which
                    // names the account) out of the answer: keep what we have.
                    var fresh = ParseTokenResponse(text);
                    if (string.IsNullOrEmpty(fresh.RefreshToken)) fresh.RefreshToken = current.RefreshToken;
                    if (string.IsNullOrEmpty(fresh.IdToken)) fresh.IdToken = current.IdToken;
                    if (string.IsNullOrEmpty(fresh.AccountId)) fresh.AccountId = current.AccountId;
                    if (string.IsNullOrEmpty(fresh.Email)) fresh.Email = current.Email;
                    return fresh;
                }
            }
            catch (OperationCanceledException ex)
            {
                // HttpClient reports its timeout as a cancellation, which
                // callers would take for the user pressing Stop.
                throw new TimeoutException("The ChatGPT sign-in server did not answer. Try again.", ex);
            }
        }

        private static NotSignedInException SignInExpired() => new NotSignedInException(
            "OutlookAI's ChatGPT sign-in has expired and can't be renewed. An admin signs in again for everyone: Settings in the AI Assistant group on the ribbon.",
            "Sign-in expired");

        private static StoredTokens ParseTokenResponse(string json)
        {
            var obj = JObject.Parse(json);
            var accessToken = (string)obj["access_token"];
            if (string.IsNullOrEmpty(accessToken))
            {
                throw new InvalidOperationException("OAuth response did not include access_token.");
            }
            var idToken = (string)obj["id_token"] ?? "";
            var refreshToken = (string)obj["refresh_token"] ?? "";
            var expiresIn = (int?)obj["expires_in"];
            var (email, accountId) = ExtractIdTokenClaims(idToken);

            return new StoredTokens
            {
                AccessToken = accessToken,
                IdToken = idToken,
                RefreshToken = refreshToken,
                Email = email,
                AccountId = accountId,
                AccessTokenExpiresAt = expiresIn.HasValue
                    ? DateTimeOffset.UtcNow.AddSeconds(expiresIn.Value)
                    : (DateTimeOffset?)null,
                SavedAt = DateTimeOffset.UtcNow
            };
        }

        private static (string Email, string AccountId) ExtractIdTokenClaims(string idToken)
        {
            if (string.IsNullOrEmpty(idToken))
            {
                return ("", "");
            }
            var parts = idToken.Split('.');
            if (parts.Length < 2)
            {
                return ("", "");
            }
            var payload = parts[1].Replace('-', '+').Replace('_', '/');
            switch (payload.Length % 4)
            {
                case 2: payload += "=="; break;
                case 3: payload += "="; break;
            }
            try
            {
                var json = Encoding.UTF8.GetString(Convert.FromBase64String(payload));
                var obj = JObject.Parse(json);
                var email = (string)obj["email"] ?? "";
                var auth = obj["https://api.openai.com/auth"] as JObject;
                var accountId = auth != null ? (string)auth["chatgpt_account_id"] ?? "" : "";
                return (email, accountId);
            }
            catch
            {
                return ("", "");
            }
        }

        private static string RandomBase64Url(int byteCount)
        {
            var bytes = new byte[byteCount];
            using (var rng = RandomNumberGenerator.Create())
            {
                rng.GetBytes(bytes);
            }
            return Base64Url(bytes);
        }

        private static string ComputeCodeChallenge(string verifier)
        {
            using (var sha = SHA256.Create())
            {
                var hash = sha.ComputeHash(Encoding.ASCII.GetBytes(verifier));
                return Base64Url(hash);
            }
        }

        private static string Base64Url(byte[] bytes)
        {
            return Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
        }

        private bool NeedsRefresh(StoredTokens tokens)
        {
            if (tokens == null || string.IsNullOrEmpty(tokens.AccessToken))
            {
                return true;
            }
            if (!tokens.AccessTokenExpiresAt.HasValue)
            {
                // No expiry hint: try to read the JWT; if we can't, accept the
                // token until OpenAI tells us otherwise.
                var jwtExpiry = TryReadJwtExpiry(tokens.AccessToken);
                if (!jwtExpiry.HasValue)
                {
                    return false;
                }
                tokens.AccessTokenExpiresAt = jwtExpiry;
            }
            return DateTimeOffset.UtcNow + RefreshSkew >= tokens.AccessTokenExpiresAt.Value;
        }

        private static DateTimeOffset? TryReadJwtExpiry(string jwt)
        {
            var parts = jwt.Split('.');
            if (parts.Length < 2)
            {
                return null;
            }
            var payload = parts[1].Replace('-', '+').Replace('_', '/');
            switch (payload.Length % 4)
            {
                case 2: payload += "=="; break;
                case 3: payload += "="; break;
            }
            try
            {
                var json = Encoding.UTF8.GetString(Convert.FromBase64String(payload));
                var obj = JObject.Parse(json);
                var exp = (long?)obj["exp"];
                return exp.HasValue ? DateTimeOffset.FromUnixTimeSeconds(exp.Value) : (DateTimeOffset?)null;
            }
            catch
            {
                return null;
            }
        }

        // -------------------------------------------------------------------
        // Persistence
        // -------------------------------------------------------------------

        private bool Unsaved
        {
            get { lock (_sync) return _unsaved; }
        }

        // The current sign-in, or null. Reads the file again whenever another
        // session has changed it.
        private StoredTokens Load()
        {
            lock (_sync)
            {
                for (var attempt = 1; ; attempt++)
                {
                    var stamp = Stamp();
                    if (stamp == null)
                    {
                        // Also looks missing for an instant while being replaced.
                        if (_cached != null && attempt < 3)
                        {
                            Thread.Sleep(BusyDelayMs);
                            continue;
                        }
                        _cached = null;
                        _fileStamp = null;
                        _unsaved = false;
                        return null;
                    }
                    if (stamp == _fileStamp) return _cached;

                    try
                    {
                        var stored = ParseStoredJson(ReadShared());
                        _cached = stored.AccessToken.Length == 0 && stored.RefreshToken.Length == 0 ? null : stored;
                    }
                    catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                    {
                        if (attempt < 5)
                        {
                            Thread.Sleep(BusyDelayMs);
                            continue;
                        }
                        if (_cached != null) return _cached;
                        throw;
                    }
                    catch (Exception ex)
                    {
                        if (attempt < 3)
                        {
                            Thread.Sleep(BusyDelayMs);
                            continue;
                        }
                        TraceLog.Write("sign-in file is damaged: " + ex.GetType().Name, "CodexAuth");
                        _cached = null;
                    }
                    _fileStamp = stamp;
                    _unsaved = false;
                    return _cached;
                }
            }
        }

        private string Stamp()
        {
            var file = new FileInfo(_authPath);
            return file.Exists ? file.LastWriteTimeUtc.Ticks + ":" + file.Length : null;
        }

        // Shares delete access, so this read never blocks a session that is
        // replacing the file.
        private string ReadShared()
        {
            using (var stream = new FileStream(_authPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var reader = new StreamReader(stream, Encoding.UTF8))
            {
                return reader.ReadToEnd();
            }
        }

        internal static StoredTokens ParseStoredJson(string json)
        {
            // Preserve ISO offsets. Converting a Json.NET Date token back to a
            // string can swap the month and day on a French Windows profile.
            JObject obj;
            using (var reader = new Newtonsoft.Json.JsonTextReader(new StringReader(json))
                { DateParseHandling = Newtonsoft.Json.DateParseHandling.None })
                obj = JObject.Load(reader);
            var tokens = obj["tokens"] as JObject ?? obj;
            return new StoredTokens
            {
                AccessToken = (string)tokens["access_token"] ?? "",
                IdToken = (string)tokens["id_token"] ?? "",
                RefreshToken = (string)tokens["refresh_token"] ?? "",
                AccountId = (string)tokens["account_id"] ?? "",
                Email = (string)tokens["email"] ?? "",
                AccessTokenExpiresAt = TryParseDate((string)tokens["access_token_expires_at"]),
                SavedAt = TryParseDate((string)obj["last_refresh"]) ?? DateTimeOffset.UtcNow
            };
        }

        private static DateTimeOffset? TryParseDate(string raw)
        {
            DateTimeOffset parsed;
            return DateTimeOffset.TryParse(raw, System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None, out parsed) ? parsed : (DateTimeOffset?)null;
        }

        // The old refresh token no longer works, so a failed save must not lose
        // the new one: this session goes on with it and saves it later.
        private void KeepAndTrySave(StoredTokens tokens)
        {
            try
            {
                Save(tokens);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                TraceLog.Write("could not save the renewed sign-in: " + ex.GetType().Name + " 0x" + ex.HResult.ToString("X8"), "CodexAuth");
                lock (_sync)
                {
                    _cached = tokens;
                    _unsaved = true;
                }
            }
        }

        // Callers hold the file lock.
        private void Save(StoredTokens tokens)
        {
            var payload = new JObject(
                new JProperty("tokens", new JObject(
                    new JProperty("access_token", tokens.AccessToken),
                    new JProperty("id_token", tokens.IdToken),
                    new JProperty("refresh_token", tokens.RefreshToken),
                    new JProperty("account_id", tokens.AccountId),
                    new JProperty("email", tokens.Email),
                    new JProperty(
                        "access_token_expires_at",
                        tokens.AccessTokenExpiresAt.HasValue
                            ? tokens.AccessTokenExpiresAt.Value.ToString("o")
                            : null))),
                new JProperty("last_refresh", DateTimeOffset.UtcNow.ToString("o")));

            var json = payload.ToString(Newtonsoft.Json.Formatting.Indented);
            var temp = _authPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                Write(temp, json);
                WhenNotBusy(() =>
                {
                    if (File.Exists(_authPath)) File.Replace(temp, _authPath, null);
                    else File.Move(temp, _authPath);
                });
            }
            finally
            {
                try { File.Delete(temp); } catch { /* already moved, or in use */ }
            }

            lock (_sync)
            {
                _cached = tokens;
                _fileStamp = Stamp();
                _unsaved = false;
            }
        }

        private static void Write(string path, string json)
        {
            using (var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                var bytes = new UTF8Encoding(false).GetBytes(json);
                stream.Write(bytes, 0, bytes.Length);
                stream.Flush(true);
            }
        }

        // Another session or a virus scanner may have the file open briefly.
        private static void WhenNotBusy(Action change)
        {
            for (var attempt = 1; ; attempt++)
            {
                try
                {
                    change();
                    return;
                }
                catch (Exception ex) when (attempt < BusyRetries && (ex is IOException || ex is UnauthorizedAccessException))
                {
                    Thread.Sleep(BusyDelayMs);
                }
            }
        }

        private void RaiseStatusChanged(AuthStatus status)
        {
            var handler = StatusChanged;
            if (handler == null)
            {
                return;
            }
            try
            {
                handler(this, status);
            }
            catch
            {
                // Subscriber bugs must not break auth.
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }
            _disposed = true;
            // Outlook is closing: let a renewal under way finish, or its new
            // refresh token is lost for every session.
            try { _renewal?.Wait(TimeSpan.FromSeconds(5)); } catch { /* its caller has the error */ }
            if (_ownsHttp)
            {
                _http.Dispose();
            }
            _gate.Dispose();
        }

        private sealed class CallbackResult
        {
            public string Code { get; set; }
            public string State { get; set; }
        }
    }
}
