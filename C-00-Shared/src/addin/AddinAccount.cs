using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Authentication;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Win32;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    // The wire format and encrypted file are identical in the two assemblies.
    // Passwords and verification challenges exist only in the login exchange.
    [DataContract]
    internal sealed class AddinRequest
    {
        [DataMember(Name = "machine_id")] internal string MachineId;
        [DataMember(Name = "device_key")] internal string DeviceKey;
        [DataMember(Name = "device_name")] internal string DeviceName;
        [DataMember(Name = "system")] internal string SystemName;
        [DataMember(Name = "client")] internal string Client;
        [DataMember(Name = "version")] internal string Version;
        [DataMember(Name = "identifier", EmitDefaultValue = false)] internal string Identifier;
        [DataMember(Name = "password", EmitDefaultValue = false)] internal string Password;
        [DataMember(Name = "challenge", EmitDefaultValue = false)] internal string Challenge;
        [DataMember(Name = "code", EmitDefaultValue = false)] internal string Code;
        [DataMember(Name = "token", EmitDefaultValue = false)] internal string Token;
        [DataMember(Name = "event", EmitDefaultValue = false)] internal string Event;
    }

    [DataContract]
    internal sealed class AddinReply
    {
        [DataMember(Name = "ok")] internal bool Ok { get; set; }
        [DataMember(Name = "device_required")] internal bool DeviceRequired { get; set; }
        [DataMember(Name = "challenge")] internal string Challenge { get; set; }
        [DataMember(Name = "masked_email")] internal string MaskedEmail { get; set; }
        [DataMember(Name = "token")] internal string Token { get; set; }
        [DataMember(Name = "username")] internal string Username { get; set; }
        [DataMember(Name = "nickname")] internal string Nickname { get; set; }
        [DataMember(Name = "trust_until")] internal string TrustUntil { get; set; }
        [DataMember(Name = "message")] internal string Message { get; set; }
        [DataMember(Name = "retry_after")] internal int RetryAfter { get; set; }
    }

    internal sealed class AddinAccountError : Exception
    {
        internal readonly int Status;
        internal AddinAccountError(string message, int status = 0, int retryAfter = 0)
            : base(retryAfter > 0 ? message + "（请等待 " + retryAfter + " 秒后再试）" : message)
        { Status = status; }
        internal bool Denied { get { return Status == 401 || Status == 403; } }
        internal bool Temporary { get { return Status == 408 || Status == 429 || Status >= 500; } }
    }

    internal static class AddinAccountHttp
    {
        private static readonly HttpClient Client = new HttpClient(new HttpClientHandler
        {
            AllowAutoRedirect = false, UseCookies = false, SslProtocols = SslProtocols.Tls12
        })
        {
            BaseAddress = new Uri("https://www.gyrsmsj.com/api/addin/"),
            Timeout = TimeSpan.FromSeconds(18), MaxResponseContentBufferSize = 65536
        };

        internal static async Task<AddinReply> Send(string action, AddinRequest body, CancellationToken cancel)
        {
            using (var stream = new MemoryStream())
            {
                new DataContractJsonSerializer(typeof(AddinRequest)).WriteObject(stream, body);
                stream.Position = 0;
                using (var content = new StreamContent(stream))
                {
                    content.Headers.ContentType = new MediaTypeHeaderValue("application/json") { CharSet = "utf-8" };
                    using (var response = await Client.PostAsync(action + "/", content, cancel).ConfigureAwait(false))
                    {
                        int status = (int)response.StatusCode;
                        AddinReply reply = null;
                        if (response.Content != null)
                        {
                            using (var result = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                                reply = Parse(result);
                        }
                        if (status != 200 || reply == null || (!reply.Ok && !reply.DeviceRequired))
                        {
                            string message = reply == null ? null : reply.Message;
                            if (String.IsNullOrWhiteSpace(message))
                                message = status == 401 || status == 403
                                    ? "登录已失效，请重新登录。" : "官网暂时无法处理请求，请稍后重试。";
                            throw new AddinAccountError(message, status, reply == null ? 0 : reply.RetryAfter);
                        }
                        return reply;
                    }
                }
            }
        }

        internal static AddinReply Parse(Stream stream)
        {
            try { return (AddinReply)new DataContractJsonSerializer(typeof(AddinReply)).ReadObject(stream); }
            catch (SerializationException) { return null; }
            catch (System.Xml.XmlException) { return null; }
        }
    }

    [DataContract]
    internal sealed class AddinLocalState
    {
        [DataMember] internal string MachineId;
        [DataMember] internal string DeviceKey;
        [DataMember] internal string Generation;
        [DataMember] internal string Token;
        [DataMember] internal string Username;
        [DataMember] internal string Nickname;
        [DataMember] internal long VerifiedTicks;
        [DataMember] internal string TrustUntil;
        [DataMember] internal bool Revoked;

        internal bool SignedIn { get { return !String.IsNullOrEmpty(Token); } }
        internal string DisplayName
        {
            get { return String.IsNullOrWhiteSpace(Nickname) || Username == Nickname
                ? Username : Nickname + "（" + Username + "）"; }
        }
        internal bool CanUse(DateTime utc)
        {
            return SignedIn && VerifiedTicks > 0 && utc.Ticks >= VerifiedTicks &&
                utc.Ticks - VerifiedTicks < TimeSpan.FromDays(7).Ticks;
        }
        internal AddinLocalState SignOut(bool revoked)
        {
            return new AddinLocalState { MachineId = MachineId, DeviceKey = DeviceKey,
                Generation = Guid.NewGuid().ToString("N"), Revoked = revoked };
        }
        internal AddinLocalState Verified(AddinReply reply, DateTime utc, bool login)
        {
            if (!reply.Ok || String.IsNullOrWhiteSpace(reply.Username) || (login && String.IsNullOrWhiteSpace(reply.Token)))
                throw new AddinAccountError("官网未返回有效账号，请稍后重试。");
            return new AddinLocalState
            {
                MachineId = MachineId, DeviceKey = DeviceKey, VerifiedTicks = utc.Ticks,
                Generation = login ? Guid.NewGuid().ToString("N") : Generation,
                Token = login ? reply.Token : Token, Username = reply.Username, Nickname = reply.Nickname,
                TrustUntil = reply.TrustUntil
            };
        }
    }

    internal sealed class AddinAccountStore
    {
        private static readonly byte[] Purpose = Encoding.UTF8.GetBytes("XyCabin.addin.v1");
        private readonly string path, machineId;
        internal AddinAccountStore(string path, string machineId)
        {
            this.path = path;
            this.machineId = machineId;
        }
        internal static AddinAccountStore Open()
        {
            string id;
            using (var local = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine,
                Environment.Is64BitOperatingSystem ? RegistryView.Registry64 : RegistryView.Registry32))
            using (var key = local.OpenSubKey(@"SOFTWARE\Microsoft\Cryptography"))
                id = key == null ? null : key.GetValue("MachineGuid") as string;
            if (String.IsNullOrWhiteSpace(id)) throw new AddinAccountError("无法读取 Windows 设备标识。");
            string root = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (String.IsNullOrEmpty(root)) throw new AddinAccountError("无法读取本机用户目录。");
            using (var sha = SHA256.Create())
                return new AddinAccountStore(Path.Combine(root, "XyCabin", "addin-account.v1.bin"),
                    Hex(sha.ComputeHash(Encoding.UTF8.GetBytes(id.Trim().ToLowerInvariant()))));
        }
        private static string Hex(byte[] bytes) { return BitConverter.ToString(bytes).Replace("-", "").ToLowerInvariant(); }

        // Only the local read-modify-write is serialized. Never hold a lock across an HTTP request.
        private FileStream Acquire()
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            for (int attempt = 0; ; attempt++)
            {
                try { return new FileStream(path + ".lock", FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None); }
                catch (IOException error)
                {
                    int reason = error.HResult & 65535;
                    if (attempt >= 40 || (reason != 32 && reason != 33)) throw;
                    Thread.Sleep(25);
                }
            }
        }
        private AddinLocalState ReadFile()
        {
            if (!File.Exists(path)) return null;
            try
            {
                byte[] clear = ProtectedData.Unprotect(File.ReadAllBytes(path), Purpose, DataProtectionScope.CurrentUser);
                try
                {
                    using (var input = new MemoryStream(clear))
                    {
                        var state = (AddinLocalState)new DataContractJsonSerializer(typeof(AddinLocalState)).ReadObject(input);
                        if (state != null && state.MachineId == machineId && !String.IsNullOrEmpty(state.Generation) &&
                            state.DeviceKey != null && state.DeviceKey.Length == 64) return state;
                    }
                }
                finally { Array.Clear(clear, 0, clear.Length); }
            }
            catch (CryptographicException) { }
            catch (SerializationException) { }
            catch (System.Xml.XmlException) { }
            return null;
        }
        private void WriteFile(AddinLocalState state)
        {
            string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var output = new MemoryStream())
                {
                    new DataContractJsonSerializer(typeof(AddinLocalState)).WriteObject(output, state);
                    byte[] clear = output.ToArray();
                    try { File.WriteAllBytes(temp, ProtectedData.Protect(clear, Purpose, DataProtectionScope.CurrentUser)); }
                    finally { Array.Clear(clear, 0, clear.Length); }
                }
                if (File.Exists(path)) File.Replace(temp, path, null);
                else File.Move(temp, path);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }
        internal DateTime LastWrite { get { return File.GetLastWriteTimeUtc(path); } }
        internal AddinLocalState Load()
        {
            using (Acquire())
            {
                var state = ReadFile();
                if (state != null) return state;
                var key = new byte[32];
                using (var generator = RandomNumberGenerator.Create()) generator.GetBytes(key);
                state = new AddinLocalState
                {
                    MachineId = machineId, DeviceKey = Hex(key), Generation = Guid.NewGuid().ToString("N")
                };
                WriteFile(state);
                return state;
            }
        }
        internal bool Replace(AddinLocalState previous, AddinLocalState next)
        {
            using (Acquire())
            {
                var latest = ReadFile();
                if (latest == null || latest.Generation != previous.Generation || latest.Token != previous.Token)
                    return false;
                WriteFile(next);
                return true;
            }
        }
    }

    internal sealed class AddinAccountService
    {
        internal readonly AddinAccountStore Store;
        private readonly Func<string, AddinRequest, CancellationToken, Task<AddinReply>> post;
        internal AddinAccountService(AddinAccountStore store,
            Func<string, AddinRequest, CancellationToken, Task<AddinReply>> post)
        { Store = store; this.post = post; }

        private static AddinRequest Request(AddinLocalState state)
        {
            return new AddinRequest
            {
                MachineId = state.MachineId, DeviceKey = state.DeviceKey, DeviceName = Environment.MachineName,
                SystemName = "Windows " + Environment.OSVersion.Version,
#if WPS_WORD
                Client = "word",
#else
                Client = "excel",
#endif
                Version = typeof(AddinAccountService).Assembly.GetName().Version.ToString(3)
            };
        }
        internal async Task<AddinReply> LoginAsync(AddinLocalState previous, string identifier, string password,
            string challenge, string code, CancellationToken cancel)
        {
            var request = Request(previous);
            bool verify = !String.IsNullOrEmpty(challenge);
            if (verify)
            {
                request.Challenge = challenge;
                request.Code = code;
            }
            else
            {
                request.Identifier = identifier.Trim();
                request.Password = password;
            }
            var reply = await post(verify ? "verify" : "login", request, cancel).ConfigureAwait(false);
            if (!verify && reply.DeviceRequired && !String.IsNullOrEmpty(reply.Challenge)) return reply;
            var next = previous.Verified(reply, DateTime.UtcNow, true);
            // Do not let a delayed sign-in resurrect a session after the other host signed out.
            string error = "另一个加载项已更改账号，请重新打开账号窗口。";
            bool saved = false;
            try { saved = !cancel.IsCancellationRequested && Store.Replace(previous, next); }
            catch (IOException) { error = "保存登录失败，请检查本机目录是否可写。"; }
            catch (UnauthorizedAccessException) { error = "本机用户目录不可写，未保存登录。"; }
            catch (CryptographicException) { error = "无法加密本机登录信息，请检查 Windows 用户配置。"; }
            if (!saved)
            {
                await EndSession(next).ConfigureAwait(false);
                cancel.ThrowIfCancellationRequested();
                throw new AddinAccountError(error);
            }
            if (previous.SignedIn && previous.Token != next.Token) await EndSession(previous).ConfigureAwait(false);
            return reply;
        }
        internal async Task<bool> LogoutAsync(AddinLocalState previous)
        {
            if (!Store.Replace(previous, previous.SignOut(false)))
                throw new AddinAccountError("另一个加载项已更改账号，请重新打开账号窗口。");
            return !previous.SignedIn || await EndSession(previous).ConfigureAwait(false);
        }
        private async Task<bool> EndSession(AddinLocalState state)
        {
            var request = Request(state);
            request.Token = state.Token;
            try { return (await post("logout", request, CancellationToken.None).ConfigureAwait(false)).Ok; }
            catch (AddinAccountError error) { return error.Status == 401; }
            catch (HttpRequestException) { return false; }
            catch (OperationCanceledException) { return false; }
        }

        // A transport failure can reuse a recent online proof. Explicit refusals always
        // erase the session. The caller reloads the file after every attempt, including races.
        internal async Task<bool> CheckAsync(AddinLocalState state, bool startup, CancellationToken cancel)
        {
            if (!state.SignedIn) return false;
            var request = Request(state);
            request.Token = state.Token;
            request.Event = startup ? "startup" : "refresh";
            try
            {
                var reply = await post("check", request, cancel).ConfigureAwait(false);
                cancel.ThrowIfCancellationRequested();
                return Store.Replace(state, state.Verified(reply, DateTime.UtcNow, false));
            }
            catch (AddinAccountError error)
            {
                if (error.Temporary) return false;
                if (error.Denied && !Store.Replace(state, state.SignOut(true))) return false;
                throw;
            }
            catch (HttpRequestException) { return false; }
            catch (OperationCanceledException) { cancel.ThrowIfCancellationRequested(); return false; }
        }
    }
}
