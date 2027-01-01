using System;
using System.IO;
using System.Net.Http;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

#if WPS_WORD
namespace WordUpdater
#else
namespace Excel_Iterate
#endif
{
    // Uses an isolated encrypted file and synthetic transport. No WPS, real credentials or website.
    internal static class AddinAccountProbe
    {
        private static int assertions;
        private static void Require(bool value, string test)
        {
            if (!value) throw new Exception("Account probe: " + test);
            assertions++;
        }
        private static AddinReply Reply(string json)
        {
            using (var input = new MemoryStream(Encoding.UTF8.GetBytes(json)))
                return AddinAccountHttp.Parse(input);
        }
        private static string Wire(AddinRequest body)
        {
            using (var output = new MemoryStream())
            {
                new DataContractJsonSerializer(typeof(AddinRequest)).WriteObject(output, body);
                return Encoding.UTF8.GetString(output.ToArray());
            }
        }
        private static void Verify(string path)
        {
            string machine = new string('a', 64);
            var first = new AddinAccountStore(path, machine);
            var other = new AddinAccountStore(path, machine);
            AddinLocalState initial = null, shared = null;
            Parallel.Invoke(() => initial = first.Load(), () => shared = other.Load());
            Require(!initial.SignedIn && !shared.SignedIn && initial.Generation == shared.Generation, "silent startup");
            Require(Regex.IsMatch(initial.DeviceKey, "^[0-9a-f]{64}$") && initial.DeviceKey == shared.DeviceKey, "shared key");
            var none = CancellationToken.None;
            var limited = Reply(@"{""message"":""请稍后再试"",""retry_after"":60}");
            Require(new AddinAccountError(limited.Message, 429, limited.RetryAfter).Message.Contains("60"), "send cooldown");
            string expected = "login", session = "token-synthetic-1", lastLogout = null;
            int checks = 0, fail = 0;
            bool offline = false, mailFailed = true;
            var accepted = Reply(@"{""ok"":true,""username"":""tester"",""nickname"":""示例"",""trust_until"":""2030-01-01T09:00:00+08:00""}");
            Func<string, AddinRequest, CancellationToken, Task<AddinReply>> respond = (action, request, cancellation) =>
            {
                string wire = Wire(request);
                Require(request.DeviceKey == initial.DeviceKey && request.MachineId == machine &&
                    request.DeviceName == Environment.MachineName && request.SystemName.StartsWith("Windows "), "identity");
#if WPS_WORD
                Require(request.Client == "word", "word product");
#else
                Require(request.Client == "excel", "excel product");
#endif
                Require(Regex.IsMatch(request.Version, @"^\d+\.\d+\.\d+$"), "three part version");
                if (action == "logout")
                {
                    lastLogout = request.Token;
                    Require(!wire.Contains("password"), "logout only uses token");
                    if (offline) throw new HttpRequestException();
                    return Task.FromResult(Reply(@"{""ok"":true}"));
                }
                Require(action == expected, "protocol sequence");
                if (action == "check")
                {
                    Require(request.Token == session && !wire.Contains("password"), "saved token");
                    Require(request.Event == (checks++ == 0 ? "startup" : "refresh"), "check event");
                    if (offline) throw new HttpRequestException();
                    if (fail != 0) throw new AddinAccountError("denied", fail);
                    return Task.FromResult(accepted);
                }
                if (action == "login")
                {
                    Require(request.Identifier == "test@example.invalid" && request.Password == "test-password" &&
                        !wire.Contains("token") && wire.Contains("\"identifier\""), "password stage");
                    if (mailFailed) throw new AddinAccountError("验证码发送失败，请稍后重试", 503);
                    if (session == "token-synthetic-1")
                        return Task.FromResult(Reply(@"{""device_required"":true,""challenge"":""abc"",""masked_email"":""t***@example.invalid""}"));
                }
                if (action == "verify")
                {
                    Require(!wire.Contains("password") && request.Challenge == "abc", "challenge binding");
                    if (request.Code != "012345") throw new AddinAccountError("wrong code", 400);
                }
                return Task.FromResult(new AddinReply { Ok = true, Username = "tester", Token = session,
                    Nickname = "示例", TrustUntil = accepted.TrustUntil });
            };
            var service = new AddinAccountService(first, respond);
            try { service.LoginAsync(initial, "test@example.invalid", "test-password", null, null, none).GetAwaiter().GetResult();
                throw new Exception("SMTP failure unlocked add-in"); }
            catch (AddinAccountError error)
            {
                Require(error.Status == 503 && !other.Load().SignedIn && other.Load().Generation == initial.Generation,
                    "SMTP error retains unsigned identity for retry");
            }
            mailFailed = false;
            var pending = service.LoginAsync(initial, " test@example.invalid ", "test-password", null, null, none)
                .GetAwaiter().GetResult();
            Require(pending.DeviceRequired && pending.MaskedEmail.StartsWith("t***") && !other.Load().SignedIn, "pending");
            expected = "verify";
            try { service.LoginAsync(initial, null, null, pending.Challenge, "000000", none).GetAwaiter().GetResult();
                throw new Exception("invalid code accepted"); }
            catch (AddinAccountError) { Require(!other.Load().SignedIn, "wrong code remains locked"); }
            service.LoginAsync(initial, null, null, pending.Challenge, "012345", none).GetAwaiter().GetResult();
            var signed = other.Load();
            Require(signed.Token == session && signed.DisplayName == "示例（tester）", "login shared across hosts");
            string file = Encoding.UTF8.GetString(File.ReadAllBytes(path));
            Require(!file.Contains(session) && !file.Contains(initial.DeviceKey) && !file.Contains("tester") &&
                !file.Contains("test-password"), "encrypted at rest");
            DateTime verified = new DateTime(signed.VerifiedTicks, DateTimeKind.Utc);
            Require(signed.CanUse(verified) && signed.CanUse(verified.AddDays(7).AddTicks(-1)) &&
                !signed.CanUse(verified.AddDays(7)) && !signed.CanUse(verified.AddSeconds(-1)), "offline bounds");
            expected = "check";
            Require(service.CheckAsync(signed, true, none).GetAwaiter().GetResult(), "online startup");
            Require(service.CheckAsync(signed, false, none).GetAwaiter().GetResult(), "hourly refresh");
            var fresh = other.Load();
            Require(fresh.Token == signed.Token && fresh.Generation == signed.Generation, "refresh keeps generation");
            offline = true;
            Require(!service.CheckAsync(signed, false, none).GetAwaiter().GetResult() &&
                other.Load().VerifiedTicks == fresh.VerifiedTicks, "offline does not refresh deadline");
            offline = false;
            fail = 503;
            Require(!service.CheckAsync(signed, false, none).GetAwaiter().GetResult() && other.Load().SignedIn, "temporary failure");

            var late = new TaskCompletionSource<AddinReply>();
            var delayed = new AddinAccountService(other, (action, body, token) => late.Task);
            var check = delayed.CheckAsync(signed, false, none);
            session = "token-synthetic-2";
            expected = "login";
            service.LoginAsync(signed, "test@example.invalid", "test-password", null, null, none).GetAwaiter().GetResult();
            Require(other.Load().Token == session && lastLogout == signed.Token, "switch before old session logout");
            late.SetResult(accepted);
            Require(!check.GetAwaiter().GetResult() && first.Load().Token == session, "stale reply cannot overwrite switch");
            var switched = first.Load();
            Require(service.LogoutAsync(switched).GetAwaiter().GetResult() && lastLogout == session, "remote logout");
            Require(!other.Load().SignedIn && other.Load().DeviceKey == signed.DeviceKey && !other.Load().Revoked, "trust retained");
            Require(!first.Replace(switched, switched.Verified(accepted, DateTime.UtcNow, false)), "logout cannot be undone by stale check");
            foreach (int status in new[] { 401, 403 })
            {
                expected = "login";
                service.LoginAsync(first.Load(), "test@example.invalid", "test-password", null, null, none).GetAwaiter().GetResult();
                expected = "check";
                fail = status;
                try { service.CheckAsync(other.Load(), false, none).GetAwaiter().GetResult();
                    throw new Exception("revocation ignored"); }
                catch (AddinAccountError error) { Require(error.Status == status, "explicit rejection"); }
                Require(!first.Load().SignedIn && first.Load().Revoked, "forced signout");
            }
            expected = "login";
            service.LoginAsync(first.Load(), "test@example.invalid", "test-password", null, null, none).GetAwaiter().GetResult();
            offline = true;
            Require(!service.LogoutAsync(other.Load()).GetAwaiter().GetResult() && !first.Load().SignedIn, "offline logout locks locally");
            File.WriteAllText(path, "corrupt");
            Require(!first.Load().SignedIn && other.Load().DeviceKey != signed.DeviceKey, "corrupt state fails closed");
        }
        private static int Main()
        {
            string path = Path.Combine(Path.GetTempPath(), "XyCabin-probe-" + Guid.NewGuid().ToString("N") + ".bin");
            try
            {
                Verify(path);
                Console.WriteLine("PASS AddinAccountProbe: " + assertions + " checks (isolated DPAPI and simulated API)");
                return 0;
            }
            finally
            {
                File.Delete(path);
                File.Delete(path + ".lock");
            }
        }
    }
}
