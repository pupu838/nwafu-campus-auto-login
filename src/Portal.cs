using System;
using System.ComponentModel;
using System.IO;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace Campus
{
    internal enum Result { Away, Online, SignedIn, Rejected, Unconfirmed, Location, WifiError, Runtime, Blocked, PortalError, Unreachable, Busy, NoInternet }

    internal static class Portal
    {
        internal static bool LastSubmission; internal const string Origin = "https://portal.nwafu.edu.cn";
        internal const string Url = Origin + "/srun_portal_success?ac_id=1&theme=pro";
        static readonly HttpClient Probe = new HttpClient(new HttpClientHandler {
            AllowAutoRedirect = false, UseCookies = false, UseProxy = false
        }) { Timeout = TimeSpan.FromSeconds(5), MaxResponseContentBufferSize = 256 };

        internal static bool Trusted(string address)
        {
            return Uri.TryCreate(address, UriKind.Absolute, out var uri) &&
                uri.Scheme == "https" && uri.IsDefaultPort && uri.Host == "portal.nwafu.edu.cn" && uri.UserInfo == "";
        }

        static readonly HttpClient External = new HttpClient(new HttpClientHandler {
            AllowAutoRedirect=false, UseCookies=false, UseProxy=false
        }) { Timeout=TimeSpan.FromSeconds(5) };
        internal static async Task<bool> Confirm(CancellationToken token)
        {
            return await Connected(token) && await HttpsOk(token);
        }
        static async Task<bool> HttpsOk(CancellationToken token) {
            try {
                using(var r=await External.GetAsync("https://www.baidu.com/",HttpCompletionOption.ResponseHeadersRead,token))
                    return r.StatusCode==System.Net.HttpStatusCode.OK;
            } catch(HttpRequestException){return false;}
              catch(OperationCanceledException) when(!token.IsCancellationRequested){return false;}
        }
        static async Task<bool> Connected(CancellationToken token)
        {
            try
            {
                using (var response = await Probe.GetAsync("http://www.msftconnecttest.com/connecttest.txt", token))
                    return response.IsSuccessStatusCode &&
                        (await response.Content.ReadAsStringAsync()).Trim() == "Microsoft Connect Test";
            }
            catch (HttpRequestException) { return false; }
            catch (OperationCanceledException) when (!token.IsCancellationRequested) { return false; }
        }

        public static async Task<Result> Check(Control parent, string directory, Account account, CancellationToken stop)
        {
            try
            {
                LastSubmission=false; try { return await WithRetry(async () =>
                {
                    if (!await Task.Run(Wifi.OnCampus, stop)) return Result.Away;
                    if (await Connected(stop)) return await HttpsOk(stop) ? Result.Online : Result.NoInternet;
                    stop.ThrowIfCancellationRequested();
                    using (var deadline = CancellationTokenSource.CreateLinkedTokenSource(stop))
                    {
                        deadline.CancelAfter(TimeSpan.FromSeconds(35));
                        var outcome = await Authenticate(parent, directory, account, deadline.Token, Wifi.OnCampus);
                    Audit.Write(directory, "portal="+outcome);
                    if (outcome!=Result.Busy && outcome!=Result.Online && outcome!=Result.SignedIn && outcome!=Result.Unconfirmed) return outcome;
                    await Task.Delay(2000,stop);
                    if (!await Task.Run(Wifi.OnCampus,stop)) return Result.Away;
                    if(await Confirm(stop)) return Result.SignedIn;
                    await Task.Delay(3000,stop);
                    if(await Confirm(stop)) return Result.SignedIn;
                    return outcome==Result.Busy ? Result.Busy : Result.NoInternet;
                    }
                }, stop); } catch(OperationCanceledException) when(!stop.IsCancellationRequested) {
                    Audit.Write(directory, LastSubmission ? "timeout-after-submit" : "timeout-before-submit");
                    if(LastSubmission) return await Confirm(stop) ? Result.SignedIn : Result.NoInternet;
                    return Result.Unconfirmed;
                }
            }
            catch (Win32Exception ex) { return ex.NativeErrorCode == 5 ? Result.Location : Result.WifiError; }
            catch (WebView2RuntimeNotFoundException) { return Result.Runtime; }
            catch (DllNotFoundException) { return Result.Runtime; }
            catch (OperationCanceledException) when (!stop.IsCancellationRequested) { return Result.Unconfirmed; }
        }

        internal static async Task<Result> WithRetry(Func<Task<Result>> attempt, CancellationToken stop, int waitMs = 5000)
        {
            var result = await attempt();
            if (result != Result.Unreachable) return result;
            await Task.Delay(waitMs, stop);
            stop.ThrowIfCancellationRequested();
            return await attempt();
        }

        // Only inspect a visible portal form. Never submit a second time in the same check.
        internal const string Inspect = @"(() => {
            if (location.origin !== 'https://portal.nwafu.edu.cn') return 'blocked';
            const visible = el => el.getClientRects().length && getComputedStyle(el).visibility !== 'hidden';
            const buttons = [...document.querySelectorAll('button,a,input[type=button],input[type=submit],[role=button],#login,#logout')].filter(visible);
            const label = el => (el.innerText || el.value || '').replace(/\s+/g,'');
            if (/已经在线了|账号已在线|帐号已在线|账号已被占用/.test(document.body?.innerText || '')) return 'busy';
            if (buttons.some(b => b.id === 'logout' || /^(注销|注销登录|注销下线|退出登录|下线|登出|logout|signout)$/i.test(label(b)))) return 'online';
            if (/密码错误|密码不正确|账号或密码有误|用户不存在|账号已锁定|认证失败|E2531|E2553|password error/i.test(document.body?.innerText || '')) return 'rejected';
            const fields = [...document.querySelectorAll('input:not(:disabled):not([readonly])')].filter(visible);
            const pass = fields.find(f => f.type === 'password');
            const names = fields.filter(f => /^(text|email|number|tel)$/.test(f.type));
            const user = names.find(f => /user|account|学号|账号|用户名/i.test([f.id,f.name,f.placeholder].join(' '))) || (names.length === 1 && names[0]);
            const login = buttons.find(b => b.id === 'login' || /^(登录|登陆|立即登录|上网登录|login|signin)$/i.test(label(b)));
            if (!user || !pass || !login) return 'waiting';
            /*submit*/
            return 'ready';
        })()";

        internal static string Submit(Account account)
        {
            var json = new JavaScriptSerializer();
            return Inspect.Replace("/*submit*/", @"
                if ([login.form,pass.form,user.form].some(f => f && f.hasAttribute('action') && !/^javascript:\s*;?$/i.test(f.action) && new URL(f.action,location.href).origin !== location.origin)) return 'blocked';
                const fill = (el, text) => {
                    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value').set.call(el,text);
                    for (const event of ['input','change','blur']) el.dispatchEvent(new Event(event,{bubbles:true}));
                };
                fill(user," + json.Serialize(account.User) + @");
                fill(pass," + json.Serialize(account.Password) + @");
                if (login.disabled) return 'waiting';
                login.click();
                return 'submitted';");
        }

        internal static async Task<Result> Authenticate(Control parent, string directory, Account account,
            CancellationToken token, Func<bool> onCampus
#if TEST
            , string fixture = null
#endif
            )
        {
            using (var view = new WebView2 { Visible = false, Width = 1100, Height = 760 })
            {
                view.CreationProperties = new CoreWebView2CreationProperties {
                    UserDataFolder = Path.Combine(directory, "WebView2"), IsInPrivateModeEnabled = true,
                    AdditionalBrowserArguments = "--no-proxy-server"
                };
                parent.Controls.Add(view);
                var handle = view.Handle;
                await view.EnsureCoreWebView2Async();
                token.ThrowIfCancellationRequested();
                var web = view.CoreWebView2;
                var prefs = web.Settings;
                prefs.AreDefaultScriptDialogsEnabled = false;
                prefs.IsPasswordAutosaveEnabled = false;
                prefs.IsGeneralAutofillEnabled = false;
                prefs.IsWebMessageEnabled = false;
                prefs.AreHostObjectsAllowed = false;
                prefs.AreDevToolsEnabled = false;
                bool blocked = false, failed = false, submitted = false, unreachable = false;
                var loading = System.Diagnostics.Stopwatch.StartNew();
                bool loaded = false;
                web.NewWindowRequested += (s, e) => e.Handled = true;
                web.DownloadStarting += (s, e) => e.Cancel = true;
                web.BasicAuthenticationRequested += (s, e) => e.Cancel = true;
                web.ServerCertificateErrorDetected += (s, e) => {
                    e.Action = CoreWebView2ServerCertificateErrorAction.Cancel;
                    blocked = true;
                };
                web.PermissionRequested += (s, e) => e.State = CoreWebView2PermissionState.Deny;
                bool rejected = false, busy = false;
                web.ScriptDialogOpening += (s, e) => {
                    busy |= System.Text.RegularExpressions.Regex.IsMatch(e.Message ?? "", "已经在线了|账号已在线|帐号已在线|账号已被占用");
                rejected |= System.Text.RegularExpressions.Regex.IsMatch(e.Message ?? "", "密码错误|认证失败|账号或密码|E2531|E2553");
                };
                web.ProcessFailed += (s, e) => {
                    if (e.ProcessFailedKind == CoreWebView2ProcessFailedKind.BrowserProcessExited ||
                        e.ProcessFailedKind == CoreWebView2ProcessFailedKind.RenderProcessExited) failed = true;
                };
#if TEST
                web.ProcessFailed += (s,e) => Tests.Log("Browser failure " + e.ProcessFailedKind + " " + e.Reason + " " + e.ExitCode);
#endif
                web.NavigationStarting += (s, e) => {
                    if (!Trusted(e.Uri)) { e.Cancel = true; blocked = true; }
                };
                web.NavigationCompleted += (s, e) => {
#if TEST
                    Tests.Log("Navigation: " + e.WebErrorStatus + " " + e.IsSuccess);
#endif
                    if (e.IsSuccess) loaded = true;
                    else if (e.WebErrorStatus != CoreWebView2WebErrorStatus.OperationCanceled)
                    {
                        if (submitted) failed = true;
                        else unreachable = true;
                    }
                };
#if TEST
                if (fixture == null) throw new InvalidOperationException("Offline tests require a fixture");
                web.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All);
                web.WebResourceRequested += (s, e) => {
                    var page = File.ReadAllBytes(Path.Combine(fixture, "index.html"));
                    Tests.Log("Serving fixture");
                    e.Response = web.Environment.CreateWebResourceResponse(new MemoryStream(page),200,"OK","Content-Type: text/html; charset=utf-8");
                };
                web.Navigate(Origin + "/index.html");
#else
                web.Navigate(Url);
#endif
                while (true)
                {
                    await Task.Delay(450, token);
                    if (blocked) return Result.Blocked;
                    if (rejected) return Result.Rejected;
                    if (busy) return Result.Busy;
                if (failed) return Result.PortalError;
                    if (!submitted && (unreachable || (!loaded && loading.Elapsed.TotalSeconds >= 12)))
                        return Result.Unreachable;
                    if (!Trusted(web.Source)) continue;
                    string state = await web.ExecuteScriptAsync(Inspect);
                    token.ThrowIfCancellationRequested();
                    if (state == "\"busy\"") return Result.Busy;
                if (state == "\"online\"") return submitted ? Result.SignedIn : Result.Online;
                    if (state == "\"rejected\"") return Result.Rejected;
                    if (state == "\"blocked\"") return Result.Blocked;
                    if (state != "\"ready\"" || submitted) continue;
                    if (!await Task.Run(onCampus, token)) return Result.Away;
                    token.ThrowIfCancellationRequested();
                    if (!Trusted(web.Source) || blocked) return Result.Blocked;
                    submitted = true;
                    string result = await web.ExecuteScriptAsync(Submit(account));
                    if (result == "\"blocked\"") return Result.Blocked;
                if (result == "\"busy\"") return Result.Busy;
                if (result == "\"rejected\"") return Result.Rejected;
                    if (result == "\"waiting\"") submitted = false; else if(result == "\"submitted\"") LastSubmission=true;
                }
            }
        }
    }
}


