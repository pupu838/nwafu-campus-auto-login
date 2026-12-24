using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Campus
{
    internal static class Tests
    {
        static readonly string Root = AppDomain.CurrentDomain.BaseDirectory;
        static readonly string Work = Path.Combine(Path.GetTempPath(), "nwafu-test-" + Guid.NewGuid().ToString("N"));
        internal static void Log(string text) => File.AppendAllText(Path.Combine(Root,"results-" + System.Diagnostics.Process.GetCurrentProcess().Id + ".log"), text + Environment.NewLine);
        static void Expect(bool ok, string name)
        {
            if (!ok) throw new Exception("Failed: " + name);
            Log("PASS " + name);
        }

        [STAThread]
        static int Main()
        {
            int code = 1;
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            using (var signal = new EventWaitHandle(false,EventResetMode.AutoReset))
            using (var form = new Client(signal))
            {
                form.BeginInvoke(new Action(async () => {
                    try
                    {
                        await Run(form);
                        Log("Completed");
                        code = 0;
                    }
                    catch (Exception ex) { Log(ex.ToString()); }
                    finally { Application.ExitThread(); }
                }));
                Application.Run();
            }
            return code;
        }
        static async Task Run(Client form)
        {
            Expect(Client.SwapPriority(Client.ParseOrder("2,0,3,1"),0,1)[0]==0,"priority");
            Expect(Client.Switchable(Result.Busy) && !Client.Switchable(Result.Blocked) && !Client.Switchable(Result.Rejected),"switch policy");
            Directory.CreateDirectory(Work);
            foreach (Result first in Enum.GetValues(typeof(Result)))
            {
                int calls = 0;
                var result = await Portal.WithRetry(() => Task.FromResult(++calls == 1 ? first : Result.Online), CancellationToken.None, 1);
                bool retry = first == Result.Unreachable;
                if (calls != (retry ? 2 : 1) || result != (retry ? Result.Online : first)) throw new Exception("retry " + first);
            }
            int attempts = 0;
            await Portal.WithRetry(() => { attempts++; return Task.FromResult(Result.Unreachable); }, CancellationToken.None, 1);
            Expect(attempts == 2, "retry only before submission, once");
            try
            {
                await Portal.WithRetry(() => Task.FromResult(Result.Unreachable), new CancellationToken(true));
                throw new Exception("retry ignored cancellation");
            }
            catch (OperationCanceledException) { Log("PASS cancelled retry"); }
            File.WriteAllText(Path.Combine(Work,"config.json"),"{\"auth_probe_interval_sec\":85,\"poll_interval_sec\":1}");
            var cfg = Settings.Read(Work);
            Expect(cfg.Interval == 85 && !cfg.Monitoring, "migration");
            cfg.Interval = 23;
            cfg.Monitoring = true;
            cfg.Save(Work);
            cfg.Save(Work);
            cfg = Settings.Read(Work);
            Expect(cfg.Interval == 23 && cfg.Monitoring, "settings roundtrip");
            Expect(Startup.Command(@"E:\a b\校.exe") == "\"E:\\a b\\校.exe\" --autostart","startup command");
            Expect(!Portal.Trusted("http://portal.nwafu.edu.cn") && !Portal.Trusted("https://portal.nwafu.edu.cn.example.com/") &&
                !Portal.Trusted("https://portal.nwafu.edu.cn:9000") && Portal.Trusted(Portal.Url), "origin");
            Expect(!form.Visible && form.Controls.OfType<TextBox>().Count() == 3, "silent panel");
            foreach (Control control in form.Controls) { var h = control.Handle; }
            using (var png = new Bitmap(form.Width,form.Height))
            {
                form.DrawToBitmap(png,new Rectangle(Point.Empty,form.Size));
                png.Save(Path.Combine(Root,"panel.png"));
            }
            form.Preview();
            await form.Exercise(Work);
            string target = "NWAFUAutoLogin/test/" + Guid.NewGuid().ToString("N");
            var account = new Account("sample","A'\"中文\\!");
            try
            {
                Vault.Save(account,target);
                try { Expect(Vault.Read(target)?.Password == account.Password, "isolated credential"); }
                finally { Vault.Remove(target); }
                Expect(Vault.Read(target) == null,"isolated delete");
            }
            catch (System.ComponentModel.Win32Exception e) { Log("Vault unavailable: " + e.NativeErrorCode); }

            try
            {
                for (int i = 0; i < 3; i++) Log("NWAFU connected: " + await Task.Run(Wifi.OnCampus));
            }
            catch (System.ComponentModel.Win32Exception e) { Log("WiFi unavailable: " + e.NativeErrorCode); }
            File.WriteAllText(Path.Combine(Root,"inspect.js"),Portal.Inspect);
            File.WriteAllText(Path.Combine(Root,"submit.js"),Portal.Submit(account));
            if (!Environment.GetCommandLineArgs().Contains("--webview")) return;
            const string fields = "<input id=username><input id=password type=password><button id=login>登 录</button>";
            await Page(form, account,"<a>注销</a>" + fields,Result.Online);
            await Page(form, account,fields + @"<script>
                let n=0;
                document.querySelector('#login').onclick=()=>{
                    if (++n>1) document.body.innerText='密码错误';
                    else if (document.querySelector('#username').value==='sample' && document.querySelector('#password').value==='A\'""中文\\!')
                        setTimeout(()=>document.body.innerHTML='<button>注销</button>',1200);
                };</script>",Result.SignedIn);
            await Page(form,account,fields + "<script>document.querySelector('#login').onclick=()=>document.body.innerText='密码错误'</script>",Result.Rejected);
            await Page(form,account,fields,Result.Away,false);
            await Page(form,account,"<form action='https://example.org/'>" + fields + "</form>",Result.Blocked);
            Expect(!form.Visible,"still hidden after authentication");
        }
        static async Task Page(Form form,Account account,string body,Result expected,bool wifi=true)
        {
            string folder = Path.Combine(Work,Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            File.WriteAllText(Path.Combine(folder,"index.html"),"<meta charset=utf-8><body>" + body);
            using (var deadline = new CancellationTokenSource(16000))
            {
                Log("Testing " + expected);
                var actual = await Portal.Authenticate(form,Work,account,deadline.Token,()=>wifi,folder);
                Expect(actual == expected, "portal " + expected + " got " + actual);
            }
        }
    }
}


