using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Timer = System.Windows.Forms.Timer;

namespace Campus
{
    internal static class Program
    {
        [DllImport("user32")] static extern bool SetProcessDPIAware();
        [STAThread]
        static void Main(string[] args)
        {
            bool silent = Array.Exists(args, a => a == "--autostart" || a == "--minimized");
            using (var signal = new EventWaitHandle(false, EventResetMode.AutoReset,
                @"Local\NWAFUAutoLogin_ShowPanel", out bool first))
            {
                if (!first) { if (!silent) signal.Set(); return; }
                using (var guard = new Mutex(false, @"Local\NWAFUAutoLogin_SingleInstance", out bool available))
                {
                    if (!available)
                    {
                        if (!silent) MessageBox.Show("旧版仍在运行，请从托盘退出旧版后再打开。", "NWAFU 校园网");
                        return;
                    }
                    SetProcessDPIAware();
                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);
                    using (var client = new Client(signal))
                    {
                        if (!silent) client.Reveal();
                        Application.Run();
                    }
                }
            }
        }
    }

    internal sealed partial class Client : Form
    {
        Func<Account> loadAccount = Vault.Load;
        Action<Account> saveAccount = value => Vault.Save(value);
        Action<bool, string> setStartup = Startup.Set;
        Func<Control,string,Account,CancellationToken,Task<Result>> checkNetwork = Portal.Check;
        string directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "NWAFUAutoLogin");
        readonly Timer timer = new Timer { Interval = 500 };
        readonly NotifyIcon tray;
        readonly ToolStripMenuItem toggleItem, checkItem;
        readonly Label status, info, note;
        readonly TextBox user, password, interval;
        readonly CheckBox startup;
        readonly Button toggle, check, forget;
        readonly Color ink = Color.FromArgb(28, 48, 57), muted = Color.FromArgb(86, 108, 118),
            teal = Color.FromArgb(0, 111, 99), pale = Color.FromArgb(228, 244, 240);
        readonly float scale;
        readonly Font normal, bold, title, small;
        readonly Settings settings = new Settings();
        string savedUser;
        CancellationTokenSource pending;
        DateTime next;
        bool quitting, locked, dirty;
        int failures;

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        static extern IntPtr SendMessage(IntPtr hwnd, int msg, IntPtr parameter, string value);

        int Px(int n) => (int)Math.Round(n * scale);
        T Add<T>(T item, int x, int y, int width, int height) where T : Control
        {
            item.SetBounds(Px(x), Px(y), Px(width), Px(height));
            Controls.Add(item);
            return item;
        }
        Label LabelAt(string text, int x, int y, int w, int h, Font font, Color color) =>
            Add(new Label { Text = text, ForeColor = color, Font = font, BackColor = Color.Transparent,
                TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true, UseMnemonic = false }, x, y, w, h);

        TextBox Field(int x, int y, int w, int max)
        {
            var box = Add(new TextBox { BorderStyle = BorderStyle.None, MaxLength = max, BackColor = Color.White,
                ForeColor = ink, Font = normal }, x + 12, y + 9, w - 24, 22);
            box.Enter += (s, e) => Invalidate();
            box.Leave += (s, e) => Invalidate();
            return box;
        }
        Button Action(string text, int x, int y, int w, int h, Color background, Color foreground, EventHandler handler)
        {
            var b = Add(new Button { Text = text, BackColor = background, ForeColor = foreground,
                Font = bold, Cursor = Cursors.Hand, FlatStyle = FlatStyle.Flat, UseVisualStyleBackColor = false }, x,y,w,h);
            b.FlatAppearance.BorderSize = 0;
            b.Click += handler;
            using (var path = Rounded(0, 0, w, h, 8)) b.Region = new Region(path);
            return b;
        }
        GraphicsPath Rounded(int x, int y, int w, int h, int r)
        {
            var path = new GraphicsPath();
            path.AddArc(Px(x),Px(y),Px(2*r),Px(2*r),180,90);
            path.AddArc(Px(x+w-2*r),Px(y),Px(2*r),Px(2*r),270,90);
            path.AddArc(Px(x+w-2*r),Px(y+h-2*r),Px(2*r),Px(2*r),0,90);
            path.AddArc(Px(x),Px(y+h-2*r),Px(2*r),Px(2*r),90,90);
            path.CloseFigure();
            return path;
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (interval == null) return;
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var panel = Rounded(20, 18, 408, 138, 15))
            using (var bg = new SolidBrush(pale)) g.FillPath(bg, panel);
            using (var pen = new Pen(teal, Px(3)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                for (int i = 0; i < 3; i++)
                {
                    int r = 28 - i * 8;
                    g.DrawArc(pen, Px(65-r), Px(75-r), Px(2*r), Px(2*r), 226, 88);
                }
                using (var dot = new SolidBrush(teal)) g.FillEllipse(dot, Px(62), Px(70), Px(6), Px(6));
            }
            Border(g, user, 30, 199, 388);
            Border(g, password, 30, 279, 388);
            Border(g, interval, 294, 346, 91);
            using (var line = new Pen(Color.FromArgb(227,233,234), scale))
                g.DrawLine(line, Px(30),Px(335),Px(418),Px(335));
        }
        void Border(Graphics g, Control field, int x, int y, int w)
        {
            using (var pen = new Pen(field.Focused ? teal : Color.FromArgb(195,207,211), scale))
            using (var path = Rounded(x, y, w, 39, 8))
                g.DrawPath(pen, path);
        }

        public Client(EventWaitHandle signal)
        {
            AutoScaleMode = AutoScaleMode.None;
            using (var g = CreateGraphics()) scale = g.DpiX / 96f;
            normal = new Font("Microsoft YaHei UI", 10);
            bold = new Font(normal, FontStyle.Bold);
            title = new Font(normal.FontFamily, 15, FontStyle.Bold);
            small = new Font(normal.FontFamily, 9);
            Text = "NWAFU 校园网";
            Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            Font = normal;
            ForeColor = ink;
            BackColor = Color.White;
            ClientSize = new Size(Px(448), Px(553));
            DoubleBuffered = true;
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            CenterToScreen();
            status = LabelAt("自动检查已暂停",101,32,306,34,title,ink);
            info = LabelAt("仅在连接 NWAFU 时尝试登录",102,65,305,24,small,muted);
            toggle = Action("开启自动检查",36,101,182,39,teal,Color.White,Toggle);
            check = Action("立即检查",230,101,182,39,Color.White,teal,Manual);
            Action("账号库",225,165,90,30,Color.White,teal,Pool);
            LabelAt("主账号",28,165,182,30,bold,ink);
            forget = Action("清空全部",324,165,94,30,Color.White,muted,Forget);
            user = Field(30,199,388,128);
            user.AccessibleName = "校园网账号";
            LabelAt("登录密码",28,245,130,30,bold,ink);
            var show = Add(new CheckBox { Text = "显示密码", Font = small, ForeColor = muted },330,246,90,28);
            password = Field(30,279,388,512);
            password.AccessibleName = "登录密码";
            password.UseSystemPasswordChar = true;
            show.CheckedChanged += (s, e) => password.UseSystemPasswordChar = !show.Checked;
            VisibleChanged += (s, e) => { if (!Visible) show.Checked = false; };
            LabelAt("检查间隔",28,346,150,38,bold,ink);
            interval = Field(294,346,91,5);
            interval.AccessibleName = "检查间隔（秒）";
            interval.TextAlign = HorizontalAlignment.Center;
            LabelAt("秒",393,346,32,38,normal,muted);
            startup = Add(new CheckBox { Text = "开机自启（登录 Windows 后在托盘运行）",
                Font = normal, ForeColor = ink, Cursor = Cursors.Hand },31,395,385,32);
            note = LabelAt("关闭窗口后，程序会留在系统托盘。",28,432,394,32,small,muted);
            Action("退出程序",28,480,108,44,Color.FromArgb(242,245,246),muted,Quit);
            AcceptButton = Action("保存设置",151,480,267,44,teal,Color.White,(s,e) => Save());
            var menu = new ContextMenuStrip();
            menu.Items.Add("打开控制面板",null,(s,e) => Reveal());
            toggleItem = new ToolStripMenuItem("开启自动检查",null,Toggle);
            checkItem = new ToolStripMenuItem("立即检查",null,Manual);
            menu.Items.Add(toggleItem);
            menu.Items.Add(checkItem);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("退出程序",null,Quit);
            tray = new NotifyIcon { Icon = Icon, Text = Text, ContextMenuStrip = menu, Visible = true };
            tray.MouseClick += (s,e) => { if (e.Button == MouseButtons.Left) Reveal(); };
            var handle = Handle;
#if !TEST
            try
            {
                settings = Settings.Read(directory);
                if(File.Exists(OrderPath))order=ParseOrder(File.ReadAllText(OrderPath));
                loadAccount=()=>ReadSlot(order[0]);
                saveAccount=value=>Vault.Save(value,Key(order[0]));
                startup.Checked = Startup.Enabled;
                savedUser = loadAccount()?.User;
                user.Text = savedUser ?? "";
                if (savedUser == null) settings.Monitoring = false;
                if (settings.Monitoring) status.Text = "自动检查已开启";
            }
            catch { settings.Monitoring = false; Message("读取失败，请检查本机凭据或重新保存设置。",true); }
#endif
            interval.Text = settings.Interval.ToString();
            Hint();
            foreach (var box in new[] {user,password,interval})
                box.TextChanged += (s,e) => Changed();
            startup.CheckedChanged += (s,e) => Changed();
            user.TextChanged += (s,e) => Hint();
            UpdateActions();
            timer.Tick += (s,e) => {
                if (signal.WaitOne(0)) Reveal();
                if (settings.Monitoring && !locked && pending == null && DateTime.UtcNow >= next) Run();
            };
            timer.Start();
        }

        void Hint()
        {
            bool same = savedUser != null && savedUser == user.Text.Trim();
            SendMessage(password.Handle, 0x1501, IntPtr.Zero, same ? "已保存，留空保持原密码" : "请输入校园网密码");
            forget.Enabled = savedUser != null;
        }
        void Changed() { dirty = true; Message("有未保存的修改",false); }
        void Message(string text, bool error)
        {
            note.ForeColor = error ? Color.FromArgb(177,68,41) : muted;
            note.Text = text;
        }
        void UpdateActions()
        {
            toggleItem.Text = toggle.Text = settings.Monitoring ? "暂停自动检查" : "开启自动检查";
            checkItem.Enabled = check.Enabled = pending == null;
            tray.Text = "NWAFU · " + status.Text;
        }
        void Display(string text, string detail)
        {
            status.Text = text;
            info.Text = detail;
            UpdateActions();
        }

        bool Save()
        {
            string name = user.Text.Trim();
            if (!int.TryParse(interval.Text, out int seconds) || seconds < 5 || seconds > 86400)
            { Message("检查间隔请填 5 到 86400 之间的整数秒。",true); return false; }
            if (name == "" && (password.Text != "" || savedUser != null))
            { Message("请输入账号，移除已存信息请点「账号库」。",true); return false; }
            if (name != "" && name != savedUser && password.Text == "")
            { Message("新账号需要同时填写密码。",true); return false; }

            bool replaced = password.Text.Length != 0;
            try
            {
                if (replaced)
                {
                    pending?.Cancel();
                    saveAccount(new Account(name, password.Text));
                    savedUser = name;
                    password.Clear();
                    Hint();
                    failures = 0;
                    locked = false;
                    next = DateTime.MinValue;
                }
            }
            catch { Message("账号未保存，请检查 Windows 凭据管理器。",true); return false; }
            try
            {
                new Settings { Interval = seconds, Monitoring = settings.Monitoring }.Save(directory);
                if (!replaced && settings.Interval != seconds) next = DateTime.UtcNow.AddSeconds(seconds);
                settings.Interval = seconds;
            }
            catch { Message("检查间隔未保存，请检查本地文件夹权限。",true); return false; }
            try { setStartup(startup.Checked, Application.ExecutablePath); }
            catch { Message("开机启动设置未生效，请检查启动项权限。",true); return false; }
            dirty = false;
            Message(settings.Monitoring ? "设置已保存，自动检查已开启。" : "设置已保存。点击「开启自动检查」开始运行。",false);
            return true;
        }

        void Toggle(object sender, EventArgs e)
        {
            bool start = !settings.Monitoring;
            if (start && !Ready()) return;
            if (!start) pending?.Cancel();
            settings.Monitoring = start;
            locked = false;
            failures = 0;
            next = DateTime.MinValue;
            try { settings.Save(directory); }
            catch { Message("本次开关已生效，但未能保存到下次启动。",true); }
            if (!start) Display("自动检查已暂停","仍可点击「立即检查」执行一次");
            else { UpdateActions(); Run(); }
            if (!dirty && note.ForeColor == muted)
                Message(start ? "关闭窗口后，自动检查会在托盘继续运行。" : "再次开启前，程序不会自动检查。", false);
        }
        bool Ready()
        {
            if (dirty && !Save()) { Reveal(); return false; }
            if (savedUser != null) return true;
            Reveal();
            Message("请先填写校园网账号和密码。",true);
            user.Focus();
            return false;
        }
        void Manual(object sender, EventArgs e)
        {
            if (pending == null && Ready()) { locked = false; failures = 0; Run(); }
        }
        void Forget(object sender, EventArgs e)
        {
            if (MessageBox.Show(this,"清除主账号及全部备用账号和密码，并暂停自动检查？",
                Text,MessageBoxButtons.OKCancel,MessageBoxIcon.Question) != DialogResult.OK) return;
            pending?.Cancel();
            if (settings.Monitoring) Toggle(this, e);
            try { Vault.Forget(); for(int i=1;i<=3;i++) Vault.Remove(Key(i)); }
            catch { Message("清除未完成，请检查 Windows 凭据管理器。",true); return; }
            savedUser = null;
            user.Clear();
            password.Clear();
            Hint();
            Display("自动检查已暂停","请填写账号和密码后再开启");
            Message("已清除本机保存的校园网账号和密码。",false);
        }

        async void Run()
        {
            if (pending != null || quitting) return;
            var request = pending = new CancellationTokenSource();
            Display("正在检查…","仅在 NWAFU 网络内进行认证");
            Result result;
            try
            {
                var account = loadAccount();
                if (account == null || account.User != savedUser)
                {
                    locked = true;
                    Display("请重新保存账号","Windows 凭据不可用，自动检查已挂起");
                    return;
                }
                result = await Failover(account,request.Token);
                if(result!=Result.Online) Audit.Write(directory,"check="+result);
            }
            catch (Exception ex) { Audit.Write(directory,"error="+ex.GetType().Name); result = Result.PortalError; }
            finally
            {
                pending = null;
                request.Dispose();
                if (!quitting) UpdateActions();
            }
            if (quitting) return;
            if (request.IsCancellationRequested)
            {
                if (!settings.Monitoring) Display("自动检查已暂停", "仍可点击「立即检查」执行一次");
                return;
            }
            string text, detail;
            switch (result)
            {
                case Result.Online: text = "网络已连通"; detail = "已连接 NWAFU"; break;
                case Result.SignedIn: text = "校园网登录成功"; detail = "已通过校园网认证"; break;
                case Result.Away: text = "未连接 NWAFU"; detail = "本次未提交账号密码"; break;
                case Result.Location: text = "无法读取 Wi-Fi"; detail = "请检查 Windows 定位权限"; break;
                case Result.WifiError: text = "无法读取 Wi-Fi"; detail = "请检查无线网卡和 WLAN 服务"; break;
                case Result.Runtime: text = "缺少 WebView2"; detail = "请安装或修复 WebView2 运行时"; break;
                case Result.Blocked: text = "已拦截异常跳转"; detail = "请核对校园网认证地址"; break;
                case Result.Rejected: text = "认证未通过"; detail = "请检查账号密码，再点立即检查"; break;
                case Result.Busy: text="提示已在线，外网未通过"; detail="请检查账号占用及备用账号"; break;
                case Result.NoInternet: text="外网验证未通过"; detail="未确认本机可以上网"; break;
                case Result.Unconfirmed: text = "未确认登录结果"; detail = "请检查认证页或网络连接"; break;
                case Result.Unreachable: text = "认证页无法打开"; detail = "已重试，请检查 TUN 或校园网 DNS"; break;
                default: text = "无法完成认证"; detail = "请检查认证页或 WebView2"; break;
            }
            bool failed = result != Result.Online && result != Result.SignedIn && result != Result.Away;
            failures = failed ? Math.Min(failures + 1, 5) : 0;
            int delay = failed ? Math.Max(settings.Interval, Math.Min(120,60 << (failures - 1))) : settings.Interval;
            next = DateTime.UtcNow.AddSeconds(delay);
            if(failed) Audit.Write(directory,"delay_seconds="+delay);
            if (result == Result.Rejected || result == Result.Blocked)
            {
                settings.Monitoring = false;
                try { settings.Save(directory); } catch { Message("暂停状态无法保存。", true); }
            }
            Display(text, DateTime.Now.ToString("HH:mm:ss") + "  ·  " + detail);
        }
        public void Reveal()
        {
            Show();
            WindowState = FormWindowState.Normal;
            Activate();
        }
        void Quit(object sender, EventArgs e)
        {
            quitting = true;
            Close();
        }
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!quitting && e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
                return;
            }
            quitting = true;
            timer.Stop();
            pending?.Cancel();
            tray.Visible = false;
            base.OnFormClosing(e);
            Application.ExitThread();
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                timer?.Dispose();
                tray?.ContextMenuStrip?.Dispose();
                tray?.Dispose();
                normal?.Dispose(); bold?.Dispose(); small?.Dispose(); title?.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}


