// 办公工具箱 · Office 启动助手。
// 微软不让没有上架的网页加载项自己出现在功能区，所以每次启动 Word / Excel / PowerPoint 时，
// 由这个很小的 COM 加载项打开一份带有“办公工具箱”侧栏引用的空白文件，让 Office 载入加载项，再把这份文件关掉。
// 这份文件的窗口从一出现就被藏起来（不在屏幕上画出来），用户看不到，正在用的文件也还是当前文件。
// 不读也不改用户的文档。设置在 starter.cfg（key=value），日志在 starter.log。
using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Automation;
using Timer = System.Windows.Forms.Timer;

[assembly: AssemblyTitle("OfficeToolboxStarter")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: ComVisible(false)]

namespace OfficeToolbox
{
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object application, [In] int connectMode, [In, MarshalAs(UnmanagedType.IDispatch)] object addInInst, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] int removeMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    // 只用来拿到功能区的控制对象（切回“开始”），不加任何按钮。
    [ComImport, Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility { [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)] string GetCustomUI([In, MarshalAs(UnmanagedType.BStr)] string ribbonId); }

    // 只放用到的几个 Windows 函数。
    static class Win
    {
        public delegate bool EnumProc(IntPtr h, IntPtr l);
        [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
        [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h, uint flags);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
        [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint msg, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] public static extern bool IsZoomed(IntPtr h);
        [DllImport("user32.dll")] public static extern bool EnumThreadWindows(uint thread, EnumProc cb, IntPtr l);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder sb, int n);
        [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
        [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; }
        [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr l);
        [DllImport("user32.dll")] public static extern bool GetCursorPos(out POINT p);
        [DllImport("user32.dll")] public static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll")] public static extern bool ScreenToClient(IntPtr h, ref POINT p);
        [DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr h, int attribute, ref int value, int size);
        [DllImport("winmm.dll")] public static extern uint timeBeginPeriod(uint ms);
        [DllImport("winmm.dll")] public static extern uint timeEndPeriod(uint ms);

        public static List<IntPtr> OfThread(uint thread)
        {
            var list = new List<IntPtr>();
            EnumThreadWindows(thread, delegate(IntPtr h, IntPtr l) { list.Add(h); return true; }, IntPtr.Zero);
            return list;
        }
        public static string Class(IntPtr h) { var sb = new StringBuilder(256); GetClassName(h, sb, 256); return sb.ToString(); }
        // DWMWA_CLOAK：窗口照常存在、Office 当它是显示着的，只是系统不把它画到屏幕上，任务栏和 Alt+Tab 里也没有。
        public static int Cloak(IntPtr h, bool on) { int v = on ? 1 : 0; return DwmSetWindowAttribute(h, 13, ref v, 4); }
    }

    [ComVisible(true), Guid("3C0E6B5E-6C1B-4B1E-9C55-0FF1CE7001B1"), ProgId("OfficeToolbox.Starter"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Starter : IDTExtensibility2, IRibbonExtensibility
    {
        object app; object ribbon; string host = ""; string frameClass = ""; object helper; Timer timer; int step; int tries; int leaves; bool done; bool waitLogged;
        uint uiThread; volatile IntPtr helperWindow = IntPtr.Zero; volatile bool opening; volatile bool watching;
        readonly HashSet<IntPtr> before = new HashSet<IntPtr>();
        readonly List<IntPtr> cloaked = new List<IntPtr>();
        readonly string dir = BaseDir();
        // Location 是文件真正所在的位置；文件夹名里有 #、% 或中文时，从 CodeBase 网址倒推会出错。
        // DLL 放在 bin-xxxx 子文件夹里（Office 开着时旧的 DLL 换不掉，新版放进新的子文件夹），设置、日志和空白文件在上一层。
        static string BaseDir()
        {
            string file = "";
            try { file = Assembly.GetExecutingAssembly().Location; } catch { }
            if (string.IsNullOrEmpty(file)) file = new Uri(Assembly.GetExecutingAssembly().CodeBase).LocalPath;
            string own = Path.GetDirectoryName(file);
            return Path.GetFileName(own).StartsWith("bin-", StringComparison.OrdinalIgnoreCase) ? Path.GetDirectoryName(own) : own;
        }
        Dictionary<string, string> cfg = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        void Log(string text) { try { File.AppendAllText(Path.Combine(dir, "starter.log"), DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff ") + host + " " + text + "\r\n"); } catch { } }
        string Text(string key, string fallback) { string v; return cfg.TryGetValue(key, out v) && v != "" ? v : fallback; }
        int Num(string key, int fallback) { string v; int n; return cfg.TryGetValue(key, out v) && int.TryParse(v, out n) ? n : fallback; }
        bool Flag(string key, bool fallback) { string v; return cfg.TryGetValue(key, out v) ? v == "1" || v.Equals("true", StringComparison.OrdinalIgnoreCase) : fallback; }
        void LoadCfg()
        {
            try { foreach (var line in File.ReadAllLines(Path.Combine(dir, "starter.cfg"))) { var i = line.IndexOf('='); if (i > 0 && !line.TrimStart().StartsWith("#")) cfg[line.Substring(0, i).Trim()] = line.Substring(i + 1).Trim(); } } catch { }
        }
        // 日志只是排查用：太大了就清掉重来。
        void TrimLog() { try { var f = new FileInfo(Path.Combine(dir, "starter.log")); if (f.Exists && f.Length > 200 * 1024) f.Delete(); } catch { } }

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            app = application;
            try { string name = Convert.ToString(Get(app, "Name")); host = name.Contains("Word") ? "word" : name.Contains("Excel") ? "excel" : name.Contains("PowerPoint") ? "powerpoint" : ""; } catch { }
            frameClass = host == "word" ? "OpusApp" : host == "excel" ? "XLMAIN" : "PPTFrameClass";
            LoadCfg(); TrimLog();
            // 由别的程序在后台启动的 Office（批量转换、邮件合并、嵌在别的软件里）不去打扰。
            // 这种启动方式命令行里带 /automation 或 -Embedding；用户自己打开的没有。
            string by = AutomationSwitch();
            Log("connected mode=" + connectMode + (by != "" ? " started by another program (" + by + "): doing nothing" : ""));
            if (by != "") { done = true; return; }
            if (connectMode != 1) Begin(); // 1 = 随程序启动，等 OnStartupComplete；其他情况（启动后才被启用）现在就开始
        }
        public void OnStartupComplete(ref Array custom) { Begin(); }
        public void OnDisconnection(int removeMode, ref Array custom) { Finish(); app = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Finish(); }

        void Begin()
        {
            if (done || host == "" || !Flag("enabled", true)) return; done = true;
            uiThread = Win.GetCurrentThreadId();
            timer = new Timer(); timer.Interval = Math.Max(100, Num("delayMs", 700)); timer.Tick += Tick; timer.Start();
        }
        // 功能区只认这两个名字的方法：GetCustomUI 交一份空的定义，OnRibbon 收下控制对象。
        public string GetCustomUI(string ribbonId) { return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\" onLoad=\"OnRibbon\"/>"; }
        public void OnRibbon(object control) { ribbon = control; }

        void Stop() { try { if (timer != null) { timer.Stop(); timer.Dispose(); timer = null; } } catch { } }
        void Finish() { Stop(); StopTending(); try { Close(); } catch { } Release(); Uncloak(); }

        static string AutomationSwitch()
        {
            try
            {
                foreach (string a in Environment.GetCommandLineArgs())
                {
                    string t = a.Trim().ToLowerInvariant();
                    if (t == "/automation" || t == "-automation" || t == "/embedding" || t == "-embedding") return t;
                }
            }
            catch { }
            return "";
        }

        // 用户有没有打开着的文件。只停在“开始画面”时还没有：这时打开辅助文件会把开始画面顶掉，所以等用户开了文件再载入。
        // PowerPoint 正在放映时也等：不在放映中间开文件。
        bool HasDocument()
        {
            try
            {
                if (host == "word") return Count("Documents") > 0;
                if (host == "excel") return Get(app, "ActiveWorkbook") != null;
                return Count("Windows") > 0 && Count("SlideShowWindows") == 0;
            }
            catch { return false; }
        }
        int Count(string collection) { return Convert.ToInt32(Get(Get(app, collection), "Count")); }
        int Documents() { try { return Count(host == "word" ? "Documents" : host == "excel" ? "Workbooks" : "Presentations"); } catch { return -1; } }
        static string Describe(Exception ex) { while (ex.InnerException != null) ex = ex.InnerException; return ex.GetType().Name + ": " + ex.Message.Replace("\r", " ").Replace("\n", " "); }

        void Tick(object sender, EventArgs e)
        {
            try
            {
                timer.Stop();
                if (step == 0)
                {
                    if (!HasDocument())
                    {
                        if (!waitLogged) { waitLogged = true; Log("no document yet: waiting"); }
                        timer.Interval = 1000; timer.Start(); return;
                    }
                    // Office 可能正开着提示窗口，或者用户正在单元格里打字，这时打不开文件：隔 3 秒再试，试够次数就放弃（下次启动再来）。
                    try { Open(); }
                    catch (Exception ex)
                    {
                        Uncloak(); tries++; Log("open failed (" + tries + ") " + Describe(ex));
                        if (tries < Math.Max(1, Num("tries", 20))) { timer.Interval = 3000; timer.Start(); } else Stop();
                        return;
                    }
                    step = 1; tries = 0; Tend();
                    if (helper != null && Flag("close", true)) { timer.Interval = Math.Max(500, Num("holdMs", 8000)); timer.Start(); } else Stop();
                }
                else if (step == 1)
                {
                    // 用户已经把自己的窗口都关了：平时关掉最后一个窗口，程序就退出；现在只剩看不见的辅助文件，替它退出，不留在后台。
                    bool alone = OnlyHelperLeft();
                    // Excel 正开着提示窗口、或者正在单元格里打字时关不掉：过一秒再关，不要半路放弃。
                    try { Close(); }
                    catch (Exception ex)
                    {
                        tries++; if (tries == 1 || tries == 30) Log("close failed (" + tries + ") " + Describe(ex));
                        if (tries < 30) { timer.Interval = 1000; timer.Start(); return; }
                        Release();
                    }
                    step = 2;
                    if (alone) { step = 3; Leave(true); return; }
                    timer.Interval = 400; timer.Start();
                }
                else if (step == 3) Leave(false);
                else { Uncloak(); Stop(); }
            }
            catch (Exception ex) { Log("error " + Describe(ex)); Finish(); }
        }

        // 用户已经不用这个程序了，替它退出。PowerPoint 收到 Quit 有时不退（关完文件还留着一个空窗口），
        // 所以隔一会儿再看：还在就像用户点右上角的叉那样，把剩下的空窗口关掉。这中间用户又打开了文件，就不再退出。
        void Leave(bool first)
        {
            if (first)
            {
                Log("the user closed everything else: quitting");
                timer.Interval = 1500; timer.Start(); // 先排好下一次检查：Quit 成功的话，Office 会先通知我们停下
                try { Call(app, "Quit", new object[0], new string[0]); } catch (Exception ex) { Log("quit failed " + Describe(ex)); }
                return;
            }
            if (Documents() > 0) { Log("a file was opened again: staying"); Uncloak(); Stop(); return; }
            if (++leaves > 5) { Log("could not quit: showing the window again"); Uncloak(); Stop(); return; }
            foreach (IntPtr h in Win.OfThread(uiThread))
                if (Win.Class(h) == frameClass && Win.IsWindowVisible(h)) { Log("still running: closing the empty window"); Win.PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero); }
            timer.Interval = 1500; timer.Start();
        }

        static object Get(object o, string name) { return o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, null); }
        static void Set(object o, string name, object value) { o.GetType().InvokeMember(name, BindingFlags.SetProperty, null, o, new[] { value }); }
        static object Call(object o, string name, object[] args, string[] names)
        {
            return o.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, o, args, null, null, names);
        }

        static IntPtr Handle(object window)
        {
            if (window == null) return IntPtr.Zero;
            try { IntPtr h = new IntPtr(Convert.ToInt64(Get(window, "Hwnd"))); IntPtr root = Win.GetAncestor(h, 2); return root != IntPtr.Zero ? root : h; } catch { return IntPtr.Zero; }
        }
        object HelperWindowObject()
        {
            try { return ((dynamic)helper).Windows[1]; } catch { }
            try { if (host == "word") return Get(helper, "ActiveWindow"); } catch { }
            return null;
        }

        // 辅助文件必须有一个真的窗口，Office 才会载入加载项（用“不显示窗口”的方式打开、或者把侧栏设成不显示，都不载入）。
        // 所以窗口照常建，只是不画到屏幕上。show：cloak 不画（默认）；front 照常显示；offscreen 挪到屏幕外；behind 放到用户窗口后面。
        void Open()
        {
            string show = Text("show", "cloak").ToLowerInvariant();
            string file = Path.Combine(dir, host == "word" ? "start.docx" : host == "excel" ? "start.xlsx" : "start.pptx");
            if (!File.Exists(file)) { Log("missing " + file); return; }
            IntPtr front = Win.GetForegroundWindow(); bool ours = Ours(front);
            object userWindow = null; try { userWindow = Get(app, "ActiveWindow"); } catch { }
            int docs = Documents();
            // 启动后自动建的空白文件没改过时，再打开一份文件，Office 会把它悄悄关掉。先记成“改过”，打开以后改回来。
            object blank = Flag("keepBlank", true) ? UntouchedBlank() : null;
            helperWindow = IntPtr.Zero;
            before.Clear(); foreach (IntPtr h in Win.OfThread(uiThread)) before.Add(h);
            if (show == "cloak") { opening = true; watching = true; var t = new Thread(Watch); t.IsBackground = true; t.Start(); }
            try
            {
                if (blank != null) MarkSaved(blank, false);
                if (host == "word")
                    helper = Call(Get(app, "Documents"), "Open", new object[] { file, false, true, false, true }, new[] { "FileName", "ConfirmConversions", "ReadOnly", "AddToRecentFiles", "Visible" });
                else if (host == "excel")
                    helper = Call(Get(app, "Workbooks"), "Open", new object[] { file, 0, true, false }, new[] { "Filename", "UpdateLinks", "ReadOnly", "AddToMru" });
                else
                    helper = Call(Get(app, "Presentations"), "Open", new object[] { file, -1, 0, -1 }, new[] { "FileName", "ReadOnly", "Untitled", "WithWindow" });
            }
            finally { opening = false; if (blank != null) MarkSaved(blank, true); }
            IntPtr real = Handle(HelperWindowObject());
            IntPtr caught = helperWindow;
            if (real != IntPtr.Zero && real != caught) { if (caught != IntPtr.Zero) CloakOne(caught, false); helperWindow = real; }
            string did = "";
            if (show == "cloak" && helperWindow != IntPtr.Zero) { int hr = CloakOne(helperWindow, true); did = "caught early=" + (caught != IntPtr.Zero && caught == helperWindow) + " hr=0x" + hr.ToString("X"); if (hr != 0) did += " " + Place("offscreen", front); }
            else if (show != "front") did = Place(show, ours ? front : Handle(userWindow));
            // 把窗口还给用户：辅助文件不该变成“当前文件”，也不该抢走键盘。
            if (show != "front")
            {
                try { if (userWindow != null) Call(userWindow, "Activate", new object[0], new string[0]); } catch (Exception ex) { did += " activate failed " + Describe(ex); }
                if (ours && Win.IsWindow(front)) Win.SetForegroundWindow(front);
            }
            Log("opened helper show=" + show + " window=" + (helperWindow != IntPtr.Zero) + " files before=" + docs + " after=" + Documents() + (blank != null ? " (blank file kept)" : "") + " " + did);
        }
        bool Ours(IntPtr h) { uint pid; return h != IntPtr.Zero && Win.GetWindowThreadProcessId(h, out pid) == uiThread; }
        object ActiveFile() { return Get(app, host == "word" ? "ActiveDocument" : host == "excel" ? "ActiveWorkbook" : "ActivePresentation"); }
        object UntouchedBlank()
        {
            try { object d = ActiveFile(); return d != null && Convert.ToString(Get(d, "Path")) == "" && Convert.ToInt32(Get(d, "Saved")) != 0 ? d : null; } catch { return null; }
        }
        void MarkSaved(object d, bool saved) { try { if (host == "powerpoint") Set(d, "Saved", saved ? -1 : 0); else Set(d, "Saved", saved); } catch (Exception ex) { Log("mark failed " + Describe(ex)); } }

        // 后台线程：打开辅助文件的这段时间里，这个程序新冒出来的主窗口就是它的，一出现（还没画出来）就藏好；
        // 它名下弹出的提示气泡也一起藏。直到辅助文件关掉为止。
        void Watch()
        {
            Win.timeBeginPeriod(1);
            try
            {
                while (watching)
                {
                    bool waiting = opening && helperWindow == IntPtr.Zero;
                    foreach (IntPtr h in Win.OfThread(uiThread))
                    {
                        if (before.Contains(h) || IsCloaked(h)) continue;
                        if (waiting && Win.Class(h) == frameClass) { helperWindow = h; waiting = false; CloakOne(h, true); }
                        else if (helperWindow != IntPtr.Zero && Win.GetAncestor(h, 3) == helperWindow && !Dialog(h)) CloakOne(h, true);
                    }
                    Thread.Sleep(opening ? 1 : 10);
                }
            }
            catch (Exception ex) { Log("watch " + Describe(ex)); }
            finally { Win.timeEndPeriod(1); }
        }
        // 要用户回答的对话框不能藏：藏了 Office 就像卡住一样。
        static bool Dialog(IntPtr h) { string c = Win.Class(h); return c == "NUIDialog" || c == "#32770" || c.StartsWith("bosa_sdm", StringComparison.Ordinal); }
        bool IsCloaked(IntPtr h) { lock (cloaked) return cloaked.Contains(h); }
        int CloakOne(IntPtr h, bool on)
        {
            int hr = Win.Cloak(h, on);
            lock (cloaked) { if (on) { if (!cloaked.Contains(h)) cloaked.Add(h); } else cloaked.Remove(h); }
            return hr;
        }
        // Office 可能把关掉的窗口留着给下一个文件用：藏过的窗口只要还在，最后都要恢复，不然用户的文件会打开了却看不见。
        void Uncloak()
        {
            watching = false; IntPtr[] list; lock (cloaked) { list = cloaked.ToArray(); cloaked.Clear(); }
            foreach (IntPtr h in list) if (Win.IsWindow(h)) { int hr = Win.Cloak(h, false); Log("shown again: " + Win.Class(h) + " visible=" + Win.IsWindowVisible(h) + " hr=0x" + hr.ToString("X")); }
        }
        string Place(string show, IntPtr user)
        {
            const uint NoSize = 0x0001, NoMove = 0x0002, NoOrder = 0x0004, NoActivate = 0x0010;
            IntPtr h = helperWindow;
            if (h == IntPtr.Zero) return "no window handle";
            if (show == "behind" && user != IntPtr.Zero && user != h) return "behind ok=" + Win.SetWindowPos(h, user, 0, 0, 0, 0, NoMove | NoSize | NoActivate);
            if (Win.IsZoomed(h)) Win.ShowWindow(h, 4); // 先从最大化还原，不然挪不动
            return "off screen ok=" + Win.SetWindowPos(h, IntPtr.Zero, -32000, -32000, 0, 0, NoSize | NoOrder | NoActivate);
        }

        bool OnlyHelperLeft()
        {
            try
            {
                if (helper == null || helperWindow == IntPtr.Zero || Documents() > 1) return false;
                try { if (Count("ProtectedViewWindows") > 0) return false; } catch { }
                foreach (IntPtr h in Win.OfThread(uiThread)) if (h != helperWindow && Win.IsWindowVisible(h) && Win.Class(h) == frameClass) return false;
                return true;
            }
            catch { return false; }
        }
        void Close()
        {
            if (helper == null) return;
            Calm();
            if (host == "word") Call(helper, "Close", new object[] { 0 }, new[] { "SaveChanges" });
            else if (host == "excel") Call(helper, "Close", new object[] { false }, new[] { "SaveChanges" });
            else Call(helper, "Close", new object[0], new string[0]);
            Release(); closedAt = Environment.TickCount;
            Log("closed helper, files left=" + Documents());
        }
        void Release() { if (helper == null) return; try { Marshal.ReleaseComObject(helper); } catch { } helper = null; }
        // 侧栏载入后，Office 会把辅助文件当成“改过”。用户这时退出，就会问要不要保存一份他没见过的 start 文件，所以一直记成没改过。
        void Calm() { if (helper != null) try { if (host == "powerpoint") Set(helper, "Saved", -1); else Set(helper, "Saved", true); } catch { } }

        // 载入加载项时，Office 会在“办公工具箱”下面弹一个彩色介绍、并切到那一栏；点过“了解”下次还会来。
        // 后台线程盯着：看到介绍就替用户按它的按钮，功能区被切走了就回到“开始”。notice=0 不管介绍；home=0 停在“办公工具箱”。
        // 找按钮、看停在哪一栏用的是系统的界面自动化，全在后台线程里做，慢了也不会卡住 Office。
        Timer tend; int tends; volatile bool looking; volatile bool goHome; volatile int closedAt;
        void Tend()
        {
            if (helper == null) return;
            tends = 0; closedAt = 0; goHome = false;
            if (Flag("notice", true) || Flag("home", true)) { looking = true; var t = new Thread(Look); t.IsBackground = true; t.SetApartmentState(ApartmentState.MTA); t.Start(); }
            tend = new Timer(); tend.Interval = 100; tend.Tick += OnTend; tend.Start();
        }
        void StopTending() { looking = false; try { if (tend != null) { tend.Stop(); tend.Dispose(); tend = null; } } catch { } }
        void OnTend(object sender, EventArgs e)
        {
            try
            {
                if (tends++ % 5 == 0) Calm();
                if (goHome) { goHome = false; Home(); }
                if (!looking && helper == null) StopTending();
            }
            catch (Exception ex) { Log("tend " + Describe(ex)); StopTending(); }
        }
        void Home()
        {
            if (ribbon == null) { Log("ribbon not available"); return; }
            try { Call(ribbon, "ActivateTabMso", new object[] { "TabHome" }, null); Log("back to the Home tab"); } catch (Exception ex) { Log("tab " + Describe(ex)); }
        }

        void Look()
        {
            try
            {
                string[] titles = Text("names", "办公工具箱|オフィスツールボックス").Split('|'), tabs = Text("tabs", "办公工具箱|ツールボックス").Split('|');
                bool notice = Flag("notice", true), home = Flag("home", true), wasOff = false; int homes = 0, clickedAt = -10000; string last = "";
                var looks = new Dictionary<IntPtr, int>(); int start = Environment.TickCount;
                while (looking && Environment.TickCount - start < 45000)
                {
                    Thread.Sleep(120);
                    if (notice) foreach (IntPtr h in Win.OfThread(uiThread)) if (IsNotice(h)) { int n; looks.TryGetValue(h, out n); if (n < 12) { looks[h] = n + 1; if (Dismiss(h, titles)) looks[h] = 100; } }
                    if ((Win.GetAsyncKeyState(1) & 0x8001) != 0) clickedAt = Environment.TickCount;
                    if (home)
                    {
                        System.Windows.Rect place; bool? on = OnOurTab(UserWindow(), tabs, out place);
                        string now = on == null ? "not there" : on.Value ? "selected" : "not selected"; if (now != last) { last = now; Log("toolbox tab: " + now); }
                        if (on == false) wasOff = true;
                        else if (on == true && homes < 8)
                        {
                            // 一出现就停在这一栏，或者没人点它却切了过来：是 Office 自己切的，切回去。用户自己点的不动。
                            Win.POINT c; Win.GetCursorPos(out c);
                            bool person = wasOff && (Environment.TickCount - clickedAt < 1000 || place.Contains(c.X, c.Y));
                            if (person) { home = false; Log("the person opened the toolbox tab: leaving it"); }
                            else { homes++; goHome = true; Thread.Sleep(350); }
                        }
                    }
                    if (closedAt != 0 && Environment.TickCount - closedAt > 4000) break;
                }
            }
            catch (Exception ex) { Log("look " + Describe(ex)); }
            finally { looking = false; }
        }
        // 用户正在看的那个窗口（不是辅助文件的）。
        IntPtr UserWindow()
        {
            IntPtr f = Win.GetForegroundWindow(); if (Ours(f) && f != helperWindow && Win.Class(f) == frameClass) return f;
            foreach (IntPtr h in Win.OfThread(uiThread)) if (h != helperWindow && !IsCloaked(h) && Win.IsWindowVisible(h) && Win.Class(h) == frameClass) return h;
            return IntPtr.Zero;
        }
        // 只在功能区那个子窗口里找，不去翻文档内容（大表格会很慢）。
        static bool? OnOurTab(IntPtr frame, string[] tabs, out System.Windows.Rect place)
        {
            place = System.Windows.Rect.Empty; if (frame == IntPtr.Zero) return null;
            Win.RECT f; Win.GetWindowRect(frame, out f); var found = new List<IntPtr>();
            Win.EnumChildWindows(frame, delegate(IntPtr h, IntPtr l)
            {
                Win.RECT r; if (Win.IsWindowVisible(h) && Win.Class(h) == "NetUIHWND" && Win.GetWindowRect(h, out r) && r.R - r.L > (f.R - f.L) / 2 && r.T - f.T < 200) found.Add(h);
                return true;
            }, IntPtr.Zero);
            foreach (IntPtr h in found)
                foreach (string name in tabs)
                {
                    AutomationElement tab = AutomationElement.FromHandle(h).FindFirst(TreeScope.Descendants, new AndCondition(new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.TabItem), new PropertyCondition(AutomationElement.NameProperty, name)));
                    if (tab == null) continue;
                    object p; if (!tab.TryGetCurrentPattern(SelectionItemPattern.Pattern, out p)) continue;
                    place = tab.Current.BoundingRectangle; return ((SelectionItemPattern)p).Current.IsSelected;
                }
            return null;
        }
        static bool IsNotice(IntPtr h)
        {
            Win.RECT r; return Win.IsWindowVisible(h) && Win.Class(h) == "Net UI Tool Window" && Win.GetWindowRect(h, out r) && r.R - r.L >= 150 && r.B - r.T >= 70;
        }
        static bool Gone(IntPtr h) { for (int i = 0; i < 8; i++) { Thread.Sleep(100); if (!Win.IsWindow(h) || !Win.IsWindowVisible(h)) return true; } return false; }
        // 只认标题是工具箱名字的那一个，别的提示（用户自己停在按钮上看的说明之类）不碰。返回 true＝不用再看它了。
        bool Dismiss(IntPtr h, string[] titles)
        {
            AutomationElement root = AutomationElement.FromHandle(h), button = null; bool ours = false; string label = "";
            foreach (AutomationElement x in root.FindAll(TreeScope.Descendants, new OrCondition(new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Text), new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button))))
            {
                string name = (x.Current.Name ?? "").Trim();
                if (x.Current.ControlType == ControlType.Text) { foreach (string t in titles) if (name == t) ours = true; }
                else if (name != "" && !x.Current.BoundingRectangle.IsEmpty) { button = x; label = name; }
            }
            if (!ours || button == null) return false;
            System.Windows.Rect at = button.Current.BoundingRectangle; string how = "";
            // 先不画出来，少闪一下；按掉以后再恢复，因为 Office 会拿同一个窗口显示别的提示。
            Win.Cloak(h, true);
            try
            {
                object p; if (button.TryGetCurrentPattern(InvokePattern.Pattern, out p)) try { ((InvokePattern)p).Invoke(); how = "invoke"; } catch (Exception ex) { how = "invoke failed " + Describe(ex); }
                if (Gone(h)) { Log("pressed “" + label + "” on the notice (" + how + ")"); return true; }
            }
            finally { if (Win.IsWindow(h)) Win.Cloak(h, false); }
            // 再试一次：像鼠标那样点在按钮上（只发给这个窗口，不动用户的鼠标）。
            IntPtr target = h; double area = double.MaxValue; int x0 = (int)(at.Left + at.Width / 2), y0 = (int)(at.Top + at.Height / 2);
            Win.EnumChildWindows(h, delegate(IntPtr c, IntPtr l) { Win.RECT r; if (Win.IsWindowVisible(c) && Win.GetWindowRect(c, out r) && x0 >= r.L && x0 < r.R && y0 >= r.T && y0 < r.B && (double)(r.R - r.L) * (r.B - r.T) <= area) { area = (double)(r.R - r.L) * (r.B - r.T); target = c; } return true; }, IntPtr.Zero);
            var pt = new Win.POINT(); pt.X = x0; pt.Y = y0; Win.ScreenToClient(target, ref pt); IntPtr where = new IntPtr((pt.Y << 16) | (pt.X & 0xFFFF));
            Win.PostMessage(target, 0x0200, IntPtr.Zero, where); Win.PostMessage(target, 0x0201, new IntPtr(1), where); Win.PostMessage(target, 0x0202, IntPtr.Zero, where);
            bool gone = Gone(h); Log((gone ? "clicked “" : "could not press “") + label + "” on the notice (" + how + ", then a click at " + pt.X + "," + pt.Y + " of " + Win.Class(target) + ")");
            return gone;
        }
    }
}
