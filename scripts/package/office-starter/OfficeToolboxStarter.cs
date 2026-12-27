// 办公工具箱 · Office 启动助手。
// 微软不让没有上架的网页加载项自己出现在功能区，所以每次启动 Word / Excel / PowerPoint 时，
// 由这个很小的 COM 加载项打开一份带有“办公工具箱”侧栏引用的空白文件，让 Office 载入加载项，再把这份文件关掉。
// 不读也不改用户的文档。设置在同目录 starter.cfg（key=value），日志在 starter.log。
using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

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

    [ComVisible(true), Guid("3C0E6B5E-6C1B-4B1E-9C55-0FF1CE7001B1"), ProgId("OfficeToolbox.Starter"), ClassInterface(ClassInterfaceType.None)]
    public class Starter : IDTExtensibility2
    {
        object app; string host = ""; object helper; Timer timer; int step; int tries; bool done;
        readonly string dir = BaseDir();
        // Location 是文件真正所在的位置；文件夹名里有 #、% 或中文时，从 CodeBase 网址倒推会出错。
        static string BaseDir()
        {
            try { string loc = Assembly.GetExecutingAssembly().Location; if (!string.IsNullOrEmpty(loc)) return Path.GetDirectoryName(loc); } catch { }
            return Path.GetDirectoryName(new Uri(Assembly.GetExecutingAssembly().CodeBase).LocalPath);
        }
        Dictionary<string, string> cfg = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        void Log(string text) { try { File.AppendAllText(Path.Combine(dir, "starter.log"), DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss ") + host + " " + text + "\r\n"); } catch { } }
        int Num(string key, int fallback) { string v; int n; return cfg.TryGetValue(key, out v) && int.TryParse(v, out n) ? n : fallback; }
        bool Flag(string key, bool fallback) { string v; return cfg.TryGetValue(key, out v) ? v == "1" || v.Equals("true", StringComparison.OrdinalIgnoreCase) : fallback; }
        void LoadCfg()
        {
            try { foreach (var line in File.ReadAllLines(Path.Combine(dir, "starter.cfg"))) { var i = line.IndexOf('='); if (i > 0 && !line.TrimStart().StartsWith("#")) cfg[line.Substring(0, i).Trim()] = line.Substring(i + 1).Trim(); } } catch { }
        }

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            app = application;
            try { string name = Convert.ToString(Get(app, "Name")); host = name.Contains("Word") ? "word" : name.Contains("Excel") ? "excel" : name.Contains("PowerPoint") ? "powerpoint" : ""; } catch { }
            LoadCfg(); Log("connected mode=" + connectMode + " " + State());
            if (connectMode != 3) Begin(); // 3 = 随程序启动，等 OnStartupComplete
        }
        public void OnStartupComplete(ref Array custom) { Begin(); }
        public void OnDisconnection(int removeMode, ref Array custom) { Stop(); app = null; }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Stop(); try { Close(); } catch { } }

        void Begin()
        {
            if (done || host == "" || !Flag("enabled", true)) return; done = true;
            timer = new Timer(); timer.Interval = Math.Max(100, Num("delayMs", 1500)); timer.Tick += Tick; timer.Start();
        }
        void Stop() { try { if (timer != null) { timer.Stop(); timer.Dispose(); timer = null; } } catch { } }

        // 由别的程序在后台启动的 Office（批量转换、邮件合并等）不去打扰。
        string State()
        {
            string s = "";
            try { if (host == "word" || host == "excel") s += "userControl=" + Convert.ToBoolean(Get(app, "UserControl")); } catch { s += "userControl=?"; }
            try { s += " visible=" + Convert.ToString(Get(app, "Visible")); } catch { s += " visible=?"; }
            return s.Trim();
        }
        bool StartedByUser()
        {
            try { if (host == "word" || host == "excel") return Convert.ToBoolean(Get(app, "UserControl")); } catch { }
            try { if (host == "powerpoint") return Convert.ToInt32(Get(app, "Visible")) != 0; } catch { }
            return true;
        }
        static string Describe(Exception ex) { while (ex.InnerException != null) ex = ex.InnerException; return ex.GetType().Name + ": " + ex.Message.Replace("\r", " ").Replace("\n", " "); }

        void Tick(object sender, EventArgs e)
        {
            try
            {
                timer.Stop();
                if (step == 0)
                {
                    if (!StartedByUser()) { Log("skipped: not started by the user (" + State() + ")"); Stop(); return; }
                    // 启动时 Office 可能正开着别的提示窗口，这时打不开文件：隔 2 秒再试，试几次就放弃。
                    try { Open(); }
                    catch (Exception ex)
                    {
                        tries++; Log("open failed (" + tries + ") " + Describe(ex));
                        if (tries < Math.Max(1, Num("tries", 8))) { timer.Interval = 2000; timer.Start(); } else Stop();
                        return;
                    }
                    step = 1;
                    if (helper != null && Flag("close", true)) { timer.Interval = Math.Max(500, Num("holdMs", 5000)); timer.Start(); } else Stop();
                }
                else { Close(); Stop(); }
            }
            catch (Exception ex) { Log("error " + Describe(ex)); Stop(); }
        }

        static object Get(object o, string name) { return o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, null); }
        static void Set(object o, string name, object value) { o.GetType().InvokeMember(name, BindingFlags.SetProperty, null, o, new[] { value }); }
        static object Call(object o, string name, object[] args, string[] names)
        {
            return o.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, o, args, null, null, names);
        }

        void Open()
        {
            bool visible = Flag("visible", true);
            string file = Path.Combine(dir, host == "word" ? "start.docx" : host == "excel" ? "start.xlsx" : "start.pptx");
            if (!File.Exists(file)) { Log("missing " + file); return; }
            if (host == "word")
                helper = Call(Get(app, "Documents"), "Open", new object[] { file, false, true, false, visible }, new[] { "FileName", "ConfirmConversions", "ReadOnly", "AddToRecentFiles", "Visible" });
            else if (host == "excel")
            {
                // Excel 打开文件时没有“不显示”的选项：先停掉画面刷新，打开后马上把这份文件的窗口藏起来，再恢复刷新。
                bool updating = true;
                if (!visible) { try { updating = Convert.ToBoolean(Get(app, "ScreenUpdating")); Set(app, "ScreenUpdating", false); } catch { } }
                try
                {
                    helper = Call(Get(app, "Workbooks"), "Open", new object[] { file, 0, true, false }, new[] { "Filename", "UpdateLinks", "ReadOnly", "AddToMru" });
                    if (!visible) try { Set(((dynamic)helper).Windows[1], "Visible", false); } catch (Exception ex) { Log("hide failed " + Describe(ex)); }
                }
                finally { if (!visible) { try { Set(app, "ScreenUpdating", updating); } catch { } } }
            }
            else
                helper = Call(Get(app, "Presentations"), "Open", new object[] { file, -1, 0, visible ? -1 : 0 }, new[] { "FileName", "ReadOnly", "Untitled", "WithWindow" });
            Log("opened helper visible=" + visible);
        }

        void Close()
        {
            if (helper == null) return;
            try
            {
                if (host == "word") Call(helper, "Close", new object[] { 0 }, new[] { "SaveChanges" });
                else if (host == "excel") Call(helper, "Close", new object[] { false }, new[] { "SaveChanges" });
                else { try { Set(helper, "Saved", -1); } catch { } Call(helper, "Close", new object[0], new string[0]); }
                Log("closed helper");
            }
            finally { try { Marshal.ReleaseComObject(helper); } catch { } helper = null; }
        }
    }
}
