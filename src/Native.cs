using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace OutlookQuickFile
{
    // IDTExtensibility2 (from Extensibility.dll) declared locally so we need no extra assembly.
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object Application, [In] int ConnectMode, [In, MarshalAs(UnmanagedType.IDispatch)] object AddInInst, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] int RemoveMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport, Guid("00000114-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IOleWindow
    {
        void GetWindow(out IntPtr phwnd);
        void ContextSensitiveHelp([MarshalAs(UnmanagedType.Bool)] bool fEnterMode);
    }

    class WinWrap : IWin32Window
    {
        public WinWrap(IntPtr h) { Handle = h; }
        public IntPtr Handle { get; private set; }
    }

    static class Native
    {
        public delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)] public static extern IntPtr SetWindowsHookEx(int idHook, HookProc fn, IntPtr hMod, uint threadId);
        [DllImport("user32.dll")] public static extern bool UnhookWindowsHookEx(IntPtr hhk);
        [DllImport("user32.dll")] public static extern IntPtr CallNextHookEx(IntPtr hhk, int code, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] public static extern short GetKeyState(int vk);
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
        [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
        [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT r);
        [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT { public int Left, Top, Right, Bottom; }

        public static string ClassOf(IntPtr h)
        {
            var sb = new StringBuilder(256);
            GetClassName(h, sb, sb.Capacity);
            return sb.ToString();
        }
    }

    /// <summary>Pixel sizes are written for 96 DPI; S() scales them to the DPI that WinForms draws text at.</summary>
    static class Ui
    {
        public static readonly float K = GetK();
        static float GetK()
        {
            try { using (var g = System.Drawing.Graphics.FromHwnd(IntPtr.Zero)) return Math.Max(1f, g.DpiX / 96f); }
            catch { return 1f; }
        }
        public static int S(int px) { return (int)Math.Round(px * K); }
    }

    /// <summary>Times the add-in's own work. It runs inside Outlook's process, so this is the closest we get to "its" CPU use.</summary>
    static class Perf
    {
        static long ticks, lastTicks;
        static long lastStamp = System.Diagnostics.Stopwatch.GetTimestamp();
        static double lastPct;

        public static void Run(Action a)
        {
            long s = System.Diagnostics.Stopwatch.GetTimestamp();
            try { a(); }
            finally { System.Threading.Interlocked.Add(ref ticks, System.Diagnostics.Stopwatch.GetTimestamp() - s); }
        }

        public static double TotalSeconds { get { return (double)System.Threading.Interlocked.Read(ref ticks) / System.Diagnostics.Stopwatch.Frequency; } }

        /// <summary>Share of one CPU core used since the previous call (call about once a second).</summary>
        public static double PercentNow()
        {
            long now = System.Diagnostics.Stopwatch.GetTimestamp(), t = System.Threading.Interlocked.Read(ref ticks);
            long span = now - lastStamp;
            if (span >= System.Diagnostics.Stopwatch.Frequency / 2)
            {
                lastPct = Math.Min(100.0, 100.0 * (t - lastTicks) / span);
                lastStamp = now; lastTicks = t;
            }
            return lastPct;
        }

        public static string Summary()
        {
            double mbNet = GC.GetTotalMemory(false) / 1048576.0, mbAll = 0;
            try { using (var p = System.Diagnostics.Process.GetCurrentProcess()) mbAll = p.WorkingSet64 / 1048576.0; } catch { }
            double total = TotalSeconds;
            string tot = total < 90 ? total.ToString("0.0") + " s" : (total / 60).ToString("0.0") + " min";
            return "CPU: Quick File is using " + PercentNow().ToString("0.0") + "% of one core now (" + tot + " of work since Outlook started)."
                + "\nMemory: " + mbNet.ToString("0") + " MB for all .NET add-ins together (Quick File is part of this); Outlook in total " + mbAll.ToString("N0") + " MB.";
        }
    }

    static class Log
    {
        static readonly object gate = new object();
        public static string LastError;
        public static void Write(string msg)
        {
            string line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + "  " + msg + Environment.NewLine;
            lock (gate)
            {
                try
                {
                    string p = Path.Combine(Paths.Dir, "log.txt");
                    var fi = new FileInfo(p);
                    if (fi.Exists && fi.Length > 1024 * 1024) fi.Delete();
                    File.AppendAllText(p, line);
                }
                catch (Exception ex)
                {
                    // Main log not writable: remember why and fall back to a second file.
                    LastError = ex.GetType().Name + ": " + ex.Message;
                    try { File.AppendAllText(Path.Combine(Paths.Dir, "log2.txt"), line.TrimEnd() + "   [log.txt failed: " + LastError + "]" + Environment.NewLine); } catch { }
                }
            }
        }
        public static void Error(string where, Exception ex) { Write("ERROR " + where + ": " + ex); }

        // ---- record of what Quick File did (moves, undos, send choices), kept for a fixed number of days in actions.txt
        static string ActionsPath { get { return Path.Combine(Paths.Dir, "actions.txt"); } }

        public static void Action(string what, string subject, string detail)
        {
            string line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\t" + what + "\t" + Flat(subject) + "\t" + Flat(detail) + Environment.NewLine;
            lock (gate) { try { File.AppendAllText(ActionsPath, line); } catch (Exception ex) { LastError = ex.GetType().Name + ": " + ex.Message; } }
        }

        static string Flat(string s) { return (s ?? "").Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' '); }

        /// <summary>Drops lines older than the given number of days.</summary>
        public static void TrimActions(int days)
        {
            lock (gate)
            {
                try
                {
                    if (!File.Exists(ActionsPath)) return;
                    string cut = DateTime.Now.AddDays(-days).ToString("yyyy-MM-dd");
                    string[] lines = File.ReadAllLines(ActionsPath);
                    var keep = new System.Collections.Generic.List<string>();
                    foreach (string l in lines) if (l.Length >= 10 && string.CompareOrdinal(l.Substring(0, 10), cut) >= 0) keep.Add(l);
                    if (keep.Count != lines.Length) File.WriteAllLines(ActionsPath, keep);
                }
                catch (Exception ex) { Write("ERROR trim actions: " + ex.Message); }
            }
        }
    }

    static class Paths
    {
        // Not under AppData: packaged apps (and anything they start) get a private, redirected copy of AppData, which gave two diverging data folders.
        public static readonly string Dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "OutlookQuickFile");
        static Paths() { try { Directory.CreateDirectory(Dir); } catch { } }
        public static string Settings { get { return Path.Combine(Dir, "settings.json"); } }
        public static string State { get { return Path.Combine(Dir, "state.json"); } }
        public static string Model { get { return Path.Combine(Dir, "model.txt"); } }
        public static string Folders { get { return Path.Combine(Dir, "folders.txt"); } }
    }

    /// <summary>Thread-local keyboard hook on Outlook's UI thread (no global hotkeys).</summary>
    class KeyboardHook : IDisposable
    {
        const int WH_KEYBOARD = 2;
        readonly Native.HookProc proc;
        IntPtr hook;
        readonly Func<Keys, bool> handler;

        public KeyboardHook(Func<Keys, bool> handler)
        {
            this.handler = handler;
            proc = Callback;
            hook = Native.SetWindowsHookEx(WH_KEYBOARD, proc, IntPtr.Zero, Native.GetCurrentThreadId());
            if (hook == IntPtr.Zero) Log.Write("SetWindowsHookEx failed: " + Marshal.GetLastWin32Error());
        }

        IntPtr Callback(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                long lp = lParam.ToInt64();
                bool down = (lp & 0x80000000) == 0;
                bool repeat = (lp & 0x40000000) != 0;
                if (code == 0 && down && !repeat)
                {
                    Keys k = (Keys)(wParam.ToInt64() & 0xFFFF);
                    if (k != Keys.ControlKey && k != Keys.ShiftKey && k != Keys.Menu)
                    {
                        if (Native.GetKeyState(0x11) < 0) k |= Keys.Control;
                        if (Native.GetKeyState(0x10) < 0) k |= Keys.Shift;
                        if (Native.GetKeyState(0x12) < 0) k |= Keys.Alt;
                        bool taken = false;
                        Perf.Run(() => taken = handler(k));
                        if (taken) return (IntPtr)1;
                    }
                }
            }
            catch (Exception ex) { Log.Error("hook", ex); }
            return Native.CallNextHookEx(hook, code, wParam, lParam);
        }

        public void Dispose()
        {
            if (hook != IntPtr.Zero) { Native.UnhookWindowsHookEx(hook); hook = IntPtr.Zero; }
        }

        public static Keys Parse(string s)
        {
            Keys k = Keys.None;
            if (string.IsNullOrWhiteSpace(s)) return k;
            foreach (var part in s.Split('+'))
            {
                var p = part.Trim();
                if (p.Equals("Ctrl", StringComparison.OrdinalIgnoreCase) || p.Equals("Control", StringComparison.OrdinalIgnoreCase)) k |= Keys.Control;
                else if (p.Equals("Shift", StringComparison.OrdinalIgnoreCase)) k |= Keys.Shift;
                else if (p.Equals("Alt", StringComparison.OrdinalIgnoreCase)) k |= Keys.Alt;
                else
                {
                    Keys key;
                    if (p.Length == 1 && char.IsDigit(p[0])) p = "D" + p;
                    if (Enum.TryParse(p, true, out key)) k |= key;
                }
            }
            return k;
        }

        public static string Format(Keys k)
        {
            if (k == Keys.None) return "";
            string s = "";
            if ((k & Keys.Control) != 0) s += "Ctrl+";
            if ((k & Keys.Shift) != 0) s += "Shift+";
            if ((k & Keys.Alt) != 0) s += "Alt+";
            var key = k & Keys.KeyCode;
            string name = key.ToString();
            if (name.Length == 2 && name[0] == 'D' && char.IsDigit(name[1])) name = name.Substring(1);
            return s + name;
        }
    }
}
