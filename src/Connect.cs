using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickFile
{
    [ComVisible(true)]
    [Guid("7D3A1C52-4B8E-4F0A-9C61-2E5B8A3F9D10")]
    [ProgId("OutlookQuickFile.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, Office.IRibbonExtensibility
    {
        const string PS = "http://schemas.microsoft.com/mapi/string/{00020329-0000-0000-C000-000000000046}/";
        const string PropOrig = "OQF_Orig";
        const string PropMoveTo = "OQF_MoveTo";

        internal Outlook.Application App;
        internal Outlook.NameSpace Ns;
        internal Settings Cfg;
        internal State St;
        // Loaded on a background thread: reading it takes about a second, and Outlook switches off add-ins that start slowly.
        System.Threading.Tasks.Task<Classifier> modelTask;
        Classifier model;
        internal Classifier Model { get { return model ?? (model = modelTask.Result); } }
        internal FolderCache Folders;
        Control ui;
        KeyboardHook hook;
        Keys keyMove, keyGo, keyUndo;
        Office.IRibbonUI ribbon;
        HashSet<string> own = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        // COM event sources must stay referenced or the RCW (and its events) is collected.
        Outlook.Explorers explorers;
        Outlook.Inspectors inspectors;
        readonly List<ExplorerWatch> explorerWatches = new List<ExplorerWatch>();
        readonly List<Outlook.Items> sentItems = new List<Outlook.Items>();
        readonly Dictionary<Outlook.Inspector, ItemWatch> inspectorWatches = new Dictionary<Outlook.Inspector, ItemWatch>();
        ItemWatch selectionWatch;

        int suppressLearn;
        UndoBatch lastUndo;
        readonly List<object> lastRestored = new List<object>();
        HistoryLearner learner;
        Timer saveTimer, startTimer;
        List<Suggestion> menuSuggestions = new List<Suggestion>();

        // ------------------------------------------------------------------ lifecycle

        public Connect()
        {
            Log.Write("Created (CLR " + Environment.Version + ", " + (IntPtr.Size * 8) + "-bit)");
            AppDomain.CurrentDomain.UnhandledException += (s, e) => Log.Write("UNHANDLED: " + e.ExceptionObject);
        }

        public void OnConnection(object Application, int ConnectMode, object AddInInst, ref Array custom)
        {
            Log.Write("OnConnection mode " + ConnectMode);
            try
            {
                App = (Outlook.Application)Application;
                Ns = App.Session;
                Cfg = Settings.Load();
                St = State.Load();
                modelTask = System.Threading.Tasks.Task.Run(() => Classifier.Load(Paths.Model));
                Folders = new FolderCache(Ns) { SavePath = Paths.Folders };
                // Suggestions also look at folder names; refresh them whenever the folder list changes.
                Folders.Changed += () => { try { Classifier.SetFolderNames(Folders.All.Where(x => x.Suggestible).Select(x => new KeyValuePair<string, string>(x.Key, x.Name))); } catch (Exception ex) { Log.Error("folder names", ex); } };
                ui = new Control();
                ui.CreateControl();
                var h = ui.Handle; // force handle so BeginInvoke works
                Log.Write("Connected");
                // Enabled while Outlook is already running (mode 0): OnStartupComplete never fires, so start here.
                if (ConnectMode != 1) Init();
            }
            catch (Exception ex) { Log.Error("OnConnection", ex); }
        }

        public void OnStartupComplete(ref Array custom)
        {
            Log.Write("OnStartupComplete");
            Init();
        }

        bool started;
        void Init()
        {
            if (started) return;
            started = true;
            try
            {
                LoadKeys();
                Folders.LoadSaved(); // last run's folder list, so the popup works at once
                hook = new KeyboardHook(OnKey);
                explorers = App.Explorers;
                explorers.NewExplorer += e => explorerWatches.Add(new ExplorerWatch(this, e));
                foreach (Outlook.Explorer e in explorers) explorerWatches.Add(new ExplorerWatch(this, e));
                inspectors = App.Inspectors;
                inspectors.NewInspector += OnNewInspector;
                ((Outlook.ApplicationEvents_11_Event)App).ItemSend += OnItemSend;

                saveTimer = new Timer { Interval = 10 * 60 * 1000 };
                saveTimer.Tick += (s, e) => SaveAll();
                saveTimer.Start();

                // Build the folder cache shortly after startup so Outlook's own startup isn't slowed.
                startTimer = new Timer { Interval = 3000 };
                startTimer.Tick += (s, e) => { startTimer.Stop(); DeferredStart(); };
                startTimer.Start();
            }
            catch (Exception ex) { Log.Error("OnStartupComplete", ex); }
        }

        // ------------------------------------------------------------------ update check

        // Version = date of the build plus the build number of that day: year.month.day.build
        public const string AppVersion = "2026.12.18.02";
        const string VersionUrl = "https://raw.githubusercontent.com/skracing2727/OutlookQuickFile/main/version.txt";
        const string HomeUrl = "https://github.com/skracing2727/OutlookQuickFile";
        string newVersion; // set when a newer version was found

        /// <summary>Reads one small text file from the project page, on a background thread. Sends nothing about the user.</summary>
        void CheckForUpdate()
        {
            if (!Cfg.CheckUpdates) return;
            System.Threading.ThreadPool.QueueUserWorkItem(_ =>
            {
                try
                {
                    System.Net.ServicePointManager.SecurityProtocol |= System.Net.SecurityProtocolType.Tls12;
                    var req = (System.Net.HttpWebRequest)System.Net.WebRequest.Create(VersionUrl);
                    req.Timeout = 8000; req.ReadWriteTimeout = 8000; req.UserAgent = "OutlookQuickFile";
                    string text;
                    using (var resp = req.GetResponse())
                    using (var rd = new System.IO.StreamReader(resp.GetResponseStream()))
                        text = rd.ReadToEnd().Trim();
                    System.Version latest, mine = new System.Version(AppVersion);
                    if (text.Length > 20 || !System.Version.TryParse(text, out latest)) { Log.Write("Update check: unreadable answer"); return; }
                    Log.Write("Update check: running " + AppVersion + ", latest " + text);
                    if (latest <= mine) return;
                    ui.BeginInvoke((MethodInvoker)(() =>
                    {
                        newVersion = text; // as written (keeps the leading zeros)
                        Action get = () => Guard("open page", () => System.Diagnostics.Process.Start(HomeUrl));
                        PickerForm.Notice = "Version " + newVersion + " is available - get it";
                        PickerForm.NoticeAction = get;
                        // Stays until clicked: a notice that fades is missed when Outlook is not being looked at.
                        Toast.Show(ActiveHwnd(), "Quick File " + newVersion + " is available (you have " + AppVersion + ").", null, get, "Get it", 0);
                        Log.Write("Update notice shown");
                    }));
                }
                catch (Exception ex) { Log.Write("Update check failed: " + ex.Message); }
            });
        }

        void DeferredStart()
        {
            try
            {
                CollectOwnAddresses();
                Folders.BeginBuild(Cfg, AfterFolders); // in small steps, so Outlook stays usable
            }
            catch (Exception ex) { Log.Error("DeferredStart", ex); }
        }

        void AfterFolders()
        {
            try
            {
                Log.Write("Folder cache: " + Folders.All.Count + " folders. Model docs: " + Model.TotalDocs);
                HookSentFolders();
                CheckForUpdate();
                Log.TrimActions(90);
                if (!Model.LearnedFromHistory) StartLearning();
                var refresh = new Timer { Interval = 15 * 60 * 1000 };
                refresh.Tick += (s, e) => { try { if (learner == null) Folders.BeginBuild(Cfg, null); HookSentFolders(); } catch (Exception ex) { Log.Error("hook sent", ex); } };
                refresh.Start();
            }
            catch (Exception ex) { Log.Error("AfterFolders", ex); }
        }

        public void OnBeginShutdown(ref Array custom) { SaveAll(); }

        public void OnDisconnection(int RemoveMode, ref Array custom)
        {
            Log.Write("OnDisconnection mode " + RemoveMode);
            try
            {
                SaveAll();
                if (hook != null) hook.Dispose();
                if (learner != null) learner.Stop();
            }
            catch (Exception ex) { Log.Error("OnDisconnection", ex); }
        }

        public void OnAddInsUpdate(ref Array custom) { }

        void SaveAll()
        {
            try { if (Model != null && Model.Dirty) Model.Save(Paths.Model); } catch (Exception ex) { Log.Error("save model", ex); }
            try { if (St != null) St.Save(); } catch { }
        }

        void LoadKeys()
        {
            keyMove = KeyboardHook.Parse(Cfg.MoveKey);
            keyGo = KeyboardHook.Parse(Cfg.GoKey);
            keyUndo = KeyboardHook.Parse(Cfg.UndoKey);
        }

        void CollectOwnAddresses()
        {
            try
            {
                foreach (Outlook.Account a in Ns.Accounts)
                    try { if (!string.IsNullOrEmpty(a.SmtpAddress)) own.Add(a.SmtpAddress.ToLowerInvariant()); } catch { }
                foreach (Outlook.Store s in Ns.Stores)
                    try { var n = s.DisplayName; if (n != null && n.Contains("@")) own.Add(n.ToLowerInvariant()); } catch { }
            }
            catch (Exception ex) { Log.Error("own addresses", ex); }
        }

        readonly HashSet<string> sentHooked = new HashSet<string>(), sentFailed = new HashSet<string>();

        void HookSentFolders()
        {
            foreach (Outlook.Store s in Ns.Stores)
            {
                string sid = null;
                try
                {
                    sid = s.StoreID;
                    if (sentHooked.Contains(sid)) continue;
                    if (s.ExchangeStoreType == Outlook.OlExchangeStoreType.olExchangePublicFolder) { sentHooked.Add(sid); continue; }
                    var items = s.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderSentMail).Items;
                    items.ItemAdd += OnSentItemAdd;
                    sentItems.Add(items);
                    sentHooked.Add(sid);
                }
                catch (Exception ex)
                {
                    // Tried again on the 15-minute refresh (e.g. the mailbox was offline at startup). Log each store once.
                    if (sid == null || sentFailed.Add(sid)) Log.Write("Sent Items not watched yet (will retry): " + ex.Message);
                }
            }
        }

        void SafeRebuildFolders()
        {
            try { Perf.Run(() => Folders.Build(Cfg)); } catch (Exception ex) { Log.Error("rebuild folders", ex); }
        }

        // ------------------------------------------------------------------ hotkeys

        bool OnKey(Keys k)
        {
            Action a = null;
            if (k == keyMove && keyMove != Keys.None) a = ShowMove;
            else if (k == keyGo && keyGo != Keys.None) a = ShowGoTo;
            else if (k == keyUndo && keyUndo != Keys.None) a = UndoLast;
            if (a == null || !HotkeyContextOk()) return false;
            ui.BeginInvoke((MethodInvoker)(() => Guard("hotkey", a)));
            return true;
        }

        /// <summary>Only take the key in a main Outlook window that isn't composing (so paste etc. keep working while writing).</summary>
        bool HotkeyContextOk()
        {
            try
            {
                var fg = Native.GetForegroundWindow();
                if (Native.ClassOf(fg) != "rctrl_renwnd32") return false;
                uint pid; Native.GetWindowThreadProcessId(fg, out pid);
                if (pid != (uint)System.Diagnostics.Process.GetCurrentProcess().Id) return false;
                object w = App.ActiveWindow();
                var ex = w as Outlook.Explorer;
                if (ex != null) return ex.ActiveInlineResponse == null;
                var insp = w as Outlook.Inspector;
                if (insp != null)
                {
                    var m = insp.CurrentItem as Outlook.MailItem;
                    return m == null || m.Sent;
                }
            }
            catch (Exception ex) { Log.Error("context", ex); }
            return false;
        }

        static void Guard(string where, Action a)
        {
            try { a(); } catch (Exception ex) { Log.Error(where, ex); MessageBox.Show("Quick File: " + ex.Message, "Quick File", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        // ------------------------------------------------------------------ main actions

        internal void ShowMove()
        {
            EnsureFolders();
            Outlook.Inspector insp; string curKey;
            var items = GetTargetItems(out insp, out curKey);
            if (items.Count == 0) { System.Media.SystemSounds.Beep.Play(); return; }
            List<Suggestion> sugg = null;
            Perf.Run(() => sugg = Suggest(items[0], curKey));
            string heading = items.Count == 1 ? "Move to folder" : "Move " + items.Count + " items to folder";
            // Double-click in the popup moves at once and keeps the popup open (with an Undo link inside it).
            bool movedInPlace = false;
            var res = Pick(PickMode.Move, heading, sugg, false, f =>
            {
                f.MoveNow = e =>
                {
                    var prev = lastUndo;
                    Perf.Run(() => DoMove(items, e, null, false, false));
                    movedInPlace = lastUndo != null && lastUndo != prev;
                    return movedInPlace;
                };
                f.UndoNow = () =>
                {
                    if (lastUndo == null) return false;
                    UndoLast(true);
                    movedInPlace = false;
                    if (lastRestored.Count == 0) return false;
                    items.Clear(); items.AddRange(lastRestored); // so Move works again on the restored email
                    return true;
                };
            });
            if (movedInPlace)
            {
                if (insp != null && Cfg.CloseReadWindowAfterMove)
                    try { ((Outlook._Inspector)insp).Close(Outlook.OlInspectorClose.olDiscard); } catch { }
                return;
            }
            if (res == null) return;
            Perf.Run(() => DoMove(items, res.Folder, insp, res.GoAfter, true));
        }

        internal void ShowGoTo()
        {
            EnsureFolders();
            Outlook.Inspector insp; string curKey;
            var items = GetTargetItems(out insp, out curKey);
            var sugg = items.Count > 0 ? Suggest(items[0], curKey) : new List<Suggestion>();
            var res = Pick(PickMode.GoTo, "Go to folder", sugg, false);
            if (res == null) return;
            OpenFolder(res.Folder);
        }

        void OpenFolder(FolderEntry e)
        {
            var folder = Folders.Open(e);
            var ex = App.ActiveExplorer();
            if (ex == null) { folder.Display(); return; }
            ex.CurrentFolder = folder;
            ((Outlook._Explorer)ex).Activate();
            St.Touch(e.Key, Cfg.RecentCount);
        }

        PickResult Pick(PickMode mode, string heading, List<Suggestion> sugg, bool hasOriginal, Action<PickerForm> setup = null)
        {
            IntPtr owner = ActiveHwnd();
            using (var f = new PickerForm(mode, heading, sugg, Folders, St, Cfg, hasOriginal, LearnStatus()))
            {
                if (setup != null) setup(f);
                f.PlaceOver(owner);
                if (owner != IntPtr.Zero) f.ShowDialog(new WinWrap(owner)); else f.ShowDialog();
                return f.Result;
            }
        }

        void EnsureFolders()
        {
            if (Folders.Built == DateTime.MinValue) SafeRebuildFolders();
        }

        string LearnStatus()
        {
            if (learner != null) return "learning from your folders… " + learner.Progress;
            return Model.TotalDocs > 0 ? "learned from " + Model.TotalDocs.ToString("N0") + " emails" : "";
        }

        IntPtr ActiveHwnd()
        {
            try
            {
                var w = App.ActiveWindow() as IOleWindow;
                if (w != null) { IntPtr h; w.GetWindow(out h); return h; }
            }
            catch { }
            return IntPtr.Zero;
        }

        /// <summary>Items to act on: the open email in a read window, or the explorer selection (whole conversations if headers are selected).</summary>
        List<object> GetTargetItems(out Outlook.Inspector insp, out string curKey)
        {
            insp = null; curKey = null;
            var list = new List<object>();
            object w = App.ActiveWindow();
            var i = w as Outlook.Inspector;
            if (i != null)
            {
                object it = i.CurrentItem;
                var mi = it as Outlook.MailItem;
                if (mi != null && !mi.Sent) return list;
                insp = i; curKey = ParentKey(it); list.Add(it);
                return list;
            }
            var ex = w as Outlook.Explorer ?? App.ActiveExplorer();
            if (ex == null) return list;
            try { curKey = ex.CurrentFolder.EntryID; } catch { }
            var ids = new HashSet<string>();
            Outlook.Selection sel = ex.Selection;
            try
            {
                if (ex.CurrentFolder.Store.IsConversationEnabled)
                {
                    var hdrs = sel.GetSelection(Outlook.OlSelectionContents.olConversationHeaders);
                    foreach (object ho in hdrs)
                    {
                        var h = ho as Outlook.ConversationHeader;
                        if (h == null) continue;
                        foreach (object it in h.GetItems())
                        {
                            // Whole thread: every email shown in it, wherever it lives (e.g. own replies in Sent Items).
                            // Left out: drafts, and emails in folders Quick File does not list (Deleted Items, Junk, Outbox).
                            string pk = ParentKey(it);
                            if (pk != curKey && Folders.Get(pk) == null) continue;
                            var tm = it as Outlook.MailItem;
                            if (tm != null && !tm.Sent) continue;
                            string tid = ComStr(it, "EntryID");
                            if (tid != null && ids.Add(tid)) list.Add(it);
                        }
                    }
                }
            }
            catch { }
            foreach (object it in sel)
            {
                string id = ComStr(it, "EntryID");
                if (id != null && ids.Add(id)) list.Add(it);
            }
            return list;
        }

        internal List<Suggestion> Suggest(object item, string excludeKey) { return Suggest(item, excludeKey, null); }

        /// <summary>extra: a second email whose people and subject also count (the reply being sent, next to its original).</summary>
        internal List<Suggestion> Suggest(object item, string excludeKey, object extra)
        {
            var res = new List<Suggestion>();
            var seen = new HashSet<string>();
            if (excludeKey != null) seen.Add(excludeKey);
            foreach (var h in St.Hidden) seen.Add(h);
            var f = Features.Extract(item, own);
            if (f == null) return res;
            if (extra != null && extra != item)
            {
                var x = Features.Extract(extra, own, false);
                if (x != null) foreach (var kv in x.Tokens) if (kv.Key.StartsWith("r:") || kv.Key.StartsWith("s:")) f.Add(kv.Key, kv.Value);
            }

            var ck = Model.ConversationFolder(f.ConvId);
            var ce = Folders.Get(ck);
            if (ce != null && seen.Add(ce.Key)) res.Add(new Suggestion { E = ce, Tag = "same conversation", Score = 1000 });

            var cands = new HashSet<string>(Folders.SuggestibleKeys);
            foreach (var r in Model.Rank(f, cands, 8))
            {
                if (res.Count >= 5) break;
                var e = Folders.Get(r.Key);
                if (e == null || !seen.Add(e.Key)) continue;
                if (res.Count > 0 && r.Prob < 0.04) continue;
                res.Add(new Suggestion { E = e, Tag = string.IsNullOrEmpty(r.Reason) ? "suggested" : r.Reason, Score = r.Prob * 100 });
            }
            return res;
        }

        void DoMove(List<object> items, FolderEntry target, Outlook.Inspector insp, bool goAfter, bool toast)
        {
            var folder = Folders.Open(target);
            var batch = new UndoBatch { Target = target };
            suppressLearn++;
            try
            {
                foreach (var it in items)
                {
                    try
                    {
                        var src = ComGet(it, "Parent") as Outlook.MAPIFolder;
                        if (src != null && src.EntryID == target.Key) continue;
                        Feats f = target.Suggestible ? Features.Extract(it, own) : null;
                        bool wasUnread = false;
                        if (Cfg.MarkReadOnMove)
                            try { wasUnread = (bool)ComGet(it, "UnRead"); if (wasUnread) { ComSet(it, "UnRead", false); ComCall(it, "Save"); } } catch { }
                        string subj = ComStr(it, "Subject");
                        var moved = ComCall(it, "Move", folder);
                        var from = src == null ? null : Folders.Get(src.EntryID);
                        Log.Action("Moved", subj, (from != null ? from.Path : src != null ? src.Name : "?") + "  ->  " + target.Path);
                        if (f != null) Model.Learn(target.Key, f);
                        batch.Items.Add(new UndoItem
                        {
                            EntryID = ComStr(moved, "EntryID"), StoreID = target.StoreID,
                            SrcKey = src == null ? null : src.EntryID, SrcStore = src == null ? null : src.StoreID, F = f, WasUnread = wasUnread
                        });
                    }
                    catch (Exception ex) { Log.Error("move item", ex); }
                }
            }
            finally { suppressLearn--; }

            if (batch.Items.Count == 0) return;
            St.Touch(target.Key, Cfg.RecentCount);
            lastUndo = batch;
            if (insp != null && Cfg.CloseReadWindowAfterMove)
                try { ((Outlook._Inspector)insp).Close(Outlook.OlInspectorClose.olDiscard); } catch { }
            if (goAfter) OpenFolder(target);
            if (toast && Cfg.ShowMoveBanner)
            {
                string what = batch.Items.Count == 1 ? "Moved to " : "Moved " + batch.Items.Count + " items to ";
                Toast.Show(ActiveHwnd(), what + target.Path, () => Guard("undo", UndoLast), goAfter ? null : (Action)(() => Guard("open", () => OpenFolder(target))));
            }
        }

        internal void UndoLast() { UndoLast(false); }

        void UndoLast(bool quiet)
        {
            var b = lastUndo;
            lastUndo = null;
            lastRestored.Clear();
            if (b == null) { System.Media.SystemSounds.Beep.Play(); return; }
            int n = 0;
            suppressLearn++;
            try
            {
                foreach (var u in b.Items)
                {
                    try
                    {
                        if (u.SrcKey == null) continue;
                        var item = Ns.GetItemFromID(u.EntryID, u.StoreID);
                        var back = ComCall(item, "Move", Ns.GetFolderFromID(u.SrcKey, u.SrcStore));
                        if (u.WasUnread) try { ComSet(back, "UnRead", true); ComCall(back, "Save"); } catch { }
                        if (back != null) lastRestored.Add(back);
                        var to = Folders.Get(u.SrcKey);
                        Log.Action("Move undone", ComStr(back ?? item, "Subject"), b.Target.Path + "  ->  " + (to != null ? to.Path : "where it was"));
                        if (u.F != null) Model.Unlearn(b.Target.Key, u.F);
                        n++;
                    }
                    catch (Exception ex) { Log.Error("undo item", ex); }
                }
            }
            finally { suppressLearn--; }
            if (!quiet) Toast.Show(ActiveHwnd(), n == 1 ? "Move undone" : n + " items moved back", null, null);
        }

        // ------------------------------------------------------------------ learning from moves made outside the add-in

        internal void OnBeforeItemMove(object item, Outlook.MAPIFolder moveTo, ref bool cancel)
        {
            if (suppressLearn > 0 || moveTo == null) return;
            try
            {
                var e = Folders.Get(moveTo.EntryID);
                if (e == null || !e.Suggestible) return;
                var f = Features.Extract(item, own);
                if (f != null) { Model.Learn(e.Key, f); St.Touch(e.Key, Cfg.RecentCount); }
            }
            catch (Exception ex) { Log.Error("BeforeItemMove", ex); }
        }

        void StartLearning()
        {
            if (learner != null) return;
            learner = new HistoryLearner(this);
            learner.Done += () =>
            {
                Model.LearnedFromHistory = true;
                Model.Save(Paths.Model);
                Log.Write("History learning done: " + Model.TotalDocs + " emails");
                learner = null;
            };
            learner.Start();
        }

        // ------------------------------------------------------------------ file after send

        internal void WatchForReplies(Outlook.MailItem m, Outlook.Inspector insp)
        {
            try
            {
                if (m == null || !m.Sent) return;
                if (insp == null)
                {
                    if (selectionWatch != null && selectionWatch.Same(m)) return;
                    if (selectionWatch != null) selectionWatch.Detach();
                    selectionWatch = new ItemWatch(this, m);
                }
                else if (!inspectorWatches.ContainsKey(insp))
                {
                    inspectorWatches[insp] = new ItemWatch(this, m);
                    ((Outlook.InspectorEvents_10_Event)insp).Close += () =>
                    {
                        ItemWatch w;
                        if (inspectorWatches.TryGetValue(insp, out w)) { w.Detach(); inspectorWatches.Remove(insp); }
                    };
                }
            }
            catch (Exception ex) { Log.Error("watch", ex); }
        }

        void OnNewInspector(Outlook.Inspector insp)
        {
            try { WatchForReplies(insp.CurrentItem as Outlook.MailItem, insp); } catch { }
        }

        internal void TagResponse(Outlook.MailItem original, object response)
        {
            try
            {
                var parent = original.Parent as Outlook.MAPIFolder;
                if (parent == null) return;
                SetProp(response, PropOrig, original.EntryID + "|" + parent.StoreID);
            }
            catch (Exception ex) { Log.Error("tag response", ex); }
        }

        const string DeleteTag = "#delete";

        void OnItemSend(object item, ref bool cancel)
        {
            try
            {
                if (Cfg.AfterSend == "off") return;
                var m = item as Outlook.MailItem;
                if (m == null) return;
                EnsureFolders();

                Outlook.MailItem orig = null;
                string tag = GetProp(m, PropOrig);
                if (!string.IsNullOrEmpty(tag))
                {
                    var p = tag.Split('|');
                    try { orig = Ns.GetItemFromID(p[0], p.Length > 1 ? p[1] : null) as Outlook.MailItem; } catch { }
                }
                if (orig == null && !Cfg.PromptForNewMail) return;

                string origFolder = orig != null ? ParentKey(orig) : null;
                var sugg = Suggest(orig ?? (object)m, null, orig != null ? m : null);
                Log.Write("Send suggestions (" + (orig != null ? "reply/forward" : "new email") + "): " +
                    string.Join("; ", sugg.Take(3).Select(x => x.E.Name + " [" + x.Tag + "]")));
                // The original's current folder is usually a fine answer for "where does the sent copy go" unless it's the Inbox.
                var of = Folders.Get(origFolder);
                if (of != null && of.Suggestible && !sugg.Any(s => s.E.Key == of.Key))
                    sugg.Insert(0, new Suggestion { E = of, Tag = "where the original is" });

                PickResult res = null;
                if (Cfg.AfterSend == "auto")
                {
                    var conv = sugg.FirstOrDefault(s => s.Tag == "same conversation" || s.Tag == "where the original is");
                    if (conv != null) res = new PickResult { Folder = conv.E, MoveOriginal = orig != null, MoveSent = true };
                }
                if (res == null)
                {
                    string subj = ""; try { subj = m.Subject; } catch { }
                    res = Pick(PickMode.AfterSend, "File after sending: " + subj, sugg, orig != null);
                }
                string sentSubj = ""; try { sentSubj = m.Subject; } catch { }
                // Popup closed with the X or Esc: nothing was chosen, so the email is not sent and stays open.
                if (res == null) { cancel = true; Log.Action("Send cancelled", sentSubj, "popup closed without a choice"); return; }
                if (res.KeepInSent) { Log.Action("Sent", sentSubj, "copy kept in Sent Items"); return; }
                if (res.DeleteSent) { Log.Action("Sent", sentSubj, "copy put in Deleted Items"); SetProp(m, PropMoveTo, DeleteTag); return; }
                Log.Action("Sent", sentSubj, "to be filed in " + res.Folder.Path + (res.MoveSent ? "" : " (original only)"));

                if (res.MoveSent) SetProp(m, PropMoveTo, res.Folder.Key + "|" + res.Folder.StoreID);
                if (res.MoveOriginal && orig != null && origFolder != res.Folder.Key)
                {
                    var target = res.Folder;
                    var o = orig;
                    Later(800, () => MoveForSend(o, target, true));
                }
                else St.Touch(res.Folder.Key, Cfg.RecentCount);
            }
            catch (Exception ex) { Log.Error("ItemSend", ex); }
        }

        void OnSentItemAdd(object item)
        {
            try
            {
                string tag = GetProp(item, PropMoveTo);
                if (string.IsNullOrEmpty(tag)) return;
                try
                {
                    var pa = (Outlook.PropertyAccessor)ComGet(item, "PropertyAccessor");
                    pa.DeleteProperty(PS + PropMoveTo);
                    ComCall(item, "Save");
                }
                catch { }
                if (tag == DeleteTag)
                {
                    // "Send and delete": the copy goes to Deleted Items, so it can still be recovered.
                    Later(500, () => { try { ComCall(item, "Delete"); } catch (Exception ex) { Log.Error("delete sent copy", ex); } });
                    return;
                }
                var e = Folders.Get(tag.Split('|')[0]);
                if (e == null) return;
                Later(500, () => MoveForSend(item, e, false));
            }
            catch (Exception ex) { Log.Error("SentItemAdd", ex); }
        }

        /// <summary>Moves the original or the sent copy after a send. Both moves of one send share one Undo.</summary>
        void MoveForSend(object item, FolderEntry target, bool toast)
        {
            var prev = lastUndo;
            DoMove(new List<object> { item }, target, null, false, toast);
            if (lastUndo == null || lastUndo == prev) return;
            lastUndo.FromSend = true;
            if (prev != null && prev.FromSend && prev.Target.Key == target.Key && (DateTime.Now - prev.When).TotalSeconds < 120)
                lastUndo.Items.AddRange(prev.Items);
        }

        void Later(int ms, Action a)
        {
            var t = new Timer { Interval = ms };
            t.Tick += (s, e) => { t.Stop(); t.Dispose(); Guard("deferred", a); };
            t.Start();
        }

        // ------------------------------------------------------------------ ribbon

        public string GetCustomUI(string RibbonID)
        {
            Log.Write("GetCustomUI " + RibbonID);
            if (RibbonID != "Microsoft.Outlook.Explorer" && RibbonID != "Microsoft.Outlook.Mail.Read") return null;
            string tab = RibbonID == "Microsoft.Outlook.Explorer" ? "TabMail" : "TabReadMessage";
            string pos = RibbonID == "Microsoft.Outlook.Explorer" ? " insertBeforeMso=\"GroupMoveActions\"" : "";
            return
@"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""OnRibbonLoad"">
  <ribbon><tabs><tab idMso=""" + tab + @"""><group id=""oqfGroup"" label=""Quick File""" + pos + @">
    <button id=""oqfMove"" label=""Move to…"" size=""large"" imageMso=""MoveToFolderMenu"" onAction=""OnMove"" screentip=""Move to folder"" supertip=""Search all folders and move the selected email(s). " + SecurityElement.Escape(Cfg.MoveKey) + @""" />
    <dynamicMenu id=""oqfSuggest"" label=""Suggested"" size=""large"" imageMso=""TipWizardHelp"" getContent=""GetSuggestMenu"" invalidateContentOnDrop=""true"" screentip=""Suggested folders for this email"" />
    <button id=""oqfGo"" label=""Go to…"" imageMso=""FindDialog"" onAction=""OnGo"" screentip=""Go to folder"" supertip=""" + SecurityElement.Escape(Cfg.GoKey) + @""" />
    <button id=""oqfUndo"" label=""Undo move"" imageMso=""Undo"" onAction=""OnUndo"" screentip=""Undo last move"" supertip=""" + SecurityElement.Escape(Cfg.UndoKey) + @""" />
    <button id=""oqfSettings"" label=""Settings"" imageMso=""ControlProperties"" onAction=""OnSettings"" />
  </group></tab></tabs></ribbon>
</customUI>";
        }

        public void OnRibbonLoad(Office.IRibbonUI r) { ribbon = r; }
        public void OnMove(Office.IRibbonControl c) { Guard("ribbon move", ShowMove); }
        public void OnGo(Office.IRibbonControl c) { Guard("ribbon go", ShowGoTo); }
        public void OnUndo(Office.IRibbonControl c) { Guard("ribbon undo", UndoLast); }

        public string GetSuggestMenu(Office.IRibbonControl c)
        {
            var sb = new StringBuilder(@"<menu xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">");
            try
            {
                EnsureFolders();
                Outlook.Inspector insp; string curKey;
                var items = GetTargetItems(out insp, out curKey);
                menuSuggestions = items.Count > 0 ? Suggest(items[0], curKey) : new List<Suggestion>();
                for (int i = 0; i < menuSuggestions.Count; i++)
                {
                    var s = menuSuggestions[i];
                    sb.AppendFormat(@"<button id=""oqfS{0}"" tag=""{0}"" label=""{1}"" description=""{2}"" onAction=""OnSuggestPick"" />",
                        i, SecurityElement.Escape(s.E.Name), SecurityElement.Escape(s.E.Path + (string.IsNullOrEmpty(s.Tag) ? "" : "  —  " + s.Tag)));
                }
                if (menuSuggestions.Count == 0)
                    sb.Append(@"<button id=""oqfNone"" label=""No suggestions yet"" enabled=""false"" />");
                sb.Append(@"<menuSeparator id=""oqfSep"" /><button id=""oqfMore"" label=""Other folder…"" onAction=""OnMove"" />");
            }
            catch (Exception ex) { Log.Error("suggest menu", ex); }
            sb.Append("</menu>");
            return sb.ToString();
        }

        public void OnSuggestPick(Office.IRibbonControl c)
        {
            Guard("suggest pick", () =>
            {
                int i = int.Parse(c.Tag);
                if (i < 0 || i >= menuSuggestions.Count) return;
                Outlook.Inspector insp; string curKey;
                var items = GetTargetItems(out insp, out curKey);
                if (items.Count > 0) DoMove(items, menuSuggestions[i].E, insp, false, true);
            });
        }

        public void OnSettings(Office.IRibbonControl c)
        {
            Guard("settings", () =>
            {
                Func<string> status = () =>
                {
                    string s = LearnStatus();
                    return "Quick File " + AppVersion + (newVersion == null ? "" : "  -  version " + newVersion + " is available at " + HomeUrl) + "\n"
                        + (s.Length > 0 ? "Suggestions: " + s + ".\n" : "") + Folders.All.Count + " folders indexed.\nData: " + Paths.Dir
                        + "\n" + Perf.Summary()
                        + (Log.LastError == null ? "" : "\nLog problem: " + Log.LastError);
                };
                using (var f = new SettingsForm(Cfg, status))
                {
                    if (f.ShowDialog(new WinWrap(ActiveHwnd())) != DialogResult.OK) return;
                    LoadKeys();
                    if (f.RefreshRequested) SafeRebuildFolders();
                    if (f.RelearnRequested)
                    {
                        if (learner != null) { learner.Stop(); learner = null; }
                        Model.Clear();
                        SafeRebuildFolders();
                        StartLearning();
                    }
                    if (ribbon != null) ribbon.Invalidate();
                }
            });
        }

        // ------------------------------------------------------------------ late-bound helpers (work for any item type)

        internal static object ComGet(object o, string prop)
        {
            return o.GetType().InvokeMember(prop, BindingFlags.GetProperty, null, o, null);
        }
        internal static void ComSet(object o, string prop, object value)
        {
            o.GetType().InvokeMember(prop, BindingFlags.SetProperty, null, o, new[] { value });
        }
        internal static string ComStr(object o, string prop)
        {
            try { return ComGet(o, prop) as string; } catch { return null; }
        }
        internal static object ComCall(object o, string method, params object[] args)
        {
            return o.GetType().InvokeMember(method, BindingFlags.InvokeMethod, null, o, args);
        }
        static string ParentKey(object item)
        {
            try { var p = ComGet(item, "Parent") as Outlook.MAPIFolder; return p == null ? null : p.EntryID; } catch { return null; }
        }
        static void SetProp(object item, string name, string value)
        {
            var pa = (Outlook.PropertyAccessor)ComGet(item, "PropertyAccessor");
            pa.SetProperty(PS + name, value);
        }
        static string GetProp(object item, string name)
        {
            try { var pa = (Outlook.PropertyAccessor)ComGet(item, "PropertyAccessor"); return pa.GetProperty(PS + name) as string; }
            catch { return null; }
        }

        // ------------------------------------------------------------------ nested helpers

        class UndoItem { public string EntryID, StoreID, SrcKey, SrcStore; public Feats F; public bool WasUnread; }
        class UndoBatch { public FolderEntry Target; public bool FromSend; public DateTime When = DateTime.Now; public List<UndoItem> Items = new List<UndoItem>(); }

        internal class ExplorerWatch
        {
            readonly Connect c;
            readonly Outlook.Explorer ex;
            Outlook.Folder cur;

            public ExplorerWatch(Connect c, Outlook.Explorer ex)
            {
                this.c = c; this.ex = ex;
                ex.FolderSwitch += Rehook;
                ex.SelectionChange += OnSelection;
                ((Outlook.ExplorerEvents_10_Event)ex).Close += () => { Unhook(); c.explorerWatches.Remove(this); };
                Rehook();
            }

            void Rehook()
            {
                try
                {
                    Unhook();
                    cur = ex.CurrentFolder as Outlook.Folder;
                    if (cur != null) cur.BeforeItemMove += c.OnBeforeItemMove;
                }
                catch (Exception e) { Log.Error("rehook", e); }
            }

            void Unhook()
            {
                try { if (cur != null) cur.BeforeItemMove -= c.OnBeforeItemMove; } catch { }
                cur = null;
            }

            void OnSelection()
            {
                try
                {
                    var sel = ex.Selection;
                    if (sel.Count == 1) c.WatchForReplies(sel[1] as Outlook.MailItem, null);
                }
                catch { }
            }
        }

        internal class ItemWatch
        {
            readonly Connect c;
            readonly Outlook.MailItem m;
            readonly string id;
            readonly Outlook.ItemEvents_10_ReplyEventHandler reply;
            readonly Outlook.ItemEvents_10_ReplyAllEventHandler replyAll;
            readonly Outlook.ItemEvents_10_ForwardEventHandler forward;

            public ItemWatch(Connect c, Outlook.MailItem m)
            {
                this.c = c; this.m = m;
                id = m.EntryID;
                reply = (object r, ref bool cancel) => c.TagResponse(m, r);
                replyAll = (object r, ref bool cancel) => c.TagResponse(m, r);
                forward = (object r, ref bool cancel) => c.TagResponse(m, r);
                var ev = (Outlook.ItemEvents_10_Event)m;
                ev.Reply += reply; ev.ReplyAll += replyAll; ev.Forward += forward;
            }

            public bool Same(Outlook.MailItem other) { try { return other.EntryID == id; } catch { return false; } }

            public void Detach()
            {
                try
                {
                    var ev = (Outlook.ItemEvents_10_Event)m;
                    ev.Reply -= reply; ev.ReplyAll -= replyAll; ev.Forward -= forward;
                }
                catch { }
            }
        }

        /// <summary>One-off scan of already-filed mail, done in small slices on the UI thread so Outlook stays responsive.</summary>
        internal class HistoryLearner
        {
            readonly Connect c;
            readonly Queue<FolderEntry> queue;
            readonly Timer timer = new Timer { Interval = 40 };
            readonly DateTime cutoff;
            readonly int perFolder;
            readonly int totalFolders;
            FolderEntry cur;
            Outlook.Items items;
            int index, count, folderDone, learned;
            public event Action Done;

            public HistoryLearner(Connect c)
            {
                this.c = c;
                queue = new Queue<FolderEntry>(c.Folders.All.Where(x => x.Suggestible));
                totalFolders = queue.Count;
                cutoff = DateTime.Now.AddMonths(-Math.Max(1, c.Cfg.LearnMonths));
                perFolder = Math.Max(10, c.Cfg.LearnPerFolder);
                timer.Tick += (s, e) => Perf.Run(Step);
            }

            public string Progress
            {
                get
                {
                    int pct = totalFolders == 0 ? 100 : (int)(100.0 * folderDone / totalFolders);
                    return string.Format("{0}% done ({1} of {2} folders, {3:N0} emails read)", pct, folderDone, totalFolders, learned);
                }
            }
            public void Start() { Log.Write("History learning started over " + totalFolders + " folders"); timer.Start(); }
            public void Stop() { timer.Stop(); }

            void Step()
            {
                var start = DateTime.Now;
                c.suppressLearn++;
                try
                {
                    while ((DateTime.Now - start).TotalMilliseconds < 35)
                    {
                        if (items == null && !NextFolder()) { timer.Stop(); if (Done != null) Done(); return; }
                        if (index > count) { items = null; folderDone++; continue; }
                        object it = null;
                        try { it = items[index++]; } catch { items = null; folderDone++; continue; }
                        var m = it as Outlook.MailItem;
                        if (m == null) continue;
                        DateTime when;
                        try { when = m.ReceivedTime; } catch { when = DateTime.Now; }
                        if (when < cutoff) { items = null; folderDone++; continue; }
                        var f = Features.Extract(m, c.own);
                        if (f != null) { c.Model.Learn(cur.Key, f); learned++; }
                        Marshal.ReleaseComObject(m);
                    }
                }
                catch (Exception ex) { Log.Error("learn step", ex); items = null; folderDone++; }
                finally { c.suppressLearn--; }
            }

            bool NextFolder()
            {
                while (queue.Count > 0)
                {
                    cur = queue.Dequeue();
                    try
                    {
                        var folder = c.Folders.Open(cur);
                        items = folder.Items;
                        items.Sort("[ReceivedTime]", true);
                        count = Math.Min(items.Count, perFolder);
                        index = 1;
                        if (count > 0) return true;
                    }
                    catch { }
                    folderDone++;
                }
                items = null;
                return false;
            }
        }
    }
}
