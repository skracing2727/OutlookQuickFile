using System;
using System.Collections.Generic;
using System.Linq;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickFile
{
    public class FolderEntry
    {
        public string Key;        // EntryID
        public string StoreID;
        public string Name;
        public string Path;       // "Account › Parent › Name"
        public string NameLower;
        public string PathLower;
        public bool Suggestible;  // false for Inbox / Sent Items (valid targets, never suggested or learned)
        public int Depth;
    }

    /// <summary>Snapshot of every mail folder in every store, built once and searched in memory.</summary>
    public class FolderCache
    {
        public const string Sep = " › ";
        public List<FolderEntry> All = new List<FolderEntry>();
        public Dictionary<string, FolderEntry> ByKey = new Dictionary<string, FolderEntry>();
        public DateTime Built = DateTime.MinValue;

        readonly Outlook.NameSpace ns;
        public FolderCache(Outlook.NameSpace ns) { this.ns = ns; }

        static readonly Outlook.OlDefaultFolders[] Excluded = {
            Outlook.OlDefaultFolders.olFolderDeletedItems, Outlook.OlDefaultFolders.olFolderOutbox,
            Outlook.OlDefaultFolders.olFolderDrafts, Outlook.OlDefaultFolders.olFolderJunk,
            Outlook.OlDefaultFolders.olFolderConflicts, Outlook.OlDefaultFolders.olFolderLocalFailures,
            Outlook.OlDefaultFolders.olFolderServerFailures, Outlook.OlDefaultFolders.olFolderSyncIssues,
            Outlook.OlDefaultFolders.olFolderRssFeeds
        };
        static readonly Outlook.OlDefaultFolders[] NotSuggestible = {
            Outlook.OlDefaultFolders.olFolderInbox, Outlook.OlDefaultFolders.olFolderSentMail
        };

        public void Build(Settings cfg)
        {
            var all = new List<FolderEntry>();
            var names = new HashSet<string>(cfg.ExcludeFolderNames ?? new List<string>(), StringComparer.OrdinalIgnoreCase);
            var started = DateTime.Now;
            foreach (Outlook.Store store in ns.Stores)
            {
                try
                {
                    if (store.ExchangeStoreType == Outlook.OlExchangeStoreType.olExchangePublicFolder) continue;
                    var excluded = new HashSet<string>();
                    var noSuggest = new HashSet<string>();
                    foreach (var d in Excluded) { var id = DefaultId(store, d); if (id != null) excluded.Add(id); }
                    foreach (var d in NotSuggestible) { var id = DefaultId(store, d); if (id != null) noSuggest.Add(id); }
                    var root = store.GetRootFolder();
                    string storeName = store.DisplayName;
                    foreach (Outlook.MAPIFolder f in root.Folders)
                        Walk(f, storeName, store.StoreID, 1, excluded, noSuggest, names, all);
                }
                catch (Exception ex) { Log.Error("walk store", ex); }
            }
            // A full listing replaces a step-by-step one that was under way.
            var after = onDone; onDone = null; stack = null; if (stepTimer != null) stepTimer.Stop();
            Commit(all, started, true);
            if (after != null) after();
        }

        /// <summary>Raised when the list was replaced or a listing started (for the popup's status line).</summary>
        public event Action Changed;
        public bool Building { get { return stack != null; } }

        void Commit(List<FolderEntry> all, DateTime started, bool fresh)
        {
            All = all;
            var by = new Dictionary<string, FolderEntry>();
            foreach (var e in all) by[e.Key] = e;
            ByKey = by;
            Built = DateTime.Now;
            if (fresh)
            {
                Log.Write(string.Format("Folder cache: {0} folders in {1:0} ms", all.Count, (DateTime.Now - started).TotalMilliseconds));
                Save();
            }
            var c = Changed; if (c != null) c();
        }

        // ---- saved copy: the list from the last run is ready at once, before Outlook has been asked anything

        public string SavePath;

        void Save()
        {
            if (SavePath == null) return;
            try
            {
                var sb = new System.Text.StringBuilder();
                foreach (var e in All)
                    sb.Append(e.Key).Append('\t').Append(e.StoreID).Append('\t').Append(e.Depth).Append('\t').Append(e.Suggestible ? '1' : '0')
                      .Append('\t').Append(Clean(e.Name)).Append('\t').Append(Clean(e.Path)).Append('\n');
                System.IO.File.WriteAllText(SavePath, sb.ToString(), System.Text.Encoding.UTF8);
            }
            catch (Exception ex) { Log.Error("save folder list", ex); }
        }

        static string Clean(string s) { return s.Replace('\t', ' ').Replace('\n', ' ').Replace('\r', ' '); }

        public void LoadSaved()
        {
            try
            {
                if (SavePath == null || !System.IO.File.Exists(SavePath)) return;
                var all = new List<FolderEntry>();
                foreach (string line in System.IO.File.ReadAllLines(SavePath, System.Text.Encoding.UTF8))
                {
                    string[] p = line.Split('\t');
                    if (p.Length != 6) continue;
                    all.Add(new FolderEntry
                    {
                        Key = p[0], StoreID = p[1], Depth = int.Parse(p[2]), Suggestible = p[3] == "1", Name = p[4], Path = p[5],
                        NameLower = p[4].ToLowerInvariant(), PathLower = p[5].ToLowerInvariant()
                    });
                }
                if (all.Count > 0) Commit(all, DateTime.Now, false);
            }
            catch (Exception ex) { Log.Error("load folder list", ex); }
        }

        // ---- step-by-step listing: a few folders at a time between Outlook's own work, so Outlook never freezes

        class Frame { public Outlook.MAPIFolder F; public string Parent, StoreID; public int Depth; public HashSet<string> Ex, NoSug; }
        System.Windows.Forms.Timer stepTimer;
        Stack<Frame> stack;
        Queue<Outlook.Store> stores;
        List<FolderEntry> pending;
        HashSet<string> pNames;
        Action onDone;
        DateTime pStart;

        public void BeginBuild(Settings cfg, Action done)
        {
            if (stack != null) { onDone += done; return; }
            lastCfg = cfg;
            pending = new List<FolderEntry>();
            pNames = new HashSet<string>(cfg.ExcludeFolderNames ?? new List<string>(), StringComparer.OrdinalIgnoreCase);
            stores = new Queue<Outlook.Store>();
            foreach (Outlook.Store s in ns.Stores) stores.Enqueue(s);
            stack = new Stack<Frame>();
            onDone = done; pStart = DateTime.Now;
            if (stepTimer == null) { stepTimer = new System.Windows.Forms.Timer { Interval = 15 }; stepTimer.Tick += (s, e) => Perf.Run(Step); }
            stepTimer.Start();
            var c = Changed; if (c != null) c();
        }

        void Step()
        {
            if (stack == null) { stepTimer.Stop(); return; }
            var sw = System.Diagnostics.Stopwatch.StartNew();
            while (stack != null && sw.ElapsedMilliseconds < 25)
            {
                try
                {
                    if (stack.Count > 0) Visit(stack.Pop());
                    else if (stores.Count > 0) OpenStore(stores.Dequeue());
                    else
                    {
                        var d = onDone; onDone = null; stack = null; stepTimer.Stop();
                        Commit(pending, pStart, true);
                        if (d != null) d();
                    }
                }
                catch (Exception ex) { Log.Error("folder step", ex); }
            }
        }

        void OpenStore(Outlook.Store store)
        {
            if (store.ExchangeStoreType == Outlook.OlExchangeStoreType.olExchangePublicFolder) return;
            var excluded = new HashSet<string>();
            var noSuggest = new HashSet<string>();
            foreach (var d in Excluded) { var id = DefaultId(store, d); if (id != null) excluded.Add(id); }
            foreach (var d in NotSuggestible) { var id = DefaultId(store, d); if (id != null) noSuggest.Add(id); }
            PushChildren(store.GetRootFolder(), store.DisplayName, store.StoreID, 1, excluded, noSuggest);
        }

        // Children go on the stack last-first, so folders come out in the same order as the all-at-once listing.
        void PushChildren(Outlook.MAPIFolder f, string path, string storeId, int depth, HashSet<string> ex, HashSet<string> noSug)
        {
            var kids = new List<Outlook.MAPIFolder>();
            foreach (Outlook.MAPIFolder c in f.Folders) kids.Add(c);
            for (int i = kids.Count - 1; i >= 0; i--)
                stack.Push(new Frame { F = kids[i], Parent = path, StoreID = storeId, Depth = depth, Ex = ex, NoSug = noSug });
        }

        void Visit(Frame fr)
        {
            string id, name;
            try
            {
                id = fr.F.EntryID; name = fr.F.Name;
                if (fr.Ex.Contains(id) || pNames.Contains(name)) return;
                if (fr.F.DefaultItemType != Outlook.OlItemType.olMailItem) return;
            }
            catch { return; }
            string path = fr.Parent + Sep + name;
            pending.Add(new FolderEntry
            {
                Key = id, StoreID = fr.StoreID, Name = name, Path = path,
                NameLower = name.ToLowerInvariant(), PathLower = path.ToLowerInvariant(),
                Suggestible = !fr.NoSug.Contains(id), Depth = fr.Depth
            });
            try { PushChildren(fr.F, path, fr.StoreID, fr.Depth + 1, fr.Ex, fr.NoSug); } catch { }
        }

        static string DefaultId(Outlook.Store s, Outlook.OlDefaultFolders d)
        {
            try { var f = s.GetDefaultFolder(d); return f == null ? null : f.EntryID; } catch { return null; }
        }

        void Walk(Outlook.MAPIFolder f, string parentPath, string storeId, int depth,
                  HashSet<string> excluded, HashSet<string> noSuggest, HashSet<string> names, List<FolderEntry> outList)
        {
            string id, name;
            try
            {
                id = f.EntryID; name = f.Name;
                if (excluded.Contains(id) || names.Contains(name)) return;
                if (f.DefaultItemType != Outlook.OlItemType.olMailItem) return;
            }
            catch { return; }
            string path = parentPath + Sep + name;
            var e = new FolderEntry
            {
                Key = id, StoreID = storeId, Name = name, Path = path,
                NameLower = name.ToLowerInvariant(), PathLower = path.ToLowerInvariant(),
                Suggestible = !noSuggest.Contains(id), Depth = depth
            };
            outList.Add(e);
            try
            {
                foreach (Outlook.MAPIFolder c in f.Folders)
                    Walk(c, path, storeId, depth + 1, excluded, noSuggest, names, outList);
            }
            catch { }
        }

        /// <summary>Creates a mail folder inside the given one and adds it to the list at once.
        /// If a folder of that name is already there, that one is returned and nothing is created.</summary>
        public FolderEntry CreateChild(FolderEntry parent, string name, out bool existed)
        {
            existed = false;
            name = (name ?? "").Trim();
            if (name.Length == 0) throw new ArgumentException("The folder needs a name.");
            var pf = Open(parent);
            Outlook.MAPIFolder made = null;
            foreach (Outlook.MAPIFolder c in pf.Folders)
                if (string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)) { made = c; existed = true; break; }
            if (made == null) made = pf.Folders.Add(name, Type.Missing);

            string id = made.EntryID;
            var known = Get(id);
            if (known != null) return known;
            string realName = made.Name, path = parent.Path + Sep + realName;
            var e = new FolderEntry
            {
                Key = id, StoreID = parent.StoreID, Name = realName, Path = path,
                NameLower = realName.ToLowerInvariant(), PathLower = path.ToLowerInvariant(),
                Suggestible = true, Depth = parent.Depth + 1
            };
            var all = new List<FolderEntry>(All);
            int at = all.IndexOf(parent);
            all.Insert(at < 0 ? all.Count : at + 1, e);
            // A step-by-step listing under way may already have passed the parent: start it again so it cannot drop the new folder.
            bool restart = stack != null;
            var after = onDone;
            if (restart) { stack = null; onDone = null; stepTimer.Stop(); }
            All = all;
            ByKey[e.Key] = e;
            Save();
            if (restart && lastCfg != null) BeginBuild(lastCfg, after);
            return e;
        }
        Settings lastCfg;

        public FolderEntry Get(string key)
        {
            FolderEntry e;
            return key != null && ByKey.TryGetValue(key, out e) ? e : null;
        }

        public Outlook.MAPIFolder Open(FolderEntry e)
        {
            return ns.GetFolderFromID(e.Key, e.StoreID);
        }

        public IEnumerable<string> SuggestibleKeys { get { return All.Where(x => x.Suggestible).Select(x => x.Key); } }
    }
}
