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
            All = all;
            ByKey = new Dictionary<string, FolderEntry>();
            foreach (var e in all) ByKey[e.Key] = e;
            Built = DateTime.Now;
            Log.Write(string.Format("Folder cache: {0} folders in {1:0} ms", all.Count, (DateTime.Now - started).TotalMilliseconds));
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
