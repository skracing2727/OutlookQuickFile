using System;
using System.Collections.Generic;
using System.IO;
using System.Web.Script.Serialization;

namespace OutlookQuickFile
{
    public class Settings
    {
        public string MoveKey { get; set; }
        public string GoKey { get; set; }
        public string UndoKey { get; set; }
        /// <summary>"prompt" = ask after sending a reply/forward; "auto" = file silently when the thread's folder is known, else ask; "off".</summary>
        public string AfterSend { get; set; }
        public bool PromptForNewMail { get; set; }
        public int RecentCount { get; set; }
        public int LearnMonths { get; set; }
        public int LearnPerFolder { get; set; }
        public bool CloseReadWindowAfterMove { get; set; }
        public bool ShowMoveBanner { get; set; }
        public bool MarkReadOnMove { get; set; }
        public bool CheckUpdates { get; set; }
        public List<string> ExcludeFolderNames { get; set; }

        public Settings()
        {
            MoveKey = "Ctrl+Shift+V";
            GoKey = "Ctrl+Y";
            UndoKey = "Ctrl+Shift+Z";
            AfterSend = "prompt";
            PromptForNewMail = true;
            RecentCount = 10;
            LearnMonths = 12;
            LearnPerFolder = 200;
            CloseReadWindowAfterMove = true;
            MarkReadOnMove = true;
            CheckUpdates = true;
            ExcludeFolderNames = new List<string> {
                "Conversation History", "Sync Issues", "Conflicts", "Local Failures", "Server Failures",
                "RSS Feeds", "RSS Subscriptions", "Yammer Root", "ExternalContacts", "Files",
                "Social Activity Notifications", "Quick Step Settings", "Conversation Action Settings",
                "PersonMetadata", "Outbox", "Drafts", "Junk Email", "Junk E-mail", "Spam", "Deleted Items", "Trash", "Bin"
            };
        }

        public static Settings Load() { return Json.Load<Settings>(Paths.Settings) ?? new Settings(); }
        public void Save() { Json.Save(Paths.Settings, this); }
    }

    public class State
    {
        public List<string> Recent { get; set; }
        public List<string> Pinned { get; set; }
        public List<string> Hidden { get; set; }

        public State() { Recent = new List<string>(); Pinned = new List<string>(); Hidden = new List<string>(); }

        public void Touch(string key, int max)
        {
            Recent.Remove(key);
            Recent.Insert(0, key);
            while (Recent.Count > Math.Max(max, 1) * 3) Recent.RemoveAt(Recent.Count - 1);
        }

        public static State Load()
        {
            var s = Json.Load<State>(Paths.State) ?? new State();
            if (s.Recent == null) s.Recent = new List<string>();
            if (s.Pinned == null) s.Pinned = new List<string>();
            if (s.Hidden == null) s.Hidden = new List<string>();
            return s;
        }
        public void Save() { Json.Save(Paths.State, this); }
    }

    static class Json
    {
        public static T Load<T>(string path) where T : class
        {
            try
            {
                if (!File.Exists(path)) return null;
                return new JavaScriptSerializer().Deserialize<T>(File.ReadAllText(path));
            }
            catch (Exception ex) { Log.Error("load " + path, ex); return null; }
        }

        public static void Save(string path, object o)
        {
            try
            {
                string json = new JavaScriptSerializer().Serialize(o);
                json = Pretty(json);
                string tmp = path + ".tmp";
                File.WriteAllText(tmp, json);
                if (File.Exists(path)) File.Replace(tmp, path, null); else File.Move(tmp, path);
            }
            catch (Exception ex) { Log.Error("save " + path, ex); }
        }

        // Minimal indenter so settings.json is hand-editable.
        static string Pretty(string json)
        {
            var sb = new System.Text.StringBuilder();
            int indent = 0; bool inStr = false;
            for (int i = 0; i < json.Length; i++)
            {
                char c = json[i];
                if (c == '"' && (i == 0 || json[i - 1] != '\\')) inStr = !inStr;
                if (inStr) { sb.Append(c); continue; }
                switch (c)
                {
                    case '{': case '[': sb.Append(c).Append('\n').Append(new string(' ', ++indent * 2)); break;
                    case '}': case ']': sb.Append('\n').Append(new string(' ', --indent * 2)).Append(c); break;
                    case ',': sb.Append(c).Append('\n').Append(new string(' ', indent * 2)); break;
                    case ':': sb.Append(": "); break;
                    default: sb.Append(c); break;
                }
            }
            return sb.ToString();
        }
    }
}
