using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookQuickFile
{
    public class Feats
    {
        public Dictionary<string, int> Tokens = new Dictionary<string, int>();
        public string ConvId;
        public void Add(string t, int w)
        {
            int c; Tokens.TryGetValue(t, out c); Tokens[t] = c + w;
        }
    }

    /// <summary>Turns an email into weighted tokens: sender, domain, recipients, subject, body, attachments.</summary>
    public static class Features
    {
        const string PR_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";
        const string PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F";

        static readonly Regex WordRx = new Regex(@"[\p{L}\p{N}][\p{L}\p{N}_\-]*[\p{L}\p{N}]|\p{L}", RegexOptions.Compiled);
        static readonly Regex SubjPrefix = new Regex(@"^\s*((re|fw|fwd|tr|aw|wg|rv|sv|vs|antw|ref)\s*(\[\d+\])?\s*:\s*)+", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        static readonly Regex QuoteCut = new Regex(
            @"^\s*(From:|De ?:|Von:|Van:|Da:|Från:|Fra:|-----\s*Original|_{10,}|On .{5,160} wrote:|Le .{5,160} a écrit|El .{5,160} escribió|Am .{5,160} schrieb|Sent from my|Envoyé de mon|Get Outlook for)",
            RegexOptions.Multiline | RegexOptions.IgnoreCase | RegexOptions.Compiled);
        static readonly Regex QuotedLine = new Regex(@"^\s*>.*$", RegexOptions.Multiline | RegexOptions.Compiled);
        static readonly Regex InlineImage = new Regex(@"^(image|outlook-|att)\d*", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        static readonly HashSet<string> Stop = new HashSet<string>((
            "the and for you your with this that from have are was were will would can could our out not but all any has had been about " +
            "into more than then them they their there what when which who how also just please thanks thank regards best hello dear hi " +
            "kind sent message email mail mailto http https www com let know get see one may per its it's i'm we're dont don't " +
            "le la les des une est pour que qui dans par sur avec pas vous nous merci bonjour cordialement bien mais ont sont " +
            "el los las del por para con una gracias saludos como este esta muy " +
            "der die das und ist nicht mit sie ich wir ihr den dem ein eine von auf für bitte danke gruß grüße " +
            "re fw fwd tr aw wg rv").Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries));

        public static readonly HashSet<string> FreeMail = new HashSet<string>(
            "gmail.com googlemail.com outlook.com hotmail.com hotmail.fr hotmail.co.uk live.com live.fr msn.com yahoo.com yahoo.fr icloud.com me.com aol.com proton.me protonmail.com gmx.com gmx.de web.de orange.fr free.fr wanadoo.fr sfr.fr laposte.net".Split(' '));

        public static Feats Extract(object item, HashSet<string> own, bool withBody = true)
        {
            var m = item as Outlook.MailItem;
            if (m == null) return null;
            var f = new Feats();
            try { f.ConvId = m.ConversationID; } catch { }

            string snd = SenderSmtp(m);
            if (snd != null && !own.Contains(snd))
            {
                f.Add("f:" + snd, 3);
                string d = Domain(snd);
                if (d != null) f.Add("d:" + d, FreeMail.Contains(d) ? 1 : 2);
            }

            try
            {
                int n = 0;
                foreach (Outlook.Recipient r in m.Recipients)
                {
                    if (++n > 15) break;
                    string a = RecipSmtp(r);
                    if (a == null || own.Contains(a)) continue;
                    f.Add("r:" + a, 1);
                    string d = Domain(a);
                    if (d != null && !FreeMail.Contains(d)) f.Add("rd:" + d, 1);
                }
            }
            catch { }

            string subj = null;
            try { subj = m.Subject; } catch { }
            if (!string.IsNullOrEmpty(subj))
                foreach (var w in Words(SubjPrefix.Replace(subj, ""), 2)) f.Add("s:" + w, 2);

            if (withBody)
            {
                string b = null;
                try { b = m.Body; } catch { }
                if (!string.IsNullOrEmpty(b))
                {
                    if (b.Length > 8000) b = b.Substring(0, 8000);
                    var mm = QuoteCut.Match(b);
                    if (mm.Success && mm.Index > 20) b = b.Substring(0, mm.Index);
                    b = QuotedLine.Replace(b, "");
                    if (b.Length > 2500) b = b.Substring(0, 2500);
                    int c = 0;
                    foreach (var w in Words(b, 3)) { if (++c > 150) break; f.Add("b:" + w, 1); }
                }
            }

            try
            {
                foreach (Outlook.Attachment a in m.Attachments)
                {
                    string fn = a.FileName;
                    if (string.IsNullOrEmpty(fn) || InlineImage.IsMatch(fn)) continue;
                    string ext = Path.GetExtension(fn).TrimStart('.').ToLowerInvariant();
                    if (ext.Length > 0 && ext.Length < 6) f.Add("a:" + ext, 1);
                    foreach (var w in Words(Path.GetFileNameWithoutExtension(fn), 3)) f.Add("an:" + w, 1);
                }
            }
            catch { }
            return f;
        }

        static IEnumerable<string> Words(string s, int minLen)
        {
            foreach (Match m in WordRx.Matches(s.ToLowerInvariant()))
            {
                string w = m.Value;
                if (w.Length < minLen || w.Length > 30 || Stop.Contains(w)) continue;
                if (w.All(char.IsDigit) && w.Length < 3) continue;
                yield return w;
            }
        }

        public static string Domain(string addr)
        {
            int i = addr.LastIndexOf('@');
            return i > 0 && i < addr.Length - 1 ? addr.Substring(i + 1) : null;
        }

        public static string SenderSmtp(Outlook.MailItem m)
        {
            try { var v = m.PropertyAccessor.GetProperty(PR_SENDER_SMTP) as string; if (v != null && v.Contains("@")) return v.ToLowerInvariant(); } catch { }
            try { var v = m.SenderEmailAddress; if (v != null && v.Contains("@")) return v.ToLowerInvariant(); } catch { }
            try
            {
                var ae = m.Sender;
                if (ae != null)
                {
                    var ex = ae.GetExchangeUser();
                    if (ex != null && !string.IsNullOrEmpty(ex.PrimarySmtpAddress)) return ex.PrimarySmtpAddress.ToLowerInvariant();
                }
            }
            catch { }
            return null;
        }

        static string RecipSmtp(Outlook.Recipient r)
        {
            try { var v = r.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS) as string; if (v != null && v.Contains("@")) return v.ToLowerInvariant(); } catch { }
            try { var v = r.Address; if (v != null && v.Contains("@")) return v.ToLowerInvariant(); } catch { }
            return null;
        }
    }

    public class Ranked
    {
        public string Key;
        public double Prob;
        public string Reason;
    }

    /// <summary>
    /// Multinomial naive Bayes over weighted tokens, one class per folder, plus a
    /// ConversationID -> folder map. Updated incrementally on every move; fully local.
    /// </summary>
    public class Classifier
    {
        class FolderModel
        {
            public int Docs;
            public long Total;
            public Dictionary<string, int> Counts = new Dictionary<string, int>();
        }

        readonly Dictionary<string, FolderModel> folders = new Dictionary<string, FolderModel>();
        readonly Dictionary<string, int> global = new Dictionary<string, int>();
        readonly Dictionary<string, string> conv = new Dictionary<string, string>();
        long globalTotal;
        int totalDocs;

        public bool Dirty;
        public bool LearnedFromHistory;
        public int TotalDocs { get { return totalDocs; } }

        public void Learn(string key, Feats f) { Apply(key, f, +1); }
        public void Unlearn(string key, Feats f) { Apply(key, f, -1); }

        void Apply(string key, Feats f, int sign)
        {
            if (f == null || key == null) return;
            FolderModel fm;
            if (!folders.TryGetValue(key, out fm)) { if (sign < 0) return; fm = new FolderModel(); folders[key] = fm; }
            fm.Docs = Math.Max(0, fm.Docs + sign);
            totalDocs = Math.Max(0, totalDocs + sign);
            foreach (var kv in f.Tokens)
            {
                int d = kv.Value * sign, c, g;
                fm.Counts.TryGetValue(kv.Key, out c);
                c += d;
                if (c <= 0) fm.Counts.Remove(kv.Key); else fm.Counts[kv.Key] = c;
                fm.Total = Math.Max(0, fm.Total + d);
                global.TryGetValue(kv.Key, out g);
                g += d;
                if (g <= 0) global.Remove(kv.Key); else global[kv.Key] = g;
                globalTotal = Math.Max(0, globalTotal + d);
            }
            if (!string.IsNullOrEmpty(f.ConvId))
            {
                if (sign > 0) conv[f.ConvId] = key;
                else { string k; if (conv.TryGetValue(f.ConvId, out k) && k == key) conv.Remove(f.ConvId); }
            }
            if (fm.Docs == 0) folders.Remove(key);
            Dirty = true;
        }

        public string ConversationFolder(string convId)
        {
            string k;
            return !string.IsNullOrEmpty(convId) && conv.TryGetValue(convId, out k) ? k : null;
        }

        /// <summary>true: people first (the 2026-12 ranking). false: the original plain naive Bayes, kept for comparison tests.</summary>
        public static bool PeopleFirst = true;

        // People first: an address counts the same whether the email was from or to that person, and people
        // outweigh ordinary words. Words are averaged, so a big folder no longer wins just because it has seen more words.
        const double PersonWeight = 6, BodyCap = 12, SubjectCap = 6, AttachCap = 3, PriorWeight = 0.5;

        // ---- folder names: an email that mentions a folder's name (e.g. a student's full name) points to that folder
        public static double NameWeight = 10; // tested Dec 2026: 75% -> 79% right folder first
        static Dictionary<string, string[]> nameWords = new Dictionary<string, string[]>();

        /// <summary>Gives the ranking each folder's name. Words found in many folder names (years, "students") are ignored.</summary>
        public static void SetFolderNames(IEnumerable<KeyValuePair<string, string>> keyAndName)
        {
            var words = new Dictionary<string, string[]>();
            var df = new Dictionary<string, int>();
            foreach (var kv in keyAndName)
            {
                var w = NameTokens(kv.Value).Distinct().ToArray();
                words[kv.Key] = w;
                foreach (var x in w) { int c; df.TryGetValue(x, out c); df[x] = c + 1; }
            }
            var res = new Dictionary<string, string[]>();
            foreach (var kv in words)
            {
                var w = kv.Value.Where(x => df[x] <= 3).ToArray();
                if (w.Length > 0) res[kv.Key] = w;
            }
            nameWords = res;
        }

        static IEnumerable<string> NameTokens(string s)
        {
            foreach (Match m in Regex.Matches(Plain(s ?? ""), @"[a-z0-9]+"))
                if (m.Value.Length >= 3 && !m.Value.All(char.IsDigit)) yield return m.Value;
        }

        /// <summary>Lower case without accents, so "Angélica" and "Angelica" are the same.</summary>
        static string Plain(string s)
        {
            var d = s.ToLowerInvariant().Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(d.Length);
            foreach (char c in d) if (System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != System.Globalization.UnicodeCategory.NonSpacingMark) sb.Append(c);
            return sb.ToString();
        }

        /// <summary>0..1: how fully the email names the folder, the subject counting more than the body.</summary>
        static double NameMatch(string key, HashSet<string> subj, HashSet<string> body)
        {
            string[] w;
            if (!nameWords.TryGetValue(key, out w)) return 0;
            int inSubj = 0, inBody = 0;
            foreach (var x in w) { if (subj.Contains(x)) inSubj++; else if (body.Contains(x)) inBody++; }
            if (inSubj + inBody < w.Length) return 0; // every telling word of the name must be there
            return inSubj == w.Length ? 1 : 0.5;
        }

        public List<Ranked> Rank(Feats f, ICollection<string> candidates, int top)
        {
            return PeopleFirst ? RankPeople(f, candidates, top) : RankPlain(f, candidates, top);
        }

        static string Kind(string t) { int i = t.IndexOf(':'); return i < 0 ? "" : t.Substring(0, i); }

        List<Ranked> RankPeople(Feats f, ICollection<string> candidates, int top)
        {
            var res = new List<Ranked>();
            if (f == null || totalDocs == 0) return res;
            double V = global.Count + 1;

            // The people in this email (sender and recipients), each once, from or to.
            var people = new HashSet<string>();
            foreach (var t in f.Tokens.Keys)
            {
                string k = Kind(t);
                if (k == "f" || k == "r") people.Add(t.Substring(k.Length + 1));
            }
            people.RemoveWhere(a => !global.ContainsKey("f:" + a) && !global.ContainsKey("r:" + a));
            // How telling each person is: someone found in few folders (a student) counts far more than
            // a colleague copied on mail in many folders.
            var telling = new Dictionary<string, double>();
            double tellSum = 0;
            foreach (var a in people)
            {
                int df = 0;
                foreach (var fmx in folders.Values) if (fmx.Counts.ContainsKey("f:" + a) || fmx.Counts.ContainsKey("r:" + a)) df++;
                double w = Math.Log((folders.Count + 1.0) / (df + 1.0));
                telling[a] = w; tellSum += w;
            }

            // The other clues, in groups. Each group's total weight is capped, so 150 body words cannot drown one person.
            double bodyW = 0, subjW = 0, attW = 0, domW = 0;
            foreach (var kv in f.Tokens)
            {
                if (!global.ContainsKey(kv.Key)) continue;
                switch (Kind(kv.Key))
                {
                    case "b": bodyW += kv.Value; break;
                    case "s": subjW += kv.Value; break;
                    case "a": case "an": attW += kv.Value; break;
                    case "d": case "rd": domW += kv.Value; break;
                }
            }
            var subjWords = new HashSet<string>(); var bodyWords = new HashSet<string>();
            if (NameWeight > 0)
                foreach (var t in f.Tokens.Keys)
                {
                    string k = Kind(t);
                    if (k == "s") foreach (var x in NameTokens(t.Substring(2))) subjWords.Add(x);
                    else if (k == "b" || k == "an") foreach (var x in NameTokens(t.Substring(k.Length + 1))) bodyWords.Add(x);
                }
            double bodyScale = bodyW > BodyCap ? BodyCap / bodyW : 1;
            double subjScale = subjW > SubjectCap ? SubjectCap / subjW : 1;
            double attScale = attW > AttachCap ? AttachCap / attW : 1;
            double domScale = domW > 2 ? 2 / domW : 1;

            var scores = new List<KeyValuePair<string, double>>();
            foreach (var key in candidates)
            {
                FolderModel fm;
                if (!folders.TryGetValue(key, out fm) || fm.Docs == 0) continue;
                double denom = Math.Log(fm.Total + V);
                double lp = PriorWeight * Math.Log(fm.Docs + 1.0);
                foreach (var kv in f.Tokens)
                {
                    string k = Kind(kv.Key);
                    if (k == "f" || k == "r" || !global.ContainsKey(kv.Key)) continue;
                    double scale = k == "b" ? bodyScale : k == "s" ? subjScale : (k == "a" || k == "an") ? attScale : (k == "d" || k == "rd") ? domScale : 1;
                    int c; fm.Counts.TryGetValue(kv.Key, out c);
                    lp += scale * kv.Value * (Math.Log(c + 1.0) - denom);
                }
                if (tellSum > 0)
                {
                    double ps = 0;
                    foreach (var a in people)
                    {
                        int cf, cr; fm.Counts.TryGetValue("f:" + a, out cf); fm.Counts.TryGetValue("r:" + a, out cr);
                        ps += telling[a] * (Math.Log(cf + cr + 1.0) - denom);
                    }
                    lp += PersonWeight * ps / tellSum; // weighted average: copying many people does not multiply their pull
                }
                if (NameWeight > 0) lp += NameWeight * NameMatch(key, subjWords, bodyWords);
                scores.Add(new KeyValuePair<string, double>(key, lp));
            }
            if (scores.Count == 0) return res;
            double max = scores.Max(s => s.Value);
            double sum = scores.Sum(s => Math.Exp(s.Value - max));
            foreach (var s in scores.OrderByDescending(s => s.Value).Take(top))
            {
                string why = Explain(s.Key, f, V);
                if (NameWeight > 0 && NameMatch(s.Key, subjWords, bodyWords) > 0) why = why.Length > 0 ? "names the folder, " + why : "names the folder";
                res.Add(new Ranked { Key = s.Key, Prob = Math.Exp(s.Value - max) / sum, Reason = why });
            }
            return res;
        }

        List<Ranked> RankPlain(Feats f, ICollection<string> candidates, int top)
        {
            var res = new List<Ranked>();
            if (f == null || totalDocs == 0) return res;
            double V = global.Count + 1;
            int nCand = 0;
            var scores = new List<KeyValuePair<string, double>>();
            foreach (var key in candidates)
            {
                FolderModel fm;
                if (!folders.TryGetValue(key, out fm) || fm.Docs == 0) continue;
                nCand++;
                double lp = Math.Log(fm.Docs + 1.0);
                double denom = Math.Log(fm.Total + V);
                foreach (var kv in f.Tokens)
                {
                    if (!global.ContainsKey(kv.Key)) continue;
                    int c; fm.Counts.TryGetValue(kv.Key, out c);
                    lp += kv.Value * (Math.Log(c + 1.0) - denom);
                }
                scores.Add(new KeyValuePair<string, double>(key, lp));
            }
            if (scores.Count == 0) return res;
            double max = scores.Max(s => s.Value);
            double sum = scores.Sum(s => Math.Exp(s.Value - max));
            foreach (var s in scores.OrderByDescending(s => s.Value).Take(top))
                res.Add(new Ranked { Key = s.Key, Prob = Math.Exp(s.Value - max) / sum, Reason = Explain(s.Key, f, V) });
            return res;
        }

        string Explain(string key, Feats f, double V)
        {
            var fm = folders[key];
            var best = f.Tokens
                .Where(kv => Both(fm.Counts, kv.Key) > 0)
                .Select(kv =>
                {
                    int c = Both(fm.Counts, kv.Key), g = Both(global, kv.Key);
                    double lift = Math.Log((c + 1.0) / (fm.Total + V)) - Math.Log((g + 1.0) / (globalTotal + V));
                    return new { kv.Key, Score = kv.Value * lift };
                })
                .Where(x => x.Score > 0)
                .OrderByDescending(x => x.Score)
                .Select(x => x.Key);
            var parts = new List<string>();
            bool haveSender = false;
            foreach (var t in best)
            {
                if (parts.Count >= 2) break;
                string p = Pretty(t);
                if (p == null) continue;
                if (t.StartsWith("d:") && haveSender) continue;
                if (t.StartsWith("f:")) haveSender = true;
                parts.Add(p);
            }
            return string.Join(", ", parts);
        }

        // A person's count, whether the emails were from or to them (other clues: their own count).
        static int Both(Dictionary<string, int> d, string t)
        {
            int a, b;
            if (!PeopleFirst || !(t.StartsWith("f:") || t.StartsWith("r:"))) { d.TryGetValue(t, out a); return a; }
            string addr = t.Substring(2);
            d.TryGetValue("f:" + addr, out a); d.TryGetValue("r:" + addr, out b);
            return a + b;
        }

        static string Pretty(string t)
        {
            int i = t.IndexOf(':');
            string kind = t.Substring(0, i), v = t.Substring(i + 1);
            switch (kind)
            {
                case "f": return "from " + v;
                case "d": return "@" + v;
                case "r": return "to " + v;
                case "rd": return "to @" + v;
                case "s": return "“" + v + "”";
                case "b": return "“" + v + "”";
                case "a": return "." + v + " file";
                case "an": return "file “" + v + "”";
            }
            return null;
        }

        public void Forget(string key)
        {
            FolderModel fm;
            if (!folders.TryGetValue(key, out fm)) return;
            foreach (var kv in fm.Counts)
            {
                int g; global.TryGetValue(kv.Key, out g); g -= kv.Value;
                if (g <= 0) global.Remove(kv.Key); else global[kv.Key] = g;
                globalTotal -= kv.Value;
            }
            totalDocs -= fm.Docs;
            folders.Remove(key);
            foreach (var c in conv.Where(x => x.Value == key).Select(x => x.Key).ToList()) conv.Remove(c);
            Dirty = true;
        }

        public void Clear()
        {
            folders.Clear(); global.Clear(); conv.Clear(); globalTotal = 0; totalDocs = 0; LearnedFromHistory = false; Dirty = true;
        }

        // ---- persistence: simple tab-separated text, fast and diff-able ----
        public void Save(string path)
        {
            try
            {
                string tmp = path + ".tmp";
                using (var w = new StreamWriter(tmp, false, new UTF8Encoding(false)))
                {
                    w.WriteLine("OQF1");
                    w.WriteLine("H\t" + (LearnedFromHistory ? "1" : "0"));
                    foreach (var kv in folders)
                    {
                        w.WriteLine("F\t" + kv.Key + "\t" + kv.Value.Docs);
                        foreach (var t in kv.Value.Counts) w.WriteLine("T\t" + t.Key + "\t" + t.Value);
                    }
                    if (conv.Count > 60000)
                        foreach (var k in conv.Keys.Take(conv.Count - 60000).ToList()) conv.Remove(k);
                    foreach (var kv in conv) w.WriteLine("C\t" + kv.Key + "\t" + kv.Value);
                }
                if (File.Exists(path)) File.Replace(tmp, path, null); else File.Move(tmp, path);
                Dirty = false;
            }
            catch (Exception ex) { Log.Error("model save", ex); }
        }

        public static Classifier Load(string path)
        {
            var c = new Classifier();
            if (!File.Exists(path)) return c;
            try
            {
                FolderModel cur = null;
                foreach (var line in File.ReadLines(path))
                {
                    var p = line.Split('\t');
                    if (p.Length < 2) continue;
                    switch (p[0])
                    {
                        case "H": c.LearnedFromHistory = p[1] == "1"; break;
                        case "F":
                            cur = new FolderModel { Docs = int.Parse(p[2]) };
                            c.folders[p[1]] = cur; c.totalDocs += cur.Docs; break;
                        case "T":
                            if (cur == null || p.Length < 3) break;
                            int n = int.Parse(p[2]);
                            cur.Counts[p[1]] = n; cur.Total += n;
                            int g; c.global.TryGetValue(p[1], out g); c.global[p[1]] = g + n; c.globalTotal += n;
                            break;
                        case "C": if (p.Length >= 3) c.conv[p[1]] = p[2]; break;
                    }
                }
            }
            catch (Exception ex) { Log.Error("model load", ex); c = new Classifier(); }
            return c;
        }
    }
}
