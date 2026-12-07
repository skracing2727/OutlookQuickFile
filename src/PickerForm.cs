using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace OutlookQuickFile
{
    public enum PickMode { Move, GoTo, AfterSend }

    public class Suggestion
    {
        public FolderEntry E;
        public string Tag;
        public double Score;
    }

    public class PickResult
    {
        public FolderEntry Folder;
        public bool GoAfter;
        public bool MoveOriginal;
        public bool MoveSent;
        /// <summary>After-send only: leave the sent copy in Sent Items / send it and put the copy in Deleted Items.</summary>
        public bool KeepInSent, DeleteSent;
    }

    /// <summary>The search popup: suggestions before typing, fuzzy search over all folders while typing.</summary>
    public class PickerForm : Form
    {
        class Row { public FolderEntry E; public string Tag; }

        readonly PickMode mode;
        readonly List<Suggestion> sugg;
        readonly FolderCache fc;
        readonly State st;
        readonly Settings cfg;
        readonly TextBox txt = new TextBox();
        readonly ListBox list = new ListBox();
        readonly Label title = new Label();
        readonly Label hint = new Label();
        readonly CheckBox chkOrig = new CheckBox();
        readonly CheckBox chkSent = new CheckBox();
        readonly List<Row> rows = new List<Row>();
        Font bold, small;
        public PickResult Result;
        /// <summary>Set by the caller for Move mode: move right now to this folder; true if something moved.</summary>
        public Func<FolderEntry, bool> MoveNow;
        public Func<bool> UndoNow;
        readonly FlowLayoutPanel statusBar = new FlowLayoutPanel();
        readonly Label statusLbl = new Label();
        readonly Button moveBtn = new Button(), undoBtn = new Button();
        bool movedHere;

        public PickerForm(PickMode mode, string heading, List<Suggestion> sugg, FolderCache fc, State st, Settings cfg, bool hasOriginal, string status)
        {
            this.mode = mode; this.sugg = sugg ?? new List<Suggestion>(); this.fc = fc; this.st = st; this.cfg = cfg;

            Text = "Quick File";
            FormBorderStyle = FormBorderStyle.FixedToolWindow;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            KeyPreview = true;
            AutoScaleMode = AutoScaleMode.None; // sizes are scaled by hand with Ui.S
            Font = new Font("Segoe UI", 9.5f);
            bold = new Font(Font, FontStyle.Bold);
            small = new Font("Segoe UI", 8.25f);
            ClientSize = new Size(Ui.S(640), Ui.S(480));
            Padding = new Padding(Ui.S(10));
            BackColor = SystemColors.Window;

            list.Dock = DockStyle.Fill;
            list.DrawMode = DrawMode.OwnerDrawFixed;
            list.ItemHeight = (int)(Font.Height * 2.6);
            list.IntegralHeight = false;
            list.BorderStyle = BorderStyle.None;
            list.DrawItem += DrawRow;
            list.DoubleClick += (s, e) => Accept(false); // mouse works like Enter: move and close
            list.MouseDown += ListMouseDown;
            Controls.Add(list);

            // Action bar (Move mode): a clear Move button, an Undo button that is greyed until something was moved, and the result text.
            statusBar.Dock = DockStyle.Bottom; statusBar.Height = Ui.S(46); statusBar.Visible = false;
            statusBar.Padding = new Padding(0, Ui.S(8), 0, Ui.S(4));
            statusBar.WrapContents = false;
            moveBtn.Text = "Move"; moveBtn.Font = bold; moveBtn.FlatStyle = FlatStyle.Flat; moveBtn.FlatAppearance.BorderSize = 0;
            moveBtn.Size = new Size(Ui.S(120), Ui.S(32)); moveBtn.Margin = new Padding(0, 0, Ui.S(8), 0); moveBtn.TabStop = false;
            moveBtn.Click += (s, e) => Accept(false);
            undoBtn.Text = "Undo"; undoBtn.FlatStyle = FlatStyle.Flat;
            undoBtn.Size = new Size(Ui.S(100), Ui.S(32)); undoBtn.Margin = new Padding(0, 0, Ui.S(14), 0); undoBtn.TabStop = false;
            undoBtn.Click += (s, e) => UndoInPlace(); undoBtn.Visible = false; // the window closes after a move; undo is on the notice and the Undo key
            statusLbl.AutoSize = true; statusLbl.Font = bold;
            statusLbl.MaximumSize = new Size(Ui.S(380), Ui.S(22)); statusLbl.AutoEllipsis = true;
            statusLbl.Margin = new Padding(0, Ui.S(7), 0, 0);
            var newBtn = new Button { Text = "New folder inside…", FlatStyle = FlatStyle.Flat, Size = new Size(Ui.S(170), Ui.S(32)), Margin = new Padding(0, 0, Ui.S(14), 0), TabStop = false, BackColor = SystemColors.Control, UseMnemonic = false };
            newBtn.Click += (s, e) => NewFolder();
            statusLbl.MaximumSize = new Size(Ui.S(300), Ui.S(22));
            statusBar.Controls.Add(moveBtn); statusBar.Controls.Add(undoBtn); statusBar.Controls.Add(newBtn); statusBar.Controls.Add(statusLbl);
            SetButtons();
            Controls.Add(statusBar);

            // Action bar (after sending): file in the picked folder, leave it in Sent Items, or send and delete the copy.
            if (mode == PickMode.AfterSend)
            {
                var sendBar = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = Ui.S(46), WrapContents = false, Padding = new Padding(0, Ui.S(8), 0, Ui.S(4)) };
                Func<string, int, bool, Action, Button> mk = (text, w, main, act) =>
                {
                    var b = new Button { Text = text, FlatStyle = FlatStyle.Flat, Size = new Size(Ui.S(w), Ui.S(32)), Margin = new Padding(0, 0, Ui.S(8), 0), TabStop = false, UseMnemonic = false };
                    if (main) { b.Font = bold; b.FlatAppearance.BorderSize = 0; b.BackColor = SystemColors.Highlight; b.ForeColor = SystemColors.HighlightText; }
                    else b.BackColor = SystemColors.Control;
                    b.Click += (s, e) => act();
                    return b;
                };
                sendBar.Controls.Add(mk("File in this folder", 150, true, () => Accept(false)));
                sendBar.Controls.Add(mk("Keep in Sent Items", 146, false, () => { Result = new PickResult { KeepInSent = true }; Close(); }));
                sendBar.Controls.Add(mk("Send and delete", 130, false, () => { Result = new PickResult { DeleteSent = true }; Close(); }));
                sendBar.Controls.Add(mk("New folder inside…", 150, false, () => NewFolder()));
                Controls.Add(sendBar);
            }

            var bottom = new Panel { Dock = DockStyle.Bottom, Height = Ui.S(mode == PickMode.AfterSend ? 58 : 26) };
            hint.Dock = DockStyle.Bottom; hint.Height = Ui.S(22); hint.AutoEllipsis = true; hint.UseMnemonic = false; hint.ForeColor = SystemColors.GrayText; hint.Font = small;
            hint.TextAlign = ContentAlignment.MiddleLeft;
            string keys = mode == PickMode.Move ? "Enter move · Ctrl+Enter move & open · Ctrl+N new folder" :
                          mode == PickMode.GoTo ? "Enter open folder · Ctrl+N new folder" : "Enter file in the selected folder · Ctrl+N new folder · Esc keep in Sent Items";
            hint.Text = keys + (mode == PickMode.AfterSend ? "" : " · Esc cancel") + " · right-click pin/hide" + (string.IsNullOrEmpty(status) ? "" : "   |   " + status);
            bottom.Controls.Add(hint);
            if (mode == PickMode.AfterSend)
            {
                chkOrig.Text = "Move the &original email"; chkOrig.AutoSize = true; chkOrig.Location = new Point(0, Ui.S(4));
                chkOrig.Checked = hasOriginal; chkOrig.Enabled = hasOriginal;
                chkSent.Text = "File the &sent copy"; chkSent.AutoSize = true; chkSent.Location = new Point(Ui.S(240), Ui.S(4)); chkSent.Checked = true;
                bottom.Controls.Add(chkOrig); bottom.Controls.Add(chkSent);
            }
            Controls.Add(bottom);

            // Search box: accent-coloured frame, inner padding and grey hint text, so it clearly reads as a place to type.
            Controls.Add(new Panel { Dock = DockStyle.Top, Height = Ui.S(8) }); // gap between box and list
            txt.Font = new Font("Segoe UI", 12f);
            txt.BorderStyle = BorderStyle.None;
            txt.Dock = DockStyle.Fill;
            txt.TextChanged += (s, e) => Refill();
            txt.HandleCreated += (s, e) => Native.SendMessage(txt.Handle, 0x1501, (IntPtr)1,
                mode == PickMode.GoTo ? "Type a folder name to search…" : "Type a folder name to search, or pick below…");
            var inner = new Panel { Dock = DockStyle.Fill, BackColor = SystemColors.Window, Padding = new Padding(Ui.S(8), Ui.S(6), Ui.S(8), Ui.S(6)) };
            inner.Controls.Add(txt);
            inner.Click += (s, e) => txt.Focus();
            var frame = new Panel { Dock = DockStyle.Top, BackColor = SystemColors.Highlight, Padding = new Padding(Ui.S(2)), Height = txt.PreferredHeight + Ui.S(16) };
            frame.Controls.Add(inner);
            Controls.Add(frame);

            title.Dock = DockStyle.Top; title.Height = Ui.S(28); title.Text = heading; title.Font = bold;
            title.TextAlign = ContentAlignment.MiddleLeft;
            // Top right: says when the folder list is being updated; otherwise a link to update it now (for a folder that is missing).
            refreshLink.Dock = DockStyle.Right; refreshLink.AutoSize = false; refreshLink.Width = Ui.S(170); refreshLink.Font = small;
            refreshLink.TextAlign = ContentAlignment.MiddleRight; refreshLink.TabStop = false;
            refreshLink.LinkClicked += (s, e) => { try { fc.BeginBuild(cfg, null); } catch (Exception ex) { Log.Error("refresh folders", ex); } txt.Focus(); };
            title.Controls.Add(refreshLink);
            if (Notice != null)
            {
                // A newer version exists: say so here every time, since the notice at start-up is easy to miss.
                var n = new LinkLabel { Text = Notice, Dock = DockStyle.Right, AutoSize = false, Width = Ui.S(250), Font = small, TextAlign = ContentAlignment.MiddleRight, TabStop = false };
                n.LinkClicked += (s, e) => { var a = NoticeAction; if (a != null) a(); };
                title.Controls.Add(n);
            }
            Action changed = () => { if (!IsDisposed) { ShowRefreshState(); if (!fc.Building) Refill(); } };
            fc.Changed += changed;
            FormClosed += (s, e) => fc.Changed -= changed;
            ShowRefreshState();
            Controls.Add(title);

            KeyDown += OnKey;
            if (mode != PickMode.AfterSend) Deactivate += (s, e) => { if (Result == null && !prompting) Close(); };
            Shown += (s, e) => { statusBar.Visible = mode == PickMode.Move && MoveNow != null; txt.Focus(); };
            Refill();
        }

        public void PlaceOver(IntPtr owner)
        {
            Native.RECT r;
            Rectangle area;
            if (owner != IntPtr.Zero && Native.GetWindowRect(owner, out r))
                area = Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
            else area = Screen.PrimaryScreen.WorkingArea;
            Left = area.Left + Math.Max(0, (area.Width - Width) / 2);
            Top = area.Top + Math.Max(0, (area.Height - Height) / 3);
            var wa = Screen.FromRectangle(area).WorkingArea;
            Left = Math.Max(wa.Left, Math.Min(Left, wa.Right - Width));
            Top = Math.Max(wa.Top, Math.Min(Top, wa.Bottom - Height));
        }

        readonly LinkLabel refreshLink = new LinkLabel();
        /// <summary>Shown as a link at the top of every popup when set (a newer version is available).</summary>
        public static string Notice;
        public static Action NoticeAction;

        void ShowRefreshState()
        {
            bool busy = fc.Building;
            refreshLink.Text = busy ? "Updating folder list…" : "Refresh folder list";
            refreshLink.LinkArea = busy ? new LinkArea(0, 0) : new LinkArea(0, refreshLink.Text.Length);
            refreshLink.ForeColor = SystemColors.GrayText;
        }

        void Refill()
        {
            string keep = list.SelectedIndex >= 0 && list.SelectedIndex < list.Items.Count ? ((Row)list.Items[list.SelectedIndex]).E.Key : null;
            RefillCore();
            // Keep the highlighted folder when the list is rebuilt behind the user's back (folder list updated).
            if (keep != null && sameQuery == txt.Text)
                for (int i = 0; i < list.Items.Count; i++)
                    if (((Row)list.Items[i]).E.Key == keep) { list.SelectedIndex = i; break; }
            sameQuery = txt.Text;
        }
        string sameQuery;

        void RefillCore()
        {
            string q = txt.Text.Trim().ToLowerInvariant();
            rows.Clear();
            var suggestedTags = new Dictionary<string, string>();
            foreach (var s in sugg) if (!suggestedTags.ContainsKey(s.E.Key)) suggestedTags[s.E.Key] = s.Tag;
            var seen = new HashSet<string>();

            if (q.Length == 0)
            {
                if (created != null && seen.Add(created.Key)) rows.Add(new Row { E = created, Tag = "new folder" });
                foreach (var s in sugg) if (seen.Add(s.E.Key)) rows.Add(new Row { E = s.E, Tag = s.Tag });
                foreach (var k in st.Pinned) { var e = fc.Get(k); if (e != null && seen.Add(k)) rows.Add(new Row { E = e, Tag = "pinned" }); }
                int n = 0;
                foreach (var k in st.Recent)
                {
                    if (n >= cfg.RecentCount) break;
                    var e = fc.Get(k);
                    if (e == null) continue;
                    n++;
                    if (seen.Add(k)) rows.Add(new Row { E = e, Tag = "recent" });
                }
                if (rows.Count == 0)
                    foreach (var e in fc.All) rows.Add(new Row { E = e, Tag = "" });
            }
            else
            {
                var terms = q.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                var recent = new HashSet<string>(st.Recent.Take(cfg.RecentCount * 2));
                var pinned = new HashSet<string>(st.Pinned);
                var scored = new List<KeyValuePair<double, Row>>();
                foreach (var e in fc.All)
                {
                    double s = Match(e, terms);
                    if (s <= 0) continue;
                    string tag = "";
                    if (suggestedTags.ContainsKey(e.Key)) { s += 40; tag = suggestedTags[e.Key]; }
                    if (pinned.Contains(e.Key)) { s += 25; if (tag == "") tag = "pinned"; }
                    if (recent.Contains(e.Key)) { s += 15; if (tag == "") tag = "recent"; }
                    scored.Add(new KeyValuePair<double, Row>(s, new Row { E = e, Tag = tag }));
                }
                foreach (var kv in scored.OrderByDescending(x => x.Key).Take(80)) rows.Add(kv.Value);
            }

            list.BeginUpdate();
            list.Items.Clear();
            foreach (var r in rows) list.Items.Add(r);
            list.EndUpdate();
            if (list.Items.Count > 0) list.SelectedIndex = 0;
        }

        static double Match(FolderEntry e, string[] terms)
        {
            double s = 0;
            foreach (var t in terms)
            {
                int i = e.NameLower.IndexOf(t, StringComparison.Ordinal);
                if (i >= 0)
                {
                    s += 100 + (i == 0 ? 60 : WordStart(e.NameLower, i) ? 40 : 0) + (t.Length == e.NameLower.Length ? 60 : 0);
                    continue;
                }
                i = e.PathLower.IndexOf(t, StringComparison.Ordinal);
                if (i >= 0) { s += 50 + (WordStart(e.PathLower, i) ? 20 : 0); continue; }
                if (Subseq(e.NameLower, t)) { s += 25; continue; }
                if (Subseq(e.PathLower, t)) { s += 8; continue; }
                return 0;
            }
            return s - e.PathLower.Length * 0.15 - e.Depth;
        }

        static bool WordStart(string s, int i) { return i == 0 || !char.IsLetterOrDigit(s[i - 1]); }

        static bool Subseq(string s, string t)
        {
            int j = 0;
            for (int i = 0; i < s.Length && j < t.Length; i++) if (s[i] == t[j]) j++;
            return j == t.Length;
        }

        void DrawRow(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= list.Items.Count) return;
            var r = (Row)list.Items[e.Index];
            bool sel = (e.State & DrawItemState.Selected) != 0;
            var bg = sel ? SystemColors.Highlight : SystemColors.Window;
            var fg = sel ? SystemColors.HighlightText : SystemColors.WindowText;
            var dim = sel ? SystemColors.HighlightText : SystemColors.GrayText;
            using (var b = new SolidBrush(bg)) e.Graphics.FillRectangle(b, e.Bounds);
            var b0 = e.Bounds;
            int pad = Ui.S(8);
            int tagW = 0;
            if (!string.IsNullOrEmpty(r.Tag))
            {
                var sz = TextRenderer.MeasureText(r.Tag, small);
                tagW = Math.Min(sz.Width, b0.Width / 2);
                TextRenderer.DrawText(e.Graphics, r.Tag, small, new Rectangle(b0.Right - tagW - pad, b0.Top + 4, tagW, sz.Height), dim,
                    TextFormatFlags.Right | TextFormatFlags.EndEllipsis);
            }
            TextRenderer.DrawText(e.Graphics, r.E.Name, bold, new Rectangle(b0.Left + pad, b0.Top + 3, b0.Width - tagW - pad * 3, bold.Height + 2), fg,
                TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
            TextRenderer.DrawText(e.Graphics, r.E.Path, small, new Rectangle(b0.Left + pad, b0.Top + bold.Height + 5, b0.Width - pad * 2, small.Height + 2), dim,
                TextFormatFlags.PathEllipsis | TextFormatFlags.NoPrefix);
        }

        void OnKey(object sender, KeyEventArgs e)
        {
            int n = list.Items.Count;
            switch (e.KeyCode)
            {
                case Keys.Escape: Result = null; Close(); break;
                case Keys.Enter: Accept(e.Control); break;
                case Keys.N: if (!e.Control) return; NewFolder(); break;
                case Keys.Down: if (n > 0) list.SelectedIndex = Math.Min(n - 1, list.SelectedIndex + 1); break;
                case Keys.Up: if (n > 0) list.SelectedIndex = Math.Max(0, list.SelectedIndex - 1); break;
                case Keys.PageDown: if (n > 0) list.SelectedIndex = Math.Min(n - 1, list.SelectedIndex + 8); break;
                case Keys.PageUp: if (n > 0) list.SelectedIndex = Math.Max(0, list.SelectedIndex - 8); break;
                default: return;
            }
            e.Handled = true; e.SuppressKeyPress = true;
        }

        // ---- new folder: highlight the parent, Ctrl+N, type the name. The new folder is then highlighted; Enter moves as usual.

        FolderEntry created;      // shown first in the list after it was made
        string pendingName;       // text that matched no folder: offered as the name once a parent is highlighted
        bool prompting;           // the name box is open: do not close the popup because it lost focus

        void Say(string text, bool good)
        {
            if (statusBar.Visible) ShowStatus(text, good);
            else { hint.Text = text; hint.ForeColor = good ? Color.FromArgb(16, 110, 16) : Color.FromArgb(170, 20, 20); txt.Focus(); }
        }

        void NewFolder()
        {
            if (list.SelectedIndex < 0)
            {
                // Nothing matches what was typed: keep it as the name and ask for the folder that will contain it.
                string typed = txt.Text.Trim();
                if (typed.Length == 0) { System.Media.SystemSounds.Beep.Play(); return; }
                pendingName = typed;
                txt.Text = "";
                Say("Highlight the folder that will contain \"" + typed + "\", then press Ctrl+N again.", true);
                return;
            }
            var parent = ((Row)list.Items[list.SelectedIndex]).E;
            string name;
            prompting = true;
            try { name = NameBox.Ask(this, parent, pendingName); }
            finally { prompting = false; }
            Activate(); txt.Focus();
            if (name == null) return;
            try
            {
                bool existed;
                var e = fc.CreateChild(parent, name, out existed);
                if (!existed) Log.Action("Folder created", "", e.Path);
                pendingName = null;
                created = e;
                sameQuery = null; // do not put the highlight back on the parent
                if (txt.Text.Length > 0) txt.Text = ""; else Refill();
                Say((existed ? "Already there: " : "Created: ") + e.Name + (mode == PickMode.GoTo ? ".  Press Enter to open it." : ".  Press Enter to move."), true);
            }
            catch (Exception ex)
            {
                Log.Error("create folder", ex);
                Say("Could not create the folder: " + ex.Message, false);
            }
        }

        /// <summary>The small box that asks for the new folder's name.</summary>
        class NameBox : Form
        {
            readonly TextBox box = new TextBox();
            string result;

            public static string Ask(Form owner, FolderEntry parent, string suggested)
            {
                using (var f = new NameBox(parent, suggested))
                {
                    f.Left = owner.Left + (owner.Width - f.Width) / 2;
                    f.Top = owner.Top + Ui.S(90);
                    f.ShowDialog(owner);
                    return f.result;
                }
            }

            NameBox(FolderEntry parent, string suggested)
            {
                Text = "New folder";
                FormBorderStyle = FormBorderStyle.FixedToolWindow; ShowInTaskbar = false; StartPosition = FormStartPosition.Manual;
                AutoScaleMode = AutoScaleMode.None;
                Font = new Font("Segoe UI", 9.5f);
                ClientSize = new Size(Ui.S(520), Ui.S(150));
                BackColor = SystemColors.Window;
                var head = new Label { Text = "New folder inside " + parent.Name, Font = new Font(Font, FontStyle.Bold), AutoSize = false, UseMnemonic = false, AutoEllipsis = true,
                    Location = new Point(Ui.S(12), Ui.S(10)), Size = new Size(Ui.S(496), Ui.S(22)) };
                var where = new Label { Text = parent.Path, Font = new Font("Segoe UI", 8.25f), ForeColor = SystemColors.GrayText, AutoSize = false, UseMnemonic = false, AutoEllipsis = true,
                    Location = new Point(Ui.S(12), Ui.S(32)), Size = new Size(Ui.S(496), Ui.S(18)) };
                box.Font = new Font("Segoe UI", 12f);
                box.Location = new Point(Ui.S(12), Ui.S(58)); box.Width = Ui.S(496);
                box.Text = suggested ?? "";
                var ok = new Button { Text = "Create", FlatStyle = FlatStyle.Flat, Size = new Size(Ui.S(110), Ui.S(32)), Location = new Point(Ui.S(12), Ui.S(104)),
                    BackColor = SystemColors.Highlight, ForeColor = SystemColors.HighlightText, Font = new Font(Font, FontStyle.Bold) };
                ok.FlatAppearance.BorderSize = 0;
                var cancel = new Button { Text = "Cancel", FlatStyle = FlatStyle.Flat, Size = new Size(Ui.S(100), Ui.S(32)), Location = new Point(Ui.S(130), Ui.S(104)), BackColor = SystemColors.Control };
                var tip = new Label { Text = "Enter create · Esc cancel", Font = new Font("Segoe UI", 8.25f), ForeColor = SystemColors.GrayText, AutoSize = true, Location = new Point(Ui.S(246), Ui.S(112)) };
                ok.Click += (s, e) => Done();
                cancel.Click += (s, e) => Close();
                Controls.Add(head); Controls.Add(where); Controls.Add(box); Controls.Add(ok); Controls.Add(cancel); Controls.Add(tip);
                AcceptButton = ok; CancelButton = cancel;
                Shown += (s, e) => { box.Focus(); box.SelectAll(); };
            }

            void Done()
            {
                string n = box.Text.Trim();
                if (n.Length == 0) { System.Media.SystemSounds.Beep.Play(); return; }
                result = n;
                Close();
            }
        }

        void MoveInPlace()
        {
            if (list.SelectedIndex < 0 || MoveNow == null) return;
            if (movedHere) { System.Media.SystemSounds.Beep.Play(); return; } // already moved; Undo first
            var r = (Row)list.Items[list.SelectedIndex];
            bool ok = false;
            try { ok = MoveNow(r.E); } catch (Exception ex) { Log.Error("move in place", ex); }
            if (ok) movedHere = true;
            ShowStatus(ok ? "Moved to " + r.E.Name : "Could not move the email.", ok);
        }

        void UndoInPlace()
        {
            if (!movedHere) return;
            bool ok = false;
            try { ok = UndoNow != null && UndoNow(); } catch (Exception ex) { Log.Error("undo in place", ex); }
            if (ok) movedHere = false;
            ShowStatus(ok ? "Move undone" : "Could not undo the move.", ok);
        }

        void ShowStatus(string text, bool good)
        {
            statusLbl.Text = text;
            statusLbl.ForeColor = good ? Color.FromArgb(16, 110, 16) : Color.FromArgb(170, 20, 20);
            SetButtons();
            txt.Focus();
        }

        /// <summary>Move is the coloured main button until the email has been moved; then Undo becomes available.</summary>
        void SetButtons()
        {
            moveBtn.Enabled = !movedHere;
            moveBtn.BackColor = movedHere ? SystemColors.Control : SystemColors.Highlight;
            moveBtn.ForeColor = movedHere ? SystemColors.GrayText : SystemColors.HighlightText;
            undoBtn.Enabled = movedHere;
            undoBtn.BackColor = movedHere ? SystemColors.Window : SystemColors.Control;
        }

        void Accept(bool ctrl)
        {
            if (movedHere) { Result = null; Close(); return; } // Enter after a double-click move just closes
            if (list.SelectedIndex < 0) return;
            var r = (Row)list.Items[list.SelectedIndex];
            Result = new PickResult
            {
                Folder = r.E,
                GoAfter = ctrl && mode == PickMode.Move,
                MoveOriginal = chkOrig.Checked && chkOrig.Enabled,
                MoveSent = chkSent.Checked
            };
            Close();
        }

        void ListMouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Right) return;
            int i = list.IndexFromPoint(e.Location);
            if (i < 0) return;
            list.SelectedIndex = i;
            var r = (Row)list.Items[i];
            var menu = new ContextMenuStrip();
            bool pinned = st.Pinned.Contains(r.E.Key), hidden = st.Hidden.Contains(r.E.Key);
            menu.Items.Add(pinned ? "Unpin" : "Pin to top", null, (s, a) =>
            {
                if (pinned) st.Pinned.Remove(r.E.Key); else st.Pinned.Add(r.E.Key);
                st.Save(); Refill();
            });
            menu.Items.Add(hidden ? "Allow in suggestions" : "Never suggest this folder", null, (s, a) =>
            {
                if (hidden) st.Hidden.Remove(r.E.Key); else st.Hidden.Add(r.E.Key);
                st.Save();
                if (!hidden) sugg.RemoveAll(x => x.E.Key == r.E.Key);
                Refill();
            });
            menu.Show(list, e.Location);
        }
    }

    /// <summary>Non-activating notice with Undo / Open folder links.</summary>
    public class Toast : Form
    {
        static Toast current;
        readonly Timer timer = new Timer();

        protected override bool ShowWithoutActivation { get { return true; } }
        protected override CreateParams CreateParams
        {
            get { var cp = base.CreateParams; cp.ExStyle |= 0x08000000 | 0x80; return cp; } // NOACTIVATE | TOOLWINDOW
        }

        Toast(string msg, Action undo, Action open, string openText = "Open folder", int ms = 6000)
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false; TopMost = true; StartPosition = FormStartPosition.Manual;
            BackColor = Color.FromArgb(45, 45, 48); ForeColor = Color.White;
            Font = new Font("Segoe UI", 9.5f);
            AutoScaleMode = AutoScaleMode.None;
            var flow = new FlowLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(Ui.S(12), Ui.S(9), Ui.S(12), Ui.S(9)), AutoSize = true, WrapContents = false };
            var lbl = new Label { Text = msg, AutoSize = true, MaximumSize = new Size(Ui.S(560), 0), Margin = new Padding(0, Ui.S(2), Ui.S(12), 0) };
            flow.Controls.Add(lbl);
            if (undo != null) flow.Controls.Add(MakeLink("Undo", () => { Close(); undo(); }));
            if (open != null) flow.Controls.Add(MakeLink(openText, () => { Close(); open(); }));
            if (ms <= 0) { flow.Controls.Add(MakeLink("Close", Close)); ms = int.MaxValue; } // stays until clicked
            Controls.Add(flow);
            AutoSize = true; AutoSizeMode = AutoSizeMode.GrowAndShrink;
            timer.Interval = ms;
            timer.Tick += (s, e) => Close();
            MouseEnter += (s, e) => timer.Stop();
        }

        LinkLabel MakeLink(string text, Action a)
        {
            var l = new LinkLabel { Text = text, AutoSize = true, LinkColor = Color.FromArgb(120, 190, 255), ActiveLinkColor = Color.White, Margin = new Padding(6, 2, 0, 0) };
            l.LinkClicked += (s, e) => a();
            return l;
        }

        public static void Show(IntPtr owner, string msg, Action undo, Action open) { Show(owner, msg, undo, open, "Open folder", 6000); }

        public static void Show(IntPtr owner, string msg, Action undo, Action open, string openText, int ms)
        {
            try
            {
                if (current != null && !current.IsDisposed) current.Close();
                var t = new Toast(msg, undo, open, openText, ms);
                current = t;
                t.Show();
                Native.RECT r;
                Rectangle area = owner != IntPtr.Zero && Native.GetWindowRect(owner, out r)
                    ? Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom) : Screen.PrimaryScreen.WorkingArea;
                // A minimised window reports a place far off screen; the notice would then be invisible.
                bool onScreen = false;
                foreach (Screen sc in Screen.AllScreens) if (sc.WorkingArea.IntersectsWith(area)) { onScreen = true; area.Intersect(sc.WorkingArea); break; }
                if (!onScreen || area.Width < 200 || area.Height < 100) area = Screen.PrimaryScreen.WorkingArea;
                t.Left = area.Left + (area.Width - t.Width) / 2;
                t.Top = area.Bottom - t.Height - Ui.S(60);
                t.timer.Start();
            }
            catch (Exception ex) { Log.Error("toast", ex); }
        }

        protected override void OnFormClosed(FormClosedEventArgs e) { timer.Stop(); base.OnFormClosed(e); }
    }
}
