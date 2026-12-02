using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace OutlookQuickFile
{
    public class SettingsForm : Form
    {
        readonly Settings cfg;
        readonly TextBox move = KeyBox(), go = KeyBox(), undo = KeyBox();
        readonly ComboBox after = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = Ui.S(340) };
        readonly CheckBox newMail = new CheckBox { Text = "Also ask for new emails (not only replies/forwards)", AutoSize = true };
        readonly CheckBox closeRead = new CheckBox { Text = "Close an open email window after moving it", AutoSize = true };
        readonly CheckBox markRead = new CheckBox { Text = "Mark emails as read when moving them", AutoSize = true };
        readonly CheckBox updates = new CheckBox { Text = "Check for a new version when Outlook starts", AutoSize = true };
        readonly CheckBox banner = new CheckBox { Text = "Show a banner after moving (with Undo link)", AutoSize = true };
        readonly NumericUpDown recent = new NumericUpDown { Minimum = 0, Maximum = 30, Width = Ui.S(70) };
        readonly Timer statusTimer = new Timer { Interval = 1000 };
        public bool RelearnRequested, RefreshRequested;

        static readonly string[] AfterValues = { "prompt", "auto", "off" };

        public SettingsForm(Settings cfg, Func<string> status)
        {
            this.cfg = cfg;
            Text = "Quick File settings";
            FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            Font = new Font("Segoe UI", 9.5f);
            AutoScaleMode = AutoScaleMode.None; // sizes are scaled by hand with Ui.S
            AutoSize = true; AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(Ui.S(14));

            var t = new TableLayoutPanel { ColumnCount = 2, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Fill };
            t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            Action<string, Control> row = (label, c) =>
            {
                t.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left, Margin = new Padding(0, Ui.S(6), Ui.S(14), Ui.S(6)) });
                c.Anchor = AnchorStyles.Left;
                c.Margin = new Padding(0, Ui.S(4), 0, Ui.S(4));
                t.Controls.Add(c);
            };
            move.Text = cfg.MoveKey; go.Text = cfg.GoKey; undo.Text = cfg.UndoKey;
            row("Move to folder", move);
            row("Go to folder", go);
            row("Undo last move", undo);
            after.Items.AddRange(new object[] { "Ask which folder", "File automatically when the thread's folder is known", "Do nothing" });
            after.SelectedIndex = Math.Max(0, Array.IndexOf(AfterValues, cfg.AfterSend));
            row("After sending a reply", after);
            newMail.Margin = closeRead.Margin = new Padding(0, Ui.S(4), 0, Ui.S(4));
            t.Controls.Add(new Label { AutoSize = true }); t.Controls.Add(newMail); newMail.Checked = cfg.PromptForNewMail;
            t.Controls.Add(new Label { AutoSize = true }); t.Controls.Add(closeRead); closeRead.Checked = cfg.CloseReadWindowAfterMove;
            markRead.Margin = closeRead.Margin; t.Controls.Add(new Label { AutoSize = true }); t.Controls.Add(markRead); markRead.Checked = cfg.MarkReadOnMove;
            banner.Margin = closeRead.Margin; t.Controls.Add(new Label { AutoSize = true }); t.Controls.Add(banner); banner.Checked = cfg.ShowMoveBanner;
            updates.Margin = closeRead.Margin; t.Controls.Add(new Label { AutoSize = true }); t.Controls.Add(updates); updates.Checked = cfg.CheckUpdates;
            recent.Value = Math.Max(0, Math.Min(30, cfg.RecentCount));
            row("Recent folders shown", recent);

            var info = new Label { Text = status(), AutoSize = true, ForeColor = SystemColors.GrayText, MaximumSize = new Size(Ui.S(560), 0), Margin = new Padding(0, Ui.S(12), 0, Ui.S(8)) };
            t.Controls.Add(info); t.SetColumnSpan(info, 2);
            // Keep the learning progress line live while the window is open.
            statusTimer.Tick += (s, e) => { try { string n = status(); if (n != info.Text) info.Text = n; } catch { } };
            statusTimer.Start();

            var tools = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, Margin = new Padding(0, Ui.S(4), 0, Ui.S(4)) };
            tools.Controls.Add(Btn("Refresh folder list", () => { RefreshRequested = true; MessageBox.Show(this, "Folder list will refresh when you close this window.", Text); }));
            tools.Controls.Add(Btn("Relearn from existing mail", () =>
            {
                if (MessageBox.Show(this, "Forget what was learned and re-scan your filed mail in the background?", Text, MessageBoxButtons.OKCancel) == DialogResult.OK)
                    RelearnRequested = true;
            }));
            tools.Controls.Add(Btn("Open data folder", () => Process.Start("explorer.exe", Paths.Dir)));
            t.Controls.Add(tools); t.SetColumnSpan(tools, 2);

            var ok = Btn("OK", null); ok.DialogResult = DialogResult.OK;
            var cancel = Btn("Cancel", null); cancel.DialogResult = DialogResult.Cancel;
            ok.MinimumSize = cancel.MinimumSize = new Size(Ui.S(90), 0);
            ok.Click += (s, e) => Commit();
            var bar = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, Anchor = AnchorStyles.Right, Margin = new Padding(0, Ui.S(10), 0, 0) };
            bar.Controls.Add(cancel); bar.Controls.Add(ok);
            t.Controls.Add(bar); t.SetColumnSpan(bar, 2);
            AcceptButton = ok; CancelButton = cancel;
            Controls.Add(t);
        }

        protected override void OnFormClosed(FormClosedEventArgs e) { statusTimer.Stop(); statusTimer.Dispose(); base.OnFormClosed(e); }

        static Button Btn(string text, Action a)
        {
            var b = new Button { Text = text, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(Ui.S(8), Ui.S(3), Ui.S(8), Ui.S(3)), Margin = new Padding(0, 0, Ui.S(8), 0) };
            if (a != null) b.Click += (s, e) => a();
            return b;
        }

        static TextBox KeyBox()
        {
            var tb = new TextBox { Width = Ui.S(170), ReadOnly = true, BackColor = SystemColors.Window, BorderStyle = BorderStyle.FixedSingle };
            tb.KeyDown += (s, e) =>
            {
                e.SuppressKeyPress = true;
                if (e.KeyCode == Keys.Back || e.KeyCode == Keys.Delete) { tb.Text = ""; return; }
                if (e.KeyCode == Keys.ControlKey || e.KeyCode == Keys.ShiftKey || e.KeyCode == Keys.Menu) return;
                if (e.KeyCode == Keys.LWin || e.KeyCode == Keys.RWin) return; // Windows-key combos belong to Windows (e.g. Win+Shift+S)
                if (e.Modifiers == Keys.None) return; // require a modifier
                tb.Text = KeyboardHook.Format(e.KeyData);
            };
            return tb;
        }

        void Commit()
        {
            cfg.MoveKey = move.Text; cfg.GoKey = go.Text; cfg.UndoKey = undo.Text;
            cfg.AfterSend = AfterValues[Math.Max(0, after.SelectedIndex)];
            cfg.PromptForNewMail = newMail.Checked;
            cfg.CloseReadWindowAfterMove = closeRead.Checked;
            cfg.ShowMoveBanner = banner.Checked;
            cfg.MarkReadOnMove = markRead.Checked;
            cfg.CheckUpdates = updates.Checked;
            cfg.RecentCount = (int)recent.Value;
            cfg.Save();
        }
    }
}
