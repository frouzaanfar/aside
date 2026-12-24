// Aside: private notes while you share your screen. Windows 10 (version 2004) and 11.
// One file, no libraries, no network access. Built on your own PC by "Build Aside.cmd".
// The key part is one Windows setting, SetWindowDisplayAffinity(window, 0x11): Windows keeps
// drawing the window on your monitor but leaves it out of every screen capture.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Aside")]
[assembly: AssemblyVersion("1.0.0.0")]

// ---------- Notes: plain text rules, no windows involved ----------
public static class Notes
{
    public const int GapMinutes = 90;   // after this long without a note, the next one starts a new file
    static readonly UTF8Encoding Utf8 = new UTF8Encoding(false);

    public static string Read(string path) { return File.ReadAllText(path, Utf8); }
    public static void Write(string path, string text)
    {
        // Write beside the file, then swap, so that a crash cannot leave half a file.
        string tmp = path + ".tmp";
        File.WriteAllText(tmp, text, Utf8);
        if (File.Exists(path)) File.Replace(tmp, path, null); else File.Move(tmp, path);
    }

    // The meeting to add to: the newest .md in the folder, if it was touched recently.
    public static string Current(string dir, DateTime now)
    {
        if (!Directory.Exists(dir)) return null;
        string best = null; DateTime t = DateTime.MinValue;
        foreach (string f in Directory.GetFiles(dir, "????-??-?? ??-?? *.md"))
        {
            DateTime w = File.GetLastWriteTime(f);
            if (w > t) { t = w; best = f; }
        }
        return best != null && (now - t).TotalMinutes <= GapMinutes ? best : null;
    }

    public static string Start(string dir, string title, DateTime now)
    {
        Directory.CreateDirectory(dir);
        title = title.Trim();
        if (title == "") title = "Meeting";
        string safe = title;
        foreach (char c in Path.GetInvalidFileNameChars()) safe = safe.Replace(c, ' ');
        foreach (char c in "<>:\"/\\|?*#%") safe = safe.Replace(c, ' ');   // # and % also break Markdown links
        while (safe.Contains("  ")) safe = safe.Replace("  ", " ");
        safe = safe.Trim(' ', '.');
        if (safe.Length > 60) safe = safe.Substring(0, 60).Trim();
        if (safe == "") safe = "Meeting";
        string stem = Path.Combine(dir, now.ToString("yyyy-MM-dd HH-mm", CultureInfo.InvariantCulture) + " " + safe), path = stem + ".md";
        for (int i = 2; File.Exists(path); i++) path = stem + " " + i + ".md";
        Write(path, "# " + title + "\r\n" + now.ToString("yyyy-MM-dd, HH:mm", CultureInfo.InvariantCulture) + "\r\n\r\n");
        return path;
    }

    // "! call Dana" is a to-do, "? which budget" is an open question, anything else is a note.
    public static string Format(string text, DateTime now)
    {
        text = text.Replace("\r\n", "\n").Trim();
        string mark = "";
        if (text.StartsWith("!")) { mark = "[ ] "; text = text.Substring(1).Trim(); }
        else if (text.StartsWith("?") || text.StartsWith("\u061F")) { mark = "(?) "; text = text.Substring(1).Trim(); }
        if (text == "") return "";
        return "- " + mark + now.ToString("HH:mm", CultureInfo.InvariantCulture) + " " + text.Replace("\n", "\r\n  ") + "\r\n";
    }

    public static string Append(string all, string line)
    {
        if (all.Length > 0 && !all.EndsWith("\n")) all += "\r\n";
        return all + line;
    }

    // For pasting after the call: to-dos first, then questions, then everything else in order.
    public static string Tidy(string all)
    {
        List<string> head = new List<string>(), todo = new List<string>(), ask = new List<string>(), rest = new List<string>();
        List<string> into = head;
        foreach (string raw in all.Replace("\r\n", "\n").Split('\n'))
        {
            string s = raw.TrimEnd();
            if (s.StartsWith("- [ ] ") || s.StartsWith("- [x] ")) into = todo;
            else if (s.StartsWith("- (?) ")) { into = ask; s = "- " + s.Substring(6); }
            else if (s.StartsWith("  ") && into != head) { }            // second line of the note above
            else if (s == "") { continue; }
            else if (!(into == head && !s.StartsWith("- "))) into = rest;
            into.Add(s);
        }
        StringBuilder b = new StringBuilder();
        foreach (string s in head) b.Append(s).Append("\r\n");
        Section(b, "To do", todo); Section(b, "Open questions", ask); Section(b, "Notes", rest);
        return b.ToString().Trim() + "\r\n";
    }
    static void Section(StringBuilder b, string name, List<string> lines)
    {
        if (lines.Count == 0) return;
        b.Append("\r\n## ").Append(name).Append("\r\n");
        foreach (string s in lines) b.Append(s).Append("\r\n");
    }

    // True when the first letter is Persian, Arabic, or Hebrew, so the box should read right to left.
    public static bool Rtl(string s)
    {
        foreach (char c in s)
        {
            if ((c >= '\u0590' && c <= '\u08FF') || (c >= '\uFB1D' && c <= '\uFEFC'))
            { if (char.IsLetter(c)) return true; }
            else if (char.IsLetter(c)) return false;
        }
        return false;
    }
}

// ---------- Settings: a small text file in AppData\Roaming\Aside ----------
public static class Settings
{
    static string Dir { get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Aside"); } }
    static string File_ { get { return Path.Combine(Dir, "aside.ini"); } }
    static Dictionary<string, string> v = new Dictionary<string, string>();
    public static void Load()
    {
        try
        {
            foreach (string l in File.ReadAllLines(File_))
            { int i = l.IndexOf('='); if (i > 0) v[l.Substring(0, i).Trim()] = l.Substring(i + 1).Trim(); }
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
    public static string Get(string k, string d) { string s; return v.TryGetValue(k, out s) && s != "" ? s : d; }
    public static void Set(string k, string val)
    {
        v[k] = val;
        try
        {
            Directory.CreateDirectory(Dir);
            List<string> l = new List<string>();
            foreach (KeyValuePair<string, string> p in v) l.Add(p.Key + "=" + p.Value);
            File.WriteAllLines(File_, l.ToArray());
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }
}

public class Aside : Form
{
    const uint EXCLUDE = 0x11;
    const int WM_HOTKEY = 0x312, HK = 1;
    [DllImport("user32.dll")] static extern bool SetWindowDisplayAffinity(IntPtr h, uint a);
    [DllImport("user32.dll")] static extern bool GetWindowDisplayAffinity(IntPtr h, out uint a);
    [DllImport("user32.dll")] static extern bool RegisterHotKey(IntPtr h, int id, uint mod, uint vk);
    [DllImport("user32.dll")] static extern bool UnregisterHotKey(IntPtr h, int id);
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] static extern bool ReleaseCapture();
    [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern uint RegisterWindowMessage(string s);
    [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr h, int attr, ref int val, int size);

    static readonly Color Ground = Color.FromArgb(16, 24, 56), Field = Color.FromArgb(27, 38, 82), Ink = Color.FromArgb(240, 243, 255),
        Soft = Color.FromArgb(167, 178, 216), Safe = Color.FromArgb(79, 193, 198), Warn = Color.FromArgb(247, 228, 99), Bad = Color.FromArgb(255, 122, 96);

    static uint wakeMsg;
    readonly float k;                       // display scale: 1 at 100 percent, 1.25 at 125 percent
    readonly string dir;
    TextBox input, hist;
    Label status, where, hint;
    List<Label> links = new List<Label>();
    NotifyIcon tray;
    ContextMenuStrip menu;
    System.Windows.Forms.Timer autosave;
    IntPtr back;                            // the window to return to
    string path, loaded = "", message = "", keyName = "";
    DateTime stamp;
    bool open, wide, picking, flashing, filling, quitting;
    int checkedState;                       // 0 not checked, 1 hidden, 2 visible

    int S(int n) { return (int)Math.Round(n * k); }

    public Aside()
    {
        using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f;
        dir = Settings.Get("folder", Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Aside"));
        Text = "Aside"; FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = true;
        StartPosition = FormStartPosition.Manual; AutoScaleMode = AutoScaleMode.None; BackColor = Ground; ForeColor = Ink; KeyPreview = true;
        Font = new Font("Segoe UI", 9f);
        hist = Box(true); input = Box(false);
        status = Text_(Safe); where = Text_(Soft); hint = Text_(Soft);
        hint.TextAlign = ContentAlignment.MiddleRight;
        Link("Copy tidy notes", delegate { CopyTidy(); });
        Link("New meeting", delegate { input.Text = "# "; input.Select(2, 0); input.Focus(); });
        Link("Open folder", delegate { OpenFolder(); });
        foreach (Control c in new Control[] { this, status, where, hint }) c.MouseDown += Drag;
        input.TextChanged += delegate { Direction(input); Arrange(); };
        hist.TextChanged += delegate { if (!filling) { autosave.Stop(); autosave.Start(); } };
        autosave = new System.Windows.Forms.Timer(); autosave.Interval = 700;
        autosave.Tick += delegate { SaveHistory(); };
        Activated += delegate { Status(); }; Deactivate += delegate { SaveHistory(); Status(); };
        Tray();
    }

    TextBox Box(bool history)
    {
        TextBox t = new TextBox();
        t.Multiline = true; t.BorderStyle = BorderStyle.None; t.BackColor = history ? Ground : Field; t.ForeColor = Ink;
        t.Font = new Font("Segoe UI", history ? 10.5f : 12.5f); t.WordWrap = true; t.AcceptsReturn = true;
        t.ScrollBars = history ? ScrollBars.Vertical : ScrollBars.None; t.Visible = !history;
        t.ContextMenu = new ContextMenu();  // the standard right-click menu is a separate window that viewers would see
        t.AccessibleName = history ? "Notes so far" : "New note";
        Controls.Add(t); return t;
    }
    Label Text_(Color c)
    {
        Label l = new Label(); l.AutoSize = false; l.ForeColor = c; l.BackColor = Ground; l.TextAlign = ContentAlignment.MiddleLeft;
        l.AutoEllipsis = true; l.UseMnemonic = false; Controls.Add(l); return l;
    }
    void Link(string text, EventHandler go)
    {
        Label l = Text_(Safe); l.Text = text; l.Cursor = Cursors.Hand; l.Click += go; l.Visible = false; l.AutoSize = true; links.Add(l);
    }

    protected override CreateParams CreateParams
    { get { CreateParams p = base.CreateParams; p.ExStyle |= 0x80; return p; } }  // no Alt+Tab entry. No CS_DROPSHADOW: that shadow is a window of its own, which viewers would see

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        SetWindowDisplayAffinity(Handle, EXCLUDE);      // before the window is ever shown
        try { int round = 2; DwmSetWindowAttribute(Handle, 33, ref round, 4); }
        catch (DllNotFoundException) { }
        catch (EntryPointNotFoundException) { }
        Hotkey();
    }
    bool Hidden_()
    {
        uint a; return GetWindowDisplayAffinity(Handle, out a) && a == EXCLUDE && checkedState != 2;
    }

    // ---------- the shortcut ----------
    static bool Parse(string s, out uint mod, out uint vk)
    {
        mod = 0; vk = 0;
        foreach (string part in s.Split('+'))
        {
            string p = part.Trim();
            if (p == "Ctrl") mod |= 2; else if (p == "Alt") mod |= 1; else if (p == "Shift") mod |= 4; else if (p == "Win") mod |= 8;
            else { try { vk = (uint)(Keys)Enum.Parse(typeof(Keys), p, true); } catch (ArgumentException) { return false; } }
        }
        return vk != 0 && (mod != 0 || (vk >= 0x70 && vk <= 0x87));
    }
    void Hotkey()
    {
        UnregisterHotKey(Handle, HK); keyName = "";
        foreach (string s in new string[] { Settings.Get("shortcut", "Ctrl+Alt+N"), "Ctrl+Alt+N", "Ctrl+Shift+F9", "Ctrl+Alt+F9" })
        {
            uint m, v;
            if (Parse(s, out m, out v) && RegisterHotKey(Handle, HK, m | 0x4000, v)) { keyName = s; break; }
        }
        if (tray != null) tray.Text = keyName == "" ? "Aside: no shortcut is free, pick one" : "Aside: press " + keyName;
    }

    protected override void WndProc(ref Message m)
    {
        if (m.Msg == WM_HOTKEY) { Step(); return; }
        if (wakeMsg != 0 && m.Msg == (int)wakeMsg) { if (!open) Open(false); return; }
        base.WndProc(ref m);
    }
    // One shortcut: closed, then the line, then all notes, then closed.
    void Step()
    {
        if (picking) return;
        if (!open) Open(false);
        else if (!ContainsFocus) { IntPtr f = GetForegroundWindow(); if (f != Handle) back = f; Activate(); input.Focus(); }
        else if (!wide) { wide = true; Reload(); Arrange(); ToEnd(); input.Focus(); }
        else Close_();
    }

    void Open(bool all)
    {
        IntPtr f = GetForegroundWindow(); if (f != Handle) back = f;
        if (!Hidden_()) SetWindowDisplayAffinity(Handle, EXCLUDE);
        wide = all; open = true; message = "";
        Reload(); Arrange();
        Visible = true; Activate(); SetForegroundWindow(Handle); input.Focus();
        if (wide) ToEnd();
        Status();
    }
    void Close_()
    {
        SaveHistory(); picking = false; open = false; Visible = false;
        if (back != IntPtr.Zero) SetForegroundWindow(back);     // typing goes back to what you were presenting
    }

    // ---------- layout ----------
    void Place()
    {
        Rectangle a = (back != IntPtr.Zero ? Screen.FromHandle(back) : Screen.PrimaryScreen).WorkingArea;
        double fx, fy;
        if (!double.TryParse(Settings.Get("x", "0.5"), NumberStyles.Float, CultureInfo.InvariantCulture, out fx)) fx = .5;
        if (!double.TryParse(Settings.Get("y", "0.94"), NumberStyles.Float, CultureInfo.InvariantCulture, out fy)) fy = .94;
        int x = a.Left + (int)(a.Width * fx) - Width / 2, bottom = a.Top + (int)(a.Height * fy);
        Location = new Point(Math.Max(a.Left, Math.Min(x, a.Right - Width)), Math.Max(a.Top, Math.Min(bottom - Height, a.Bottom - Height)));
    }
    void Arrange()
    {
        if (!IsHandleCreated) return;
        int pad = S(14), w = S(640), row = S(24), line = input.Font.Height;
        int lines = 1;
        if (input.IsHandleCreated && input.TextLength > 0) lines = Math.Max(1, Math.Min(6, input.GetLineFromCharIndex(input.TextLength) + 1));
        int ih = line * lines + S(2), histH = wide ? S(280) : 0, linkH = wide ? row + S(6) : 0;
        SuspendLayout();
        Size = new Size(w, S(10) + linkH + histH + (wide ? S(10) : 0) + ih + S(16) + row + S(6));
        int y = S(10);
        int lx = pad;
        foreach (Label l in links) { l.Visible = wide; l.Location = new Point(lx, y); lx += l.PreferredWidth + S(18); }
        if (wide) { hist.Bounds = new Rectangle(pad, y + linkH, w - 2 * pad, histH); y += linkH + histH + S(10); }
        hist.Visible = wide;
        input.Bounds = new Rectangle(pad + S(10), y + S(8), w - 2 * pad - S(20), ih);
        y += ih + S(16);
        status.Bounds = new Rectangle(pad, y, S(160), row);
        where.Bounds = new Rectangle(pad + S(160), y, S(160), row);
        hint.Bounds = new Rectangle(pad + S(330), y, w - 2 * pad - S(330), row);
        ResumeLayout();
        Place(); Status();
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        if (flashing) { e.Graphics.Clear(Color.Magenta); return; }
        Rectangle r = input.Bounds; r.Inflate(S(10), S(6));
        using (Brush b = new SolidBrush(Field)) e.Graphics.FillRectangle(b, r);
        using (Pen p = new Pen(Hidden_() ? Color.FromArgb(52, 68, 130) : Bad, S(2))) e.Graphics.DrawRectangle(p, 1, 1, Width - 2, Height - 2);
    }
    void Status()
    {
        bool safe = Hidden_(), here = ContainsFocus;
        status.ForeColor = !safe ? Bad : here ? Safe : Warn;
        status.Text = !safe ? "VIEWERS CAN SEE THIS" : here ? "Hidden from viewers" : "Click here to type";
        where.Text = path == null ? "New meeting" : Title(loaded);
        hint.ForeColor = message == "" ? Soft : Warn;
        hint.Text = picking ? "Press the new shortcut, or Esc" : message != "" ? message
            : wide ? "Enter saves, Esc closes" : "Enter saves, " + (keyName == "" ? "Esc closes" : keyName + ": all notes");
        Invalidate();
    }
    static string Title(string all)
    {
        int i = all.IndexOf('\n'); string t = (i < 0 ? all : all.Substring(0, i)).Trim();
        return t.StartsWith("# ") ? t.Substring(2) : t;
    }
    void Direction(TextBox t)
    {
        RightToLeft want = Notes.Rtl(t.Text) ? RightToLeft.Yes : RightToLeft.No;
        if (t.RightToLeft == want) return;
        int at = t.SelectionStart; bool f = t.Focused;
        t.RightToLeft = want; t.Select(at, 0); if (f) t.Focus();
    }
    void ToEnd() { hist.Select(hist.TextLength, 0); hist.ScrollToCaret(); }
    void Drag(object s, MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left) return;
        ReleaseCapture(); SendMessage(Handle, 0xA1, (IntPtr)2, IntPtr.Zero);
        Rectangle a = Screen.FromControl(this).WorkingArea;
        Settings.Set("x", ((Left + Width / 2 - a.Left) / (double)a.Width).ToString("0.000", CultureInfo.InvariantCulture));
        Settings.Set("y", ((Bottom - a.Top) / (double)a.Height).ToString("0.000", CultureInfo.InvariantCulture));
        input.Focus();
    }

    // ---------- reading and saving ----------
    void Reload()
    {
        try
        {
            path = Notes.Current(dir, DateTime.Now);
            loaded = path == null ? "" : Notes.Read(path);
            if (path != null) stamp = File.GetLastWriteTimeUtc(path);
        }
        catch (Exception x) { Failed("Could not read notes", x); return; }
        filling = true; hist.Text = loaded.Replace("\r\n", "\n").Replace("\n", "\r\n"); loaded = hist.Text; filling = false;
    }
    void SaveHistory()
    {
        autosave.Stop();
        if (path == null || hist.Text == loaded) return;
        try
        {
            // If another program changed the file meanwhile, keep both versions.
            if (File.Exists(path) && File.GetLastWriteTimeUtc(path) != stamp)
                File.Copy(path, Path.ChangeExtension(path, null) + " (other version " + DateTime.Now.ToString("HH-mm-ss") + ").txt", true);
            Notes.Write(path, hist.Text); loaded = hist.Text; stamp = File.GetLastWriteTimeUtc(path); message = "";
        }
        catch (Exception x) { Failed("Not saved", x); }
        Status();
    }
    void Failed(string what, Exception x) { message = what + ": " + x.Message; Status(); hint.Text = message; }

    void Save(bool picture)
    {
        string text = input.Text.Trim(); DateTime now = DateTime.Now;
        if (text == "" && !picture) { if (!wide) Close_(); return; }
        SaveHistory();
        try
        {
            if (text.StartsWith("# "))
            {
                Notes.Start(dir, text.Substring(2), now);
                input.Clear(); Reload(); Arrange(); Status(); if (!wide) Close_(); return;
            }
            if (path == null || !File.Exists(path)) path = Notes.Start(dir, "", now);
            string line = Notes.Format(text == "" ? "Screenshot" : text, now);
            if (line == "") return;                    // only "!" or "?" so far
            if (picture) line += "  ![](" + Uri.EscapeDataString(Picture(now)) + ")\r\n";
            Notes.Write(path, Notes.Append(Notes.Read(path), line));
        }
        catch (Exception x) { if (!Visible) Visible = true; Activate(); input.Focus(); Failed("Not saved", x); return; }
        input.Clear(); message = "";
        Reload(); ToEnd(); Arrange(); Status();
        if (!wide) Close_();
    }
    string Picture(DateTime now)
    {
        Rectangle r = (back != IntPtr.Zero ? Screen.FromHandle(back) : Screen.PrimaryScreen).Bounds;
        string name = Path.GetFileNameWithoutExtension(path) + " " + now.ToString("HH-mm-ss", CultureInfo.InvariantCulture) + ".png";
        bool hide = !Hidden_();
        if (hide) { Visible = false; Application.DoEvents(); Thread.Sleep(150); }
        using (Bitmap b = new Bitmap(r.Width, r.Height))
        {
            using (Graphics g = Graphics.FromImage(b)) g.CopyFromScreen(r.Location, Point.Empty, r.Size);
            b.Save(Path.Combine(dir, name), ImageFormat.Png);
        }
        if (hide) { Visible = true; Activate(); input.Focus(); }
        return name;
    }
    void CopyTidy()
    {
        SaveHistory();
        if (path == null) { message = "No notes yet"; Status(); return; }
        try { Clipboard.SetText(Notes.Tidy(hist.Text)); message = "Copied, to-dos first"; Status(); }
        catch (ExternalException x) { Failed("Not copied", x); }
        input.Focus();
    }
    void OpenFolder()
    {
        try { Directory.CreateDirectory(dir); System.Diagnostics.Process.Start(dir); } catch (Exception x) { Failed("Could not open", x); }
    }

    // ---------- keys ----------
    protected override bool ProcessCmdKey(ref Message m, Keys key)
    {
        Keys code = key & Keys.KeyCode, mod = key & Keys.Modifiers;
        if (picking)
        {
            if (code == Keys.Escape) { picking = false; Hotkey(); Status(); return true; }
            if (code == Keys.ControlKey || code == Keys.Menu || code == Keys.ShiftKey || code == Keys.LWin || code == Keys.RWin) return true;
            string s = ((mod & Keys.Control) != 0 ? "Ctrl+" : "") + ((mod & Keys.Alt) != 0 ? "Alt+" : "") + ((mod & Keys.Shift) != 0 ? "Shift+" : "") + code;
            uint md, vk; picking = false;
            bool ok = Parse(s, out md, out vk) && md != 4;      // Shift plus a letter is just typing
            if (ok) { ok = RegisterHotKey(Handle, HK, md | 0x4000, vk); if (ok) Settings.Set("shortcut", s); }
            Hotkey(); message = ok ? "Shortcut is now " + keyName : s + " is taken, still " + keyName; Status(); return true;
        }
        TextBox t = hist.Focused ? hist : input;
        if (key == Keys.Escape) { Close_(); return true; }
        if (key == Keys.Tab && wide) { if (hist.Focused) input.Focus(); else hist.Focus(); return true; }
        if (key == (Keys.Control | Keys.A)) { t.SelectAll(); return true; }
        if (key == (Keys.Control | Keys.S)) { SaveHistory(); return true; }
        if (key == (Keys.Control | Keys.Back)) { WordBack(t); return true; }
        if (t == input)
        {
            if (key == Keys.Enter) { Save(false); return true; }
            if (key == (Keys.Control | Keys.Enter)) { Save(true); return true; }
        }
        return base.ProcessCmdKey(ref m, key);
    }
    static void WordBack(TextBox t)
    {
        if (t.SelectionLength == 0)
        {
            int e = t.SelectionStart, i = e; string s = t.Text;
            while (i > 0 && char.IsWhiteSpace(s[i - 1])) i--;
            while (i > 0 && !char.IsWhiteSpace(s[i - 1])) i--;
            t.Select(i, e - i);
        }
        t.SelectedText = "";
    }

    // ---------- does it really work on this PC? ----------
    // Shows the window in solid magenta, takes a real screenshot, and looks for magenta in it.
    public void Check()
    {
        if (!open) Open(false);
        checkedState = 0; flashing = true;
        foreach (Control c in Controls) c.Visible = false;
        Refresh(); Application.DoEvents(); Thread.Sleep(350); Application.DoEvents();
        int seen = 0, all = 0; bool ran = false;
        try
        {
            using (Bitmap b = new Bitmap(Width, Height))
            {
                using (Graphics g = Graphics.FromImage(b)) g.CopyFromScreen(Location, Point.Empty, Size);
                for (int y = S(8); y < Height - S(8); y += 5)
                    for (int x = S(8); x < Width - S(8); x += 5)
                    { Color c = b.GetPixel(x, y); all++; if (c.R > 240 && c.G < 20 && c.B > 240) seen++; }
            }
            ran = true;
        }
        catch (Exception x) { message = "Check did not run: " + x.Message; }
        flashing = false; input.Visible = status.Visible = where.Visible = hint.Visible = true;
        Arrange();
        if (ran)
        {
            checkedState = seen * 10 > all ? 2 : 1;
            uint a; bool set = GetWindowDisplayAffinity(Handle, out a) && a == EXCLUDE;
            message = checkedState == 1 && set ? "Checked: not in a screenshot" : "Checked: it shows. Don't use it";
            Settings.Set("checked", checkedState == 1 && set ? "hidden" : "visible");
        }
        input.Focus(); Status();
    }

    // ---------- icon near the clock ----------
    void Tray()
    {
        menu = new ContextMenuStrip(); menu.ShowImageMargin = false; menu.DropShadowEnabled = false;
        menu.HandleCreated += delegate { SetWindowDisplayAffinity(menu.Handle, EXCLUDE); };
        Item("New note", delegate { if (!open) Open(false); });
        Item("All notes", delegate { if (open) Close_(); Open(true); });
        Item("Open notes folder", delegate { OpenFolder(); });
        menu.Items.Add(new ToolStripSeparator());
        Item("Check that it is hidden", delegate { Check(); });
        Item("Change the shortcut", delegate { if (!open) Open(false); UnregisterHotKey(Handle, HK); picking = true; Status(); });
        ToolStripMenuItem auto = Item("Start with Windows", null);
        auto.Click += delegate { Autostart(!Autostart(null)); };
        menu.Opening += delegate { auto.Text = Autostart(null) ? "Stop starting with Windows" : "Start with Windows"; };
        menu.Items.Add(new ToolStripSeparator());
        Item("Quit", delegate { SaveHistory(); quitting = true; tray.Visible = false; Application.Exit(); });
        tray = new NotifyIcon(); tray.Icon = MakeIcon(); tray.Text = "Aside"; tray.ContextMenuStrip = menu; tray.Visible = true;
        tray.MouseClick += delegate(object s, MouseEventArgs e) { if (e.Button == MouseButtons.Left && !open) Open(false); };
    }
    ToolStripMenuItem Item(string t, EventHandler go)
    { ToolStripMenuItem i = new ToolStripMenuItem(t); if (go != null) i.Click += go; menu.Items.Add(i); return i; }
    static bool Autostart(bool? on)
    {
        using (Microsoft.Win32.RegistryKey r = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run"))
        {
            if (on == true) r.SetValue("Aside", "\"" + Application.ExecutablePath + "\" /quiet");
            if (on == false) r.DeleteValue("Aside", false);
            return r.GetValue("Aside") != null;
        }
    }
    static Icon MakeIcon()
    {
        using (Bitmap b = new Bitmap(32, 32))
        {
            using (Graphics g = Graphics.FromImage(b))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                using (Brush n = new SolidBrush(Safe)) g.FillRectangle(n, 3, 4, 26, 24);
                using (Pen p = new Pen(Ground, 3)) { g.DrawLine(p, 8, 11, 24, 11); g.DrawLine(p, 8, 17, 24, 17); g.DrawLine(p, 8, 23, 17, 23); }
            }
            return Icon.FromHandle(b.GetHicon());
        }
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        SaveHistory();
        if (!quitting && e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; Close_(); }    // Alt+F4 only hides it
        base.OnFormClosing(e);
    }
    protected override void SetVisibleCore(bool v)
    {
        if (!IsHandleCreated) CreateHandle();       // the shortcut must work before the first showing
        base.SetVisibleCore(v && open);
    }

    [STAThread]
    static void Main(string[] args)
    {
        bool first;
        wakeMsg = RegisterWindowMessage("Aside.Wake");
        using (Mutex one = new Mutex(true, "Aside.OneCopy", out first))
        {
            if (!first) { PostMessage((IntPtr)0xFFFF, wakeMsg, IntPtr.Zero, IntPtr.Zero); return; }   // already running: open it
            SetProcessDPIAware();
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
            Settings.Load();
            Aside a = new Aside();
            bool quiet = Array.IndexOf(args, "/quiet") >= 0;
            if (!quiet || Settings.Get("checked", "") != "hidden")
            {
                System.Windows.Forms.Timer t = new System.Windows.Forms.Timer(); t.Interval = 400;
                t.Tick += delegate { t.Stop(); a.Check(); }; t.Start();
            }
            Application.Run(a);
        }
    }
}
