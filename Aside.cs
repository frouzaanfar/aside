// Aside: private notes while you share your screen. Windows 10 (version 2004) and 11.
// One file, no libraries, no network access. To rebuild Aside.exe, run this in this folder (PowerShell):
//   & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /target:winexe /optimize /win32icon:Aside.ico /out:Aside.exe Aside.cs
// The key part is one Windows setting, SetWindowDisplayAffinity(window, 0x11): Windows keeps
// drawing the window on your monitor but leaves it out of every screen capture.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Aside")]
[assembly: AssemblyVersion("2.0.0.0")]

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
        for (int left = 3; ; left--)
        {
            try
            {
                using (FileStream f = File.Create(tmp)) { byte[] b = Utf8.GetBytes(text); f.Write(b, 0, b.Length); f.Flush(true); }
                if (File.Exists(path)) File.Replace(tmp, path, null); else File.Move(tmp, path);
                return;
            }
            catch (IOException) { if (left == 0) throw; Thread.Sleep(60); }     // OneDrive and antivirus lock files for a moment
        }
    }
    public static bool Recent(string path, DateTime now) { return (now - File.GetLastWriteTime(path)).TotalMinutes <= GapMinutes; }

    // Every meeting, newest first.
    public static string[] All(string dir)
    {
        if (!Directory.Exists(dir)) return new string[0];
        string[] f = Directory.GetFiles(dir, "????-??-?? ??-?? *.md");
        Array.Sort(f, StringComparer.OrdinalIgnoreCase); Array.Reverse(f); return f;
    }

    // The meeting to add to: the newest .md in the folder, if it was touched recently.
    public static string Current(string dir, DateTime now)
    {
        string best = null; DateTime t = DateTime.MinValue;
        foreach (string f in All(dir))
        {
            DateTime w = File.GetLastWriteTime(f);
            if (w > t) { t = w; best = f; }
        }
        return best != null && Recent(best, now) ? best : null;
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

    // The tidy notes as a web page fragment, so that OneNote, Word, Outlook and Teams paste real headings and bullets.
    public static string Html(string tidy)
    {
        StringBuilder b = new StringBuilder(); bool list = false, item = false;
        foreach (string s in tidy.Replace("\r\n", "\n").Split('\n'))
        {
            if (s == "") continue;
            if (item && s.StartsWith("  "))
            {
                string t = s.Trim();
                if (t.StartsWith("![](") && t.EndsWith(")")) t = "[Picture: " + Uri.UnescapeDataString(t.Substring(4, t.Length - 5)) + "]";
                b.Append("<br>").Append(WebUtility.HtmlEncode(t)); continue;
            }
            if (item) { b.Append("</li>"); item = false; }
            if (s.StartsWith("- "))
            {
                if (!list) { b.Append("<ul>"); list = true; }
                string t = s.Substring(2);
                if (t.StartsWith("[ ] ")) t = "\u2610 " + t.Substring(4); else if (t.StartsWith("[x] ")) t = "\u2611 " + t.Substring(4);
                b.Append("<li>").Append(WebUtility.HtmlEncode(t)); item = true; continue;
            }
            if (list) { b.Append("</ul>"); list = false; }
            string tag = s.StartsWith("## ") ? "h2" : s.StartsWith("# ") ? "h1" : "p";
            b.Append("<" + tag + ">").Append(WebUtility.HtmlEncode(tag == "p" ? s : s.TrimStart('#').Trim())).Append("</" + tag + ">");
        }
        if (item) b.Append("</li>"); if (list) b.Append("</ul>");
        return b.ToString();
    }
    // The clipboard wants a header with byte positions in front of the fragment.
    public static byte[] ClipHtml(string html)
    {
        string head = "Version:0.9\r\nStartHTML:{0:D8}\r\nEndHTML:{1:D8}\r\nStartFragment:{2:D8}\r\nEndFragment:{3:D8}\r\n";
        string pre = "<html><body><!--StartFragment-->", post = "<!--EndFragment--></body></html>";
        int h = string.Format(head, 0, 0, 0, 0).Length, from = h + pre.Length, to = from + Utf8.GetByteCount(html);
        return Utf8.GetBytes(string.Format(head, h, to + post.Length, from, to) + pre + html + post);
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
    public static readonly string Dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "Aside");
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
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int max);
    [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)] static extern int SetWindowTheme(IntPtr h, string app, string ids);
    [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr h, int attr, ref int val, int size);

    static readonly Color Ground = Color.FromArgb(16, 24, 56), Field = Color.FromArgb(27, 38, 82), Ink = Color.FromArgb(240, 243, 255),
        Soft = Color.FromArgb(167, 178, 216), Safe = Color.FromArgb(79, 193, 198), Warn = Color.FromArgb(247, 228, 99), Bad = Color.FromArgb(255, 122, 96);

    static uint wakeMsg;
    readonly float k;                       // display scale: 1 at 100 percent, 1.25 at 125 percent
    readonly string dir;
    TextBox input, hist;
    Label status, where, hint, toggle;
    List<Label> links = new List<Label>();
    NotifyIcon tray;
    ContextMenuStrip menu, past;
    System.Windows.Forms.Timer autosave;
    IntPtr back;                            // the window to return to
    string path, loaded = "", message = "", keyName = "";
    string draft = "";                      // what draft.txt holds: the unsent text, kept in case of a crash
    int tall;                               // window height with the notes showing
    bool open, wide, picking, flashing, filling, quitting, warned;
    bool pinned;                            // an earlier meeting was opened by hand: stay in it until the window is hidden
    int checkedState;                       // 0 not checked, 1 hidden, 2 visible

    int S(int n) { return (int)Math.Round(n * k); }

    public Aside()
    {
        using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f;
        dir = Settings.Get("folder", Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Aside"));
        Text = "Aside"; FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = true;
        StartPosition = FormStartPosition.Manual; AutoScaleMode = AutoScaleMode.None; BackColor = Ground; ForeColor = Ink; KeyPreview = true;
        Font = new Font("Segoe UI", 9f);
        MaximizeBox = false; DoubleBuffered = true;
        hist = Box(true); input = Box(false);
        status = Text_(Safe); where = Text_(Soft); hint = Text_(Soft);
        hint.TextAlign = ContentAlignment.MiddleRight;
        Link("New meeting", delegate { NewMeeting(); });
        Link("Previous meetings", delegate { Previous(); });
        Link("Copy tidy notes", delegate { CopyTidy(); });
        Link("Open folder", delegate { OpenFolder(); });
        toggle = Text_(Safe); toggle.Cursor = Cursors.Hand; toggle.TextAlign = ContentAlignment.MiddleRight;
        toggle.Click += delegate { Wide(!wide); };
        foreach (Control c in new Control[] { this, status, where, hint }) c.MouseDown += Drag;
        wide = Settings.Get("notes", "shown") == "shown";
        try { draft = Notes.Read(DraftFile); input.Text = draft; Direction(input); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        autosave = new System.Windows.Forms.Timer(); autosave.Interval = 1000;
        autosave.Tick += delegate { SaveAll(); };
        input.TextChanged += delegate { Direction(input); if (message != "") { message = ""; Status(); } autosave.Start(); };
        hist.TextChanged += delegate { if (!filling) autosave.Start(); };
        Activated += delegate { Status(); };
        Deactivate += delegate
        {
            if (picking) { picking = false; Hotkey(); }
            SaveAll(); Status();
            if (IsHandleCreated) BeginInvoke((MethodInvoker)delegate { Remember(); });
        };
        Tray();
        Place();
    }
    static string DraftFile { get { return Path.Combine(Settings.Dir, "draft.txt"); } }

    TextBox Box(bool history)
    {
        TextBox t = new TextBox();
        t.Multiline = true; t.BorderStyle = BorderStyle.None; t.BackColor = history ? Ground : Field; t.ForeColor = Ink;
        t.Font = new Font("Segoe UI", history ? 10.5f : 12.5f); t.WordWrap = true; t.AcceptsReturn = true; t.MaxLength = 0;
        t.ScrollBars = history ? ScrollBars.Vertical : ScrollBars.None;
        t.ContextMenu = new ContextMenu();  // the standard right-click menu is a separate window that viewers would see
        t.AccessibleName = history ? "Notes so far" : "New note";
        if (history) t.HandleCreated += delegate { SetWindowTheme(t.Handle, "DarkMode_Explorer", null); };      // dark scroll bar
        Controls.Add(t); return t;
    }
    Label Text_(Color c)
    {
        Label l = new Label(); l.AutoSize = false; l.ForeColor = c; l.BackColor = Ground; l.TextAlign = ContentAlignment.MiddleLeft;
        l.AutoEllipsis = true; l.UseMnemonic = false; Controls.Add(l); return l;
    }
    void Link(string text, EventHandler go)
    {
        Label l = Text_(Safe); l.Text = text; l.Cursor = Cursors.Hand; l.Click += go; l.AutoSize = true; links.Add(l);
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
        if (wakeMsg != 0 && m.Msg == (int)wakeMsg) { Open(); return; }
        base.WndProc(ref m);
        if (m.Msg == 0x84 && (int)m.Result == 1) m.Result = (IntPtr)Edge(PointToClient(new Point((short)(long)m.LParam, (short)((long)m.LParam >> 16))));
    }
    // WM_NCHITTEST: the window has no frame, so say which part of its edge resizes it.
    int Edge(Point p)
    {
        int g = S(6), x = p.X < g ? 1 : p.X >= Width - g ? 2 : 0, y = !wide ? 0 : p.Y < g ? 3 : p.Y >= Height - g ? 6 : 0;
        return x + y == 0 ? 1 : 9 + x + y;
    }
    // One shortcut: show it, or come back to it, or hide it. It never changes the size.
    void Step()
    {
        if (picking) return;
        if (open && ContainsFocus) Close_(); else Open();
    }
    // The window to give the keyboard back to. The taskbar does not count.
    void Remember()
    {
        IntPtr f = GetForegroundWindow(); StringBuilder s = new StringBuilder(64);
        if (f == IntPtr.Zero || f == Handle) return;
        GetClassName(f, s, 64); string c = s.ToString();
        if (c != "Shell_TrayWnd" && c != "NotifyIconOverflowWindow" && c != "TopLevelWindowForOverflowXamlIsland") back = f;
    }

    void Open()
    {
        Remember();
        if (!Hidden_()) SetWindowDisplayAffinity(Handle, EXCLUDE);
        if (!open)
        {
            open = true; message = "";
            Reload(); Fit(); Visible = true; ToEnd();
        }
        Activate(); SetForegroundWindow(Handle); input.Focus();
        Status();
    }
    void Close_()
    {
        bool front = ContainsFocus;
        SaveAll(); picking = false; pinned = false; open = false; Visible = false;
        if (front && back != IntPtr.Zero) SetForegroundWindow(back);     // typing goes back to what you were presenting
    }

    // ---------- layout: only you move or resize the window. Typing and saving never do. ----------
    int InputHeight { get { return input.Font.Height * 3 + S(2); } }
    int Small { get { return S(10) + InputHeight + S(16) + S(24) + S(6); } }
    int SmallestTall { get { return Small + S(120); } }

    // "window" in the settings: left, bottom, width, height with notes showing.
    void Place()
    {
        Rectangle a = Screen.PrimaryScreen.WorkingArea; int[] n = new int[4];
        string[] p = Settings.Get("window", "").Split(',');
        bool ok = p.Length == 4;
        for (int i = 0; ok && i < 4; i++) ok = int.TryParse(p[i], NumberStyles.Integer, CultureInfo.InvariantCulture, out n[i]);
        if (!ok) n = new int[] { a.Left + (a.Width - S(640)) / 2, a.Top + (int)(a.Height * .94), S(640), Small + S(320) };
        tall = Math.Max(n[3], SmallestTall);
        int h = wide ? tall : Small;
        MinimumSize = new Size(S(560), wide ? SmallestTall : Small);
        Bounds = new Rectangle(n[0], n[1] - h, n[2], h);
        Fit(); Arrange();
    }
    void Fit()      // back onto a screen, for example after a monitor was unplugged
    {
        Rectangle a = Screen.FromRectangle(Bounds).WorkingArea;
        int w = Math.Min(Width, a.Width), h = Math.Min(Height, a.Height);
        Bounds = new Rectangle(Math.Max(a.Left, Math.Min(Left, a.Right - w)), Math.Max(a.Top, Math.Min(Top, a.Bottom - h)), w, h);
    }
    void Wide(bool on)      // the notes open upwards, so the box you type in stays where it is
    {
        int bottom = Bottom; wide = on;
        MinimumSize = new Size(S(560), on ? SmallestTall : Small);
        int h = on ? tall : Small;
        Bounds = new Rectangle(Left, bottom - h, Width, h);
        Fit(); Arrange(); Remembered(); if (on) ToEnd();
        Settings.Set("notes", on ? "shown" : "hidden");
        input.Focus(); Status();
    }
    void Remembered()
    {
        if (wide) tall = Height;
        Settings.Set("window", string.Format(CultureInfo.InvariantCulture, "{0},{1},{2},{3}", Left, Bottom, Width, tall));
    }
    protected override void OnResizeEnd(EventArgs e) { base.OnResizeEnd(e); Fit(); Remembered(); }     // after a move too
    protected override void OnResize(EventArgs e) { base.OnResize(e); Arrange(); Invalidate(); }

    void Arrange()
    {
        if (toggle == null || flashing) return;
        int pad = S(14), w = ClientSize.Width, row = S(24), ih = InputHeight;
        int foot = ClientSize.Height - S(6) - row, top = foot - S(16) - ih, lx = pad;
        SuspendLayout();
        foreach (Label l in links) { l.Visible = wide; l.Location = new Point(lx, S(10)); lx += l.PreferredWidth + S(18); }
        hist.Visible = wide;
        if (wide) hist.Bounds = new Rectangle(pad, S(16) + row, w - 2 * pad, Math.Max(0, top - S(18) - S(16) - row));
        input.Bounds = new Rectangle(pad + S(10), top, w - 2 * pad - S(20), ih);
        status.Bounds = new Rectangle(pad, foot, S(150), row);
        where.Bounds = new Rectangle(pad + S(150), foot, S(130), row);
        toggle.Bounds = new Rectangle(w - pad - S(80), foot, S(80), row);
        hint.Bounds = new Rectangle(pad + S(284), foot, w - 2 * pad - S(284) - S(88), row);
        ResumeLayout();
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
        where.Text = path == null ? "New meeting" : pinned ? Path.GetFileNameWithoutExtension(path) : Title(hist.Text);
        toggle.Text = wide ? "Hide notes" : "Show notes";
        hint.ForeColor = message == "" ? Soft : Warn;
        hint.Text = picking ? "Press the new shortcut, or Esc" : message != "" ? message : "Enter saves, Esc hides";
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
        input.Focus();
    }

    // ---------- reading and saving ----------
    void Reload()
    {
        if (!SaveHistory()) return;         // edits that could not be saved stay on screen
        try
        {
            string p = pinned || (path != null && Notes.Recent(path, DateTime.Now)) ? path : Notes.Current(dir, DateTime.Now);
            string all = p == null ? "" : Notes.Read(p);
            path = p; Show_(all);
        }
        catch (Exception x) { Failed("Could not read notes", x); }
    }
    void Show_(string all)
    {
        all = Lines(all); filling = true;
        if (hist.TextLength > 0 && all.StartsWith(hist.Text, StringComparison.Ordinal)) hist.AppendText(all.Substring(hist.TextLength));   // no flicker
        else hist.Text = all;
        loaded = hist.Text; filling = false;
    }
    static string Lines(string s) { return s.Replace("\r\n", "\n").Replace("\n", "\r\n"); }

    bool SaveAll()
    {
        autosave.Stop();
        bool ok = SaveHistory() & SaveDraft();
        if (!ok) autosave.Start();          // try again in a second
        return ok;
    }
    bool SaveDraft()
    {
        if (input.Text == draft) return true;
        try { Directory.CreateDirectory(Settings.Dir); Notes.Write(DraftFile, input.Text); draft = input.Text; return true; }
        catch (Exception x) { Failed("Draft not saved", x); return false; }
    }
    bool SaveHistory()
    {
        if (path == null || hist.Text == loaded) return true;
        try
        {
            // If another program changed the file meanwhile, keep both versions.
            if (File.Exists(path) && Lines(Notes.Read(path)) != loaded)
                File.Copy(path, Path.ChangeExtension(path, null) + " (other version " + DateTime.Now.ToString("HH-mm-ss") + ").txt", true);
            Notes.Write(path, hist.Text); loaded = hist.Text; message = "";
        }
        catch (Exception x) { Failed("Not saved", x); return false; }
        Status(); return true;
    }
    void Failed(string what, Exception x) { message = what + ": " + x.Message; Status(); hint.Text = message; }

    // Adds the text in the box to the notes. The window stays where it is.
    bool Save(bool picture)
    {
        string text = input.Text.Trim(); DateTime now = DateTime.Now;
        if (text == "" && !picture) return true;
        if (!SaveHistory()) return false;
        string done = "Saved " + now.ToString("HH:mm", CultureInfo.InvariantCulture);
        try
        {
            if (text == "#" || text.StartsWith("# "))
            {
                path = Notes.Start(dir, text.Substring(1), now); pinned = false; done = "Started a new meeting";
            }
            else
            {
                string line = Notes.Format(text == "" ? "Screenshot" : text, now);
                if (line == "") return false;                   // only "!" or "?" so far
                bool stale = path != null && !pinned && !Notes.Recent(path, now);
                if (stale) done = "Started a new meeting";
                if (path == null || stale || !File.Exists(path)) { path = Notes.Start(dir, "", now); pinned = false; }
                if (picture) line += "  ![](" + Uri.EscapeDataString(Picture(now)) + ")\r\n";
                Notes.Write(path, Notes.Append(Notes.Read(path), line));
            }
        }
        catch (Exception x) { Activate(); input.Focus(); Failed("Not saved", x); return false; }
        input.Clear(); SaveDraft();
        Reload(); ToEnd(); message = done; Status();
        return true;
    }
    void NewMeeting()
    {
        input.Focus();
        if (input.Text.StartsWith("#") || !Save(false)) return;     // what is in the box goes into the meeting it was typed in
        input.Text = "# "; input.Select(2, 0); message = "Type a title, then Enter"; Status();
    }
    void Previous()
    {
        if (past == null) past = Menu_();
        past.Items.Clear();
        foreach (string f in Notes.All(dir))
        {
            string p = f;
            ToolStripMenuItem i = new ToolStripMenuItem(Path.GetFileNameWithoutExtension(f).Replace("&", "&&"));
            i.Checked = p == path;
            i.Click += delegate
            {
                if (!SaveHistory()) return;
                try { string all = Notes.Read(p); path = p; pinned = true; Show_(all); message = ""; }
                catch (Exception x) { Failed("Could not open", x); return; }
                if (!wide) Wide(true);
                ToEnd(); input.Focus(); Status();
            };
            past.Items.Add(i);
            if (past.Items.Count == 20) break;      // shortcut: older ones are in the folder, add search when 20 is not enough
        }
        if (past.Items.Count == 0) { message = "No meetings yet"; Status(); return; }
        past.Show(this, wide ? new Point(links[1].Left, links[1].Bottom) : new Point(S(14), 0));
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
        try
        {
            string tidy = Notes.Tidy(hist.Text); DataObject d = new DataObject();
            d.SetText(tidy); d.SetData(DataFormats.Html, new MemoryStream(Notes.ClipHtml(Notes.Html(tidy))));
            Clipboard.SetDataObject(d, true); message = "Copied, to-dos first"; Status();
        }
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
        if (key == (Keys.Control | Keys.S)) { if (SaveAll()) { message = "Saved"; Status(); } return true; }
        if (key == (Keys.Control | Keys.N)) { NewMeeting(); return true; }
        if (key == (Keys.Control | Keys.O)) { Previous(); return true; }
        if (key == (Keys.Control | Keys.M)) { Wide(!wide); return true; }
        if (key == (Keys.Control | Keys.Shift | Keys.C)) { CopyTidy(); return true; }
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
        Open();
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
        flashing = false; input.Visible = status.Visible = where.Visible = hint.Visible = toggle.Visible = true;
        Arrange();
        if (ran)
        {
            checkedState = seen * 10 > all ? 2 : 1;
            uint a; bool set = GetWindowDisplayAffinity(Handle, out a) && a == EXCLUDE;
            message = checkedState == 1 && set ? "Checked: not in a screenshot" : "Checked: it shows. Don't use it";
            Settings.Set("checked", checkedState == 1 && set ? "hidden" : "visible");
        }
        ToEnd(); input.Focus(); Status();
    }

    // ---------- icon near the clock ----------
    void Tray()
    {
        menu = Menu_(); menu.ShowImageMargin = false;
        Item("Open Aside", delegate { Open(); });
        Item("Open notes folder", delegate { OpenFolder(); });
        menu.Items.Add(new ToolStripSeparator());
        Item("Check that it is hidden", delegate { Check(); });
        Item("Change the shortcut", delegate { Open(); UnregisterHotKey(Handle, HK); picking = true; Status(); });
        ToolStripMenuItem auto = Item("Start with Windows", null);
        auto.Click += delegate { Autostart(!Autostart(null)); };
        menu.Opening += delegate { auto.Text = Autostart(null) ? "Stop starting with Windows" : "Start with Windows"; };
        menu.Items.Add(new ToolStripSeparator());
        Item("Quit", delegate { Quit(); });
        tray = new NotifyIcon(); tray.Icon = MakeIcon(); tray.Text = "Aside"; tray.ContextMenuStrip = menu; tray.Visible = true;
        tray.MouseClick += delegate(object s, MouseEventArgs e) { if (e.Button == MouseButtons.Left) Open(); };
    }
    static ContextMenuStrip Menu_()     // kept out of screen captures, like the window
    {
        ContextMenuStrip m = new ContextMenuStrip(); m.DropShadowEnabled = false;
        m.HandleCreated += delegate { SetWindowDisplayAffinity(m.Handle, EXCLUDE); };
        return m;
    }
    void Quit()
    {
        if (!SaveAll() && !warned) { warned = true; string why = message; Open(); message = "Quit again to lose this. " + why; Status(); return; }
        quitting = true; tray.Visible = false; Application.Exit();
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
        SaveAll();
        if (!quitting && e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; Close_(); }    // Alt+F4 only hides it
        base.OnFormClosing(e);
    }
    protected override void SetVisibleCore(bool v)
    {
        if (!IsHandleCreated) CreateHandle();       // the shortcut must work before the first showing
        base.SetVisibleCore(v && open);
    }

    // Keeps the Start menu entry pointing at this file, wherever it is.
    static void StartMenu(string folder, string exe)
    {
        const BindingFlags Call = BindingFlags.InvokeMethod, Get = BindingFlags.GetProperty, Put = BindingFlags.SetProperty;
        try
        {
            object shell = Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
            object link = shell.GetType().InvokeMember("CreateShortcut", Call, null, shell, new object[] { Path.Combine(folder, "Aside.lnk") });
            Type t = link.GetType();
            if (string.Equals((string)t.InvokeMember("TargetPath", Get, null, link, null), exe, StringComparison.OrdinalIgnoreCase)) return;
            t.InvokeMember("TargetPath", Put, null, link, new object[] { exe });
            t.InvokeMember("Save", Call, null, link, null);
        }
        catch (Exception) { }       // no Start menu entry is no reason not to start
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
            if (Autostart(null)) Autostart(true);       // Aside.exe may have been moved
            StartMenu(Environment.GetFolderPath(Environment.SpecialFolder.Programs), Application.ExecutablePath);
            Aside a = new Aside();
            // An error window would be visible to viewers, and would block typing.
            Application.ThreadException += delegate(object s, ThreadExceptionEventArgs e) { a.Failed("Something went wrong", e.Exception); };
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
