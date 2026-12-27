// Aside: private notes while you share your screen. Windows 10 (version 2004) and 11.
// One file, no libraries, no network access. To rebuild Aside.exe, run this in this folder (PowerShell):
//   & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /target:winexe /optimize /win32icon:Aside.ico /out:Aside.exe Aside.cs
// The key part is one Windows setting, SetWindowDisplayAffinity(window, 0x11): Windows keeps
// drawing the window on your monitor but leaves it out of every screen capture.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("Aside")]
[assembly: AssemblyVersion("2.1.0.0")]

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

    // "2026-12-25 11-18 Budget.md" is "Budget", from "25 Dec, 11:18".
    public static string Label(string path) { return Path.GetFileNameWithoutExtension(path).Substring(17); }
    public static string When(string path)
    {
        DateTime t; string s = Path.GetFileName(path).Substring(0, 16);
        if (!DateTime.TryParseExact(s, "yyyy-MM-dd HH-mm", CultureInfo.InvariantCulture, DateTimeStyles.None, out t)) return s;
        return t.ToString(t.Year == DateTime.Now.Year ? "d MMM, HH:mm" : "d MMM yyyy, HH:mm", CultureInfo.InvariantCulture);
    }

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

// ---------- Look: colours, fonts, and the few controls Windows Forms has no modern version of ----------
static class Look
{
    public static readonly Color Ground = Color.FromArgb(18, 21, 31), Field = Color.FromArgb(30, 35, 48), Press = Color.FromArgb(43, 49, 66),
        Outline = Color.FromArgb(105, 115, 137), Ink = Color.FromArgb(236, 239, 245), Soft = Color.FromArgb(163, 171, 189),
        Safe = Color.FromArgb(79, 193, 198), Warn = Color.FromArgb(242, 197, 92), Bad = Color.FromArgb(255, 122, 96);
    [DllImport("dwmapi.dll")] static extern int DwmSetWindowAttribute(IntPtr h, int attr, ref int val, int size);
    [DllImport("user32.dll")] public static extern bool SetWindowDisplayAffinity(IntPtr h, uint a);

    public static bool Dwm(IntPtr h, int attr, int val)
    {
        try { return DwmSetWindowAttribute(h, attr, ref val, 4) == 0; }
        catch (DllNotFoundException) { return false; }
        catch (EntryPointNotFoundException) { return false; }
    }
    // Windows 11 fonts, or their Windows 10 versions.
    static Font First(float size, params string[] names)
    {
        foreach (string n in names) { Font f = new Font(n, size); if (f.Name == n) return f; f.Dispose(); }
        return new Font(SystemFonts.MessageBoxFont.FontFamily, size);
    }
    public static Font Ui(float size) { return First(size, "Segoe UI Variable Text", "Segoe UI"); }
    public static Font Strong(float size) { return First(size, "Segoe UI Variable Text Semibold", "Segoe UI Semibold"); }
    public static Font Icons(float size) { return First(size, "Segoe Fluent Icons", "Segoe MDL2 Assets"); }

    public static GraphicsPath Round(Rectangle r, int radius)
    {
        int d = radius * 2; GraphicsPath p = new GraphicsPath();
        p.AddArc(r.X, r.Y, d, d, 180, 90); p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
        p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90); p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
        p.CloseFigure(); return p;
    }
}

// One line of text. A normal label shows cut-off text in a tooltip, a window of its own that viewers would see.
class Line : Label
{
    public bool AtRight;
    public Line() { BackColor = Look.Ground; AutoSize = false; UseMnemonic = false; }
    protected override void OnPaint(PaintEventArgs e)
    {
        TextRenderer.DrawText(e.Graphics, Text, Font, ClientRectangle, ForeColor, TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine
            | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis | (AtRight ? TextFormatFlags.Right : 0));
    }
}

class IconButton : Button
{
    public string Tip; public bool Filled; bool over, down;
    public IconButton() { SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true); }
    protected override void OnMouseEnter(EventArgs e) { over = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { over = down = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnMouseDown(MouseEventArgs e) { down = true; Invalidate(); base.OnMouseDown(e); }
    protected override void OnMouseUp(MouseEventArgs e) { down = false; Invalidate(); base.OnMouseUp(e); }
    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics; g.Clear(Look.Ground); g.SmoothingMode = SmoothingMode.AntiAlias;
        Rectangle r = new Rectangle(1, 1, Width - 3, Height - 3);
        using (GraphicsPath p = Look.Round(r, Height / 8))
        {
            if (down || over || Filled) using (Brush b = new SolidBrush(down || (over && Filled) ? Look.Press : Look.Field)) g.FillPath(b, p);
            if (Focused) using (Pen n = new Pen(Look.Ink, Math.Max(1.5f, Height / 20f))) g.DrawPath(n, p);
        }
        TextRenderer.DrawText(g, Text, Font, ClientRectangle, over || Filled || Focused ? Look.Ink : Look.Soft,
            TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
    }
}

// The box you type in, with a hint while it is empty.
class InputBox : TextBox
{
    public string Hint = ""; bool empty = true;
    protected override void OnTextChanged(EventArgs e) { if (empty != (TextLength == 0)) { empty = !empty; Invalidate(); } base.OnTextChanged(e); }
    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        if (m.Msg != 0xF || TextLength > 0) return;
        using (Graphics g = Graphics.FromHwnd(Handle))
            TextRenderer.DrawText(g, Hint, Font, new Rectangle(Font.Height / 6, 0, Width, Height), Look.Soft, TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine);
    }
}

// The name of a button, shown beside it. Not the Windows tooltip: this one is kept out of captures, or not shown at all.
class TipWindow : Form
{
    bool hidden;
    public TipWindow()
    {
        FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = true; StartPosition = FormStartPosition.Manual;
        AutoScaleMode = AutoScaleMode.None; BackColor = Look.Press; ForeColor = Look.Ink; Font = Look.Ui(9f);
    }
    protected override bool ShowWithoutActivation { get { return true; } }
    protected override CreateParams CreateParams { get { CreateParams p = base.CreateParams; p.ExStyle |= 0x08000080; return p; } }    // never takes the keyboard
    protected override void OnHandleCreated(EventArgs e) { base.OnHandleCreated(e); hidden = Look.SetWindowDisplayAffinity(Handle, 0x11); Look.Dwm(Handle, 33, 3); }
    public void Near(Control c, string text)
    {
        IntPtr h = Handle; if (!hidden) return;
        Text = text; Size t = TextRenderer.MeasureText(text, Font); Size = new Size(t.Width + t.Height / 2, t.Height * 8 / 5);
        Rectangle b = c.RectangleToScreen(c.ClientRectangle), a = Screen.FromControl(c).WorkingArea;
        int y = b.Bottom + 4; if (y + Height > a.Bottom) y = b.Top - Height - 4;
        Location = new Point(Math.Max(a.Left, Math.Min(b.Left + (b.Width - Width) / 2, a.Right - Width)), y);
        Show(); Invalidate();
    }
    protected override void OnPaint(PaintEventArgs e)
    { TextRenderer.DrawText(e.Graphics, Text, Font, ClientRectangle, ForeColor, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix); }
}

class MenuColors : ProfessionalColorTable
{
    public MenuColors() { UseSystemColors = false; }
    public override Color ToolStripDropDownBackground { get { return Look.Field; } }
    public override Color ImageMarginGradientBegin { get { return Look.Field; } }
    public override Color ImageMarginGradientMiddle { get { return Look.Field; } }
    public override Color ImageMarginGradientEnd { get { return Look.Field; } }
    public override Color MenuBorder { get { return Look.Press; } }
    public override Color MenuItemBorder { get { return Look.Press; } }
    public override Color MenuItemSelected { get { return Look.Press; } }
    public override Color MenuItemSelectedGradientBegin { get { return Look.Press; } }
    public override Color MenuItemSelectedGradientEnd { get { return Look.Press; } }
    public override Color SeparatorDark { get { return Look.Press; } }
    public override Color SeparatorLight { get { return Look.Field; } }
}

public class Aside : Form
{
    const uint EXCLUDE = 0x11;
    const int WM_HOTKEY = 0x312, HK = 1;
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
    [DllImport("user32.dll", EntryPoint = "SendMessageW")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, out IntPtr l);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] static extern uint ExtractIconEx(string file, int index, out IntPtr large, out IntPtr small, uint n);

    static uint wakeMsg;
    readonly float k;                       // display scale: 1 at 100 percent, 1.25 at 125 percent
    readonly string dir;
    readonly Font strong = Look.Strong(10.5f);
    InputBox input;
    RichTextBox hist;
    Line eye, status, where, hint;
    IconButton toggle;
    List<IconButton> buttons = new List<IconButton>();
    TipWindow tip = new TipWindow();
    Control tipFor;
    Rectangle field;                        // the box around the text you type
    NotifyIcon tray;
    ContextMenuStrip menu, past;
    System.Windows.Forms.Timer autosave, tipSoon, checkSoon;
    IntPtr back;                            // the window to return to
    string path, disk = "", loaded = "", message = "", keyName = "";
    string draft = "";                      // what draft.txt holds: the unsent text, kept in case of a crash
    int tall;                               // window height with the notes showing
    bool open, wide, picking, filling, quitting, warned, asked, border;
    bool pinned;                            // an earlier meeting was opened by hand: stay in it until the window is hidden
    int checkedState;                       // 0 not checked, 1 hidden, 2 visible

    int S(int n) { return (int)Math.Round(n * k); }

    public Aside()
    {
        using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f;
        dir = Settings.Get("folder", Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Aside"));
        Text = "Aside"; FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = true;
        StartPosition = FormStartPosition.Manual; AutoScaleMode = AutoScaleMode.None; BackColor = Look.Ground; ForeColor = Look.Ink; KeyPreview = true;
        Font = Look.Ui(9f);
        MaximizeBox = false; DoubleBuffered = true;
        input = new InputBox(); input.Hint = "Type a note, then press Enter"; input.AcceptsReturn = true; input.BackColor = Look.Field;
        hist = new RichTextBox(); hist.DetectUrls = false; hist.BackColor = Look.Ground; hist.ScrollBars = RichTextBoxScrollBars.Vertical;
        hist.HandleCreated += delegate { SetWindowTheme(hist.Handle, "DarkMode_Explorer", null); };      // dark scroll bar
        foreach (TextBoxBase t in new TextBoxBase[] { input, hist })
        {
            t.Multiline = true; t.BorderStyle = BorderStyle.None; t.ForeColor = Look.Ink; t.Font = Look.Ui(10.5f); t.WordWrap = true; t.MaxLength = 0;
            t.ContextMenu = new ContextMenu();  // the standard right-click menu is a separate window that viewers would see
            Controls.Add(t);
        }
        input.AccessibleName = "New note"; hist.AccessibleName = "Notes so far";
        input.GotFocus += delegate { Invalidate(); }; input.LostFocus += delegate { Invalidate(); };
        Icon_("\uE710", "New meeting (Ctrl+N)", delegate { NewMeeting(); }).Filled = true;
        Icon_("\uE81C", "Previous meetings (Ctrl+O)", delegate { Previous(); });
        Icon_("\uE8C8", "Copy tidy notes (Ctrl+Shift+C)", delegate { CopyTidy(); });
        Icon_("\uE8B7", "Open folder", delegate { OpenFolder(); });
        toggle = Icon_("", "", delegate { Wide(!wide); });
        eye = Text_(); eye.Font = Look.Icons(11f); status = Text_(); where = Text_(); hint = Text_(); hint.AtRight = true;
        foreach (Control c in new Control[] { this, eye, status, where, hint }) c.MouseDown += Drag;
        tipSoon = new System.Windows.Forms.Timer(); tipSoon.Interval = 500;
        tipSoon.Tick += delegate { tipSoon.Stop(); if (tipFor != null && open) tip.Near(tipFor, ((IconButton)tipFor).Tip); };
        checkSoon = new System.Windows.Forms.Timer(); checkSoon.Interval = 400;
        checkSoon.Tick += delegate { checkSoon.Stop(); if (open) Checked(); };
        wide = Settings.Get("notes", "shown") == "shown";
        try { draft = Notes.Read(DraftFile); input.Text = draft; Direction(input); input.Select(input.TextLength, 0); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        autosave = new System.Windows.Forms.Timer(); autosave.Interval = 1000;
        autosave.Tick += delegate { SaveAll(); };
        input.TextChanged += delegate { Direction(input); if (message != "") { message = ""; Status(); } autosave.Start(); };
        hist.TextChanged += delegate { if (!filling) { autosave.Start(); Paint_(hist.SelectionStart, hist.SelectionStart); } };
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

    Line Text_()
    {
        Line l = new Line(); l.ForeColor = Look.Soft; Controls.Add(l); return l;
    }
    IconButton Icon_(string glyph, string name, MethodInvoker go)
    {
        IconButton b = new IconButton(); b.Text = glyph; b.Font = Look.Icons(12f); Named(b, name);
        b.Click += delegate { TipOff(); input.Focus(); go(); };
        b.MouseEnter += delegate { tipFor = b; tipSoon.Start(); }; b.MouseLeave += delegate { TipOff(); };
        b.GotFocus += delegate { if (MouseButtons == MouseButtons.None) { tipFor = b; tipSoon.Start(); } }; b.LostFocus += delegate { TipOff(); };
        Controls.Add(b); buttons.Add(b); return b;
    }
    static void Named(IconButton b, string name) { b.Tip = name; int i = name.IndexOf(" ("); b.AccessibleName = i < 0 ? name : name.Substring(0, i); }
    void TipOff() { tipSoon.Stop(); tipFor = null; tip.Hide(); }

    protected override CreateParams CreateParams
    { get { CreateParams p = base.CreateParams; p.ExStyle |= 0x80; return p; } }  // no Alt+Tab entry. No CS_DROPSHADOW: that shadow is a window of its own, which viewers would see

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        Look.SetWindowDisplayAffinity(Handle, EXCLUDE);      // before the window is ever shown
        Look.Dwm(Handle, 33, 2);        // round corners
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
        if (!Hidden_()) Look.SetWindowDisplayAffinity(Handle, EXCLUDE);
        if (!open)
        {
            open = true; message = "";
            Look.Dwm(Handle, 13, 1);    // cloaked: nothing shows until everything is drawn
            try
            {
                Reload(); Fit(); Visible = true; ToEnd(); Status();
                Refresh(); foreach (Control c in Controls) c.Refresh();
            }
            finally { Look.Dwm(Handle, 13, 0); }
        }
        Activate(); SetForegroundWindow(Handle); input.Focus();
        Status();
    }
    void Close_()
    {
        bool front = ContainsFocus;
        TipOff(); SaveAll(); picking = false; pinned = false; open = false; Visible = false;
        if (front && back != IntPtr.Zero) SetForegroundWindow(back);     // typing goes back to what you were presenting
    }

    // ---------- layout: only you move or resize the window. Typing and saving never do. ----------
    int InputHeight { get { return input.Font.Height * 3 + S(2); } }
    int Small { get { return S(12) + InputHeight + S(16) + S(36); } }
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
        MinimumSize = new Size(S(420), wide ? SmallestTall : Small);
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
        MinimumSize = new Size(S(420), on ? SmallestTall : Small);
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
        if (hint == null) return;
        int w = ClientSize.Width, foot = ClientSize.Height - S(36), b = S(32), x = w - S(12) - b;
        SuspendLayout();
        field = new Rectangle(S(12), foot - InputHeight - S(16), w - S(24), InputHeight + S(16));
        input.Bounds = new Rectangle(field.X + S(12), field.Y + S(8), field.Width - S(24), InputHeight);
        for (int i = buttons.Count - 1; i >= 0; i--, x -= b + S(4)) { buttons[i].Visible = wide || buttons[i] == toggle; buttons[i].Bounds = new Rectangle(x, wide ? S(9) : foot + S(2), b, b); }
        hist.Visible = wide;
        if (wide) hist.Bounds = new Rectangle(S(16), S(50), w - S(22), Math.Max(0, field.Y - S(60)));
        eye.Bounds = new Rectangle(S(16), foot, S(20), S(36)); status.Bounds = new Rectangle(S(40), foot, S(150), S(36));
        int left = S(196), right = wide ? w - S(16) : w - S(52);
        where.Font = wide ? strong : Font; where.ForeColor = wide ? Look.Ink : Look.Soft;
        where.Bounds = wide ? new Rectangle(S(16), S(9), Math.Max(0, x + b - S(20)), b) : new Rectangle(left, foot, (right - left) / 2, S(36));
        if (!wide) left = where.Right + S(8);
        hint.Bounds = new Rectangle(left, foot, right - left, S(36));
        ResumeLayout();
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e); Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
        Rectangle r = field; r.Width--; r.Height--;
        using (GraphicsPath p = Look.Round(r, S(4)))
        {
            using (Brush b = new SolidBrush(Look.Field)) g.FillPath(b, p);
            using (Pen n = new Pen(Look.Outline)) g.DrawPath(n, p);
            g.SmoothingMode = SmoothingMode.None;       // or the line blends into the outline
            if (input.Focused) using (Brush b = new SolidBrush(Look.Safe)) g.FillRectangle(b, field.X + S(2), field.Bottom - S(2), field.Width - S(4), S(2));
        }
        if (!border) using (Pen n = new Pen(Hidden_() ? Look.Press : Look.Bad)) g.DrawRectangle(n, 0, 0, Width - 1, Height - 1);     // Windows 10
    }
    void Status()
    {
        bool safe = Hidden_();
        border = Look.Dwm(Handle, 34, ColorTranslator.ToWin32(safe ? Look.Press : Look.Bad));
        eye.Text = safe ? "\uED1A" : "\uE7BA"; eye.ForeColor = safe ? Look.Safe : Look.Bad;
        status.Text = safe ? "Hidden from viewers" : "VIEWERS CAN SEE THIS"; status.ForeColor = safe ? Look.Soft : Look.Bad;
        where.Text = path == null ? "New meeting" : pinned ? Notes.Label(path) + ", " + Notes.When(path) : Title(hist.Text);
        toggle.Text = wide ? "\uE70D" : "\uE70E"; Named(toggle, wide ? "Hide notes (Ctrl+M)" : "Show notes (Ctrl+M)");
        bool idle = message == "" && !picking;
        hint.ForeColor = idle && ContainsFocus || message.StartsWith("Saved") ? Look.Soft : Look.Warn;
        hint.Text = picking ? "Press the new shortcut, or Esc" : !idle ? message : ContainsFocus ? "Esc hides" : "Click here to type";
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
    void ToEnd() { hist.Select(hist.TextLength, 0); SendMessage(hist.Handle, 0x115, (IntPtr)7, IntPtr.Zero); }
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
        all = Lines(all); string was = Body; int at = 0; filling = true;
        if (was != "" && all.StartsWith(was, StringComparison.Ordinal)) { at = hist.TextLength; if (all.Length > was.Length) hist.AppendText(all.Substring(was.Length)); }   // no flicker
        else hist.Text = all;
        hist.ClearUndo(); filling = false;
        disk = all; loaded = Body; Paint_(at, hist.TextLength);
    }
    string Body { get { return Lines(hist.Text); } }      // the notes box ends its lines with \n, files with \r\n

    // Colours only: dims the times, marks to-dos and questions, and lines up long notes. The text is never changed.
    // It goes through the box's own object model, which moves neither the cursor nor the scroll position.
    static readonly Regex Mark = new Regex(@"^- (?<m>\[[ x]\] |\(\?\) )?(?<t>\d\d:\d\d )?", RegexOptions.CultureInvariant);
    void Paint_(int from, int to)
    {
        const BindingFlags Call = BindingFlags.InvokeMethod, Get = BindingFlags.GetProperty, Put = BindingFlags.SetProperty;
        string s = hist.Text; object doc = null; filling = true;
        try
        {
            IntPtr p; SendMessage(hist.Handle, 0x43C, IntPtr.Zero, out p);
            if (p == IntPtr.Zero) return;
            try { doc = Marshal.GetObjectForIUnknown(p); } finally { Marshal.Release(p); }
            Com(doc, "Undo", Call, -9999995); Com(doc, "Freeze", Call);       // Ctrl+Z must undo typing, not colours
            while (from > 0 && (s[from - 1] != '\n' || string.CompareOrdinal(s, from, "  ", 0, 2) == 0)) from--;     // back to where the note starts
            float gap = Points("  "), usual = Points("- 00:00 "), hang = 0;
            object all = Com(doc, "Range", Call, from, Math.Max(from, Math.Min(to, s.Length)));        // what most lines share, set once
            Com(Com(all, "Font", Get), "ForeColor", Put, ColorTranslator.ToWin32(Look.Ink));
            object paras = Com(all, "Para", Get); Com(paras, "SpaceAfter", Put, 3f); Com(paras, "SetIndents", Call, -usual, usual, 0f);
            while (from <= to && from < s.Length)
            {
                int end = s.IndexOf('\n', from); if (end < 0) end = s.Length;
                string l = s.Substring(from, end - from); Match m = Mark.Match(l); Group g = m.Groups["m"];
                bool more = l.StartsWith("  "), plain = m.Success && !g.Success && m.Groups["t"].Success;
                if (!more) hang = plain ? usual : m.Success ? Points(m.Value) : 0;
                if (!plain) Com(Com(Com(doc, "Range", Call, from, end), "Para", Get), "SetIndents", Call, more ? -Math.Min(gap, hang) : -hang, hang, 0f);     // first line, relative to the rest
                bool soft = l.StartsWith("#") || (!more && hang == 0 && from < 200);
                Tint(doc, from, soft || to < end ? end : from + m.Length, soft || m.Success ? Look.Soft : Look.Ink);
                if (!soft && to < end) Tint(doc, from + m.Length, end, Look.Ink);        // the line being typed in: "to" is the cursor
                if (g.Success && g.Value != "[x] ") Tint(doc, from, from + 2 + g.Length, g.Value[0] == '[' ? Look.Safe : Look.Warn);
                from = end + 1;
            }
        }
        catch (Exception x) { paintError = x; }        // the notes are complete without colours
        finally
        {
            if (doc != null) try { Com(doc, "Unfreeze", Call); Com(doc, "Undo", Call, -9999994); } catch (Exception x) { paintError = x; }
            filling = false;
        }
    }
    static void Tint(object doc, int from, int to, Color c)
    { if (to > from) Com(Com(Com(doc, "Range", BindingFlags.InvokeMethod, from, to), "Font", BindingFlags.GetProperty), "ForeColor", BindingFlags.SetProperty, ColorTranslator.ToWin32(c)); }
    Exception paintError;
    float Points(string s) { return (Wide_(s + "|") - Wide_("|")) * 72f / (96f * k); }        // measuring adds a margin, which cancels out
    int Wide_(string s) { return TextRenderer.MeasureText(s, hist.Font, Size.Empty, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix).Width; }
    static object Com(object o, string name, BindingFlags how, params object[] a) { return o.GetType().InvokeMember(name, how, null, o, a, CultureInfo.InvariantCulture); }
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
        string all = Body;
        if (path == null || all == loaded) return true;
        try
        {
            // If another program changed the file meanwhile, keep both versions.
            if (File.Exists(path) && Lines(Notes.Read(path)) != disk)
                File.Copy(path, Path.ChangeExtension(path, null) + " (other version " + DateTime.Now.ToString("HH-mm-ss") + ").txt", true);
            Notes.Write(path, all); disk = loaded = all; message = "";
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
            ToolStripMenuItem i = new ToolStripMenuItem(Notes.Label(f).Replace("&", "&&"));
            i.ShortcutKeyDisplayString = Notes.When(f); i.Tag = p; i.AutoToolTip = false; i.Padding = new Padding(0, S(3), 0, S(3));
            if (p == path) { i.Font = Look.Strong(9f); i.AccessibleName = Notes.Label(f) + ", open now"; }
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
        past.Show(this, wide ? new Point(buttons[1].Left, buttons[1].Bottom + S(4)) : new Point(S(12), 0));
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
        TextBoxBase t = hist.Focused ? (TextBoxBase)hist : input;
        if (key == Keys.Escape) { Close_(); return true; }
        if (key == (Keys.Control | Keys.A)) { t.SelectAll(); return true; }
        if (key == (Keys.Control | Keys.S)) { if (SaveAll()) { message = "Saved"; Status(); } return true; }
        if (key == (Keys.Control | Keys.N)) { NewMeeting(); return true; }
        if (key == (Keys.Control | Keys.O)) { Previous(); return true; }
        if (key == (Keys.Control | Keys.M)) { Wide(!wide); return true; }
        if (key == (Keys.Control | Keys.Shift | Keys.C)) { CopyTidy(); return true; }
        if (key == (Keys.Control | Keys.Back)) { WordBack(t); return true; }
        if (hist.Focused && NotesKey(key)) return true;
        if (!hist.Focused && !(ActiveControl is IconButton))
        {
            if (key == Keys.Enter) { Save(false); return true; }
            if (key == (Keys.Control | Keys.Enter)) { Save(true); return true; }
        }
        return base.ProcessCmdKey(ref m, key);
    }
    // The notes are plain text: no colours on the clipboard, no pasted pictures, no formatting shortcuts.
    bool NotesKey(Keys key)
    {
        bool cut = key == (Keys.Control | Keys.X) || key == (Keys.Shift | Keys.Delete);
        if (cut || key == (Keys.Control | Keys.C) || key == (Keys.Control | Keys.Insert))
        {
            if (hist.SelectionLength == 0) return true;
            try { Clipboard.SetText(Lines(hist.SelectedText)); } catch (ExternalException x) { Failed("Not copied", x); return true; }
            if (cut) hist.SelectedText = "";
            return true;
        }
        if (key == (Keys.Control | Keys.V) || key == (Keys.Shift | Keys.Insert))
        {
            int at = hist.SelectionStart;
            try { if (Clipboard.ContainsText()) hist.Paste(DataFormats.GetFormat(DataFormats.UnicodeText)); } catch (ExternalException x) { Failed("Not pasted", x); }
            Paint_(at, hist.SelectionStart); return true;
        }
        return (key & Keys.Control) != 0 && Array.IndexOf(new Keys[] { Keys.E, Keys.L, Keys.R, Keys.J, Keys.I, Keys.D1, Keys.D2, Keys.D5 }, key & Keys.KeyCode) >= 0 && (key & Keys.Alt) == 0;
    }
    static void WordBack(TextBoxBase t)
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
    // Takes a real screenshot and looks for the window's own two colours where it has no text. Nothing on screen changes.
    public void Check(bool byHand)
    {
        asked = byHand; checkedState = 0; Open();
        checkSoon.Stop(); checkSoon.Start();        // give Windows time to show the window first
    }
    void Checked()
    {
        try
        {
            bool seen = Seen(); uint a; bool ok = !seen && GetWindowDisplayAffinity(Handle, out a) && a == EXCLUDE;
            checkedState = seen ? 2 : 1;
            Settings.Set("checked", ok ? "hidden" : "visible");
            if (!ok) message = "Checked: it shows. Don't use it"; else if (asked) message = "Checked: not in a screenshot";
        }
        catch (Exception x) { message = "Check did not run: " + x.Message; }
        Status();
    }
    bool Seen()
    {
        int hits = 0, all = 0;
        using (Bitmap b = new Bitmap(Width, Height))
        {
            using (Graphics g = Graphics.FromImage(b)) g.CopyFromScreen(Location, Point.Empty, Size);
            for (int y = field.Y + S(8); y < field.Bottom - S(8); y += 2)
            {
                all += 2;
                if (Near(b.GetPixel(S(6), y), Look.Ground)) hits++;
                if (Near(b.GetPixel(field.X + S(6), y), Look.Field)) hits++;
            }
        }
        return hits * 4 > all * 3;      // both colours, side by side: one alone could be the window behind
    }
    static bool Near(Color a, Color b) { return Math.Abs(a.R - b.R) < 6 && Math.Abs(a.G - b.G) < 6 && Math.Abs(a.B - b.B) < 6; }

    // ---------- icon near the clock ----------
    void Tray()
    {
        menu = Menu_();
        Item("Open Aside", delegate { Open(); });
        Item("Open notes folder", delegate { OpenFolder(); });
        menu.Items.Add(new ToolStripSeparator());
        Item("Check that it is hidden", delegate { Check(true); });
        Item("Change the shortcut", delegate { Open(); UnregisterHotKey(Handle, HK); picking = true; Status(); });
        ToolStripMenuItem auto = Item("Start with Windows", null);
        auto.Click += delegate { Autostart(!Autostart(null)); };
        menu.Opening += delegate { auto.Text = Autostart(null) ? "Stop starting with Windows" : "Start with Windows"; };
        menu.Items.Add(new ToolStripSeparator());
        Item("Quit", delegate { Quit(); });
        tray = new NotifyIcon(); tray.Icon = OwnIcon(); tray.Text = "Aside"; tray.ContextMenuStrip = menu; tray.Visible = true;
        tray.MouseClick += delegate(object s, MouseEventArgs e) { if (e.Button == MouseButtons.Left) Open(); };
    }
    static ContextMenuStrip Menu_()     // kept out of screen captures, like the window
    {
        ContextMenuStrip m = new ContextMenuStrip(); m.DropShadowEnabled = false; m.ShowImageMargin = false; m.ShowItemToolTips = false;
        ToolStripProfessionalRenderer look = new ToolStripProfessionalRenderer(new MenuColors()); look.RoundedEdges = false;
        m.Renderer = look; m.BackColor = Look.Field; m.ForeColor = Look.Ink; m.Font = Look.Ui(9f);
        m.HandleCreated += delegate { Look.SetWindowDisplayAffinity(m.Handle, EXCLUDE); Look.Dwm(m.Handle, 33, 3); };
        return m;
    }
    void Quit()
    {
        if (!SaveAll() && !warned) { warned = true; string why = message; Open(); message = "Quit again to lose this. " + why; Status(); return; }
        quitting = true; tray.Visible = false; Application.Exit();
    }
    ToolStripMenuItem Item(string t, EventHandler go)
    { ToolStripMenuItem i = new ToolStripMenuItem(t); i.Padding = new Padding(0, S(3), 0, S(3)); if (go != null) i.Click += go; menu.Items.Add(i); return i; }
    static bool Autostart(bool? on)
    {
        using (Microsoft.Win32.RegistryKey r = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run"))
        {
            if (on == true) r.SetValue("Aside", "\"" + Application.ExecutablePath + "\" /quiet");
            if (on == false) r.DeleteValue("Aside", false);
            return r.GetValue("Aside") != null;
        }
    }
    static Icon OwnIcon()       // the one in Aside.exe, at the small size
    {
        IntPtr large, small; ExtractIconEx(Application.ExecutablePath, 0, out large, out small, 1);
        return small == IntPtr.Zero ? SystemIcons.Application : Icon.FromHandle(small);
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
                System.Windows.Forms.Timer t = new System.Windows.Forms.Timer(); t.Interval = 1;
                t.Tick += delegate { t.Stop(); a.Check(false); }; t.Start();
            }
            Application.Run(a);
        }
    }
}
