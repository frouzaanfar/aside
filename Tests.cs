// Drives the real window key by key, in temporary folders. Your notes and settings are not touched.
// The parts run side by side on invisible desktops, except for two seconds at the start. In this folder (PowerShell):
//   & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /main:Tests /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /out:"$env:TEMP\MinutemothTests.exe" Minutemoth.cs Tests.cs; & "$env:TEMP\MinutemothTests.exe"
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

static class Tests
{
    const BindingFlags F = BindingFlags.NonPublic | BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static;
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] static extern bool GetWindowDisplayAffinity(IntPtr h, out uint a);
    [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, IntPtr l);
    delegate bool EachWindow(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumThreadWindows(uint thread, EachWindow f, IntPtr l);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern IntPtr GetWindow(IntPtr h, uint how);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] static extern IntPtr GetFocus();
    [DllImport("user32.dll")] static extern bool SetKeyboardState(byte[] s);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, int m, IntPtr w, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern short VkKeyScan(char c);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern IntPtr CreateDesktop(string name, IntPtr a, IntPtr b, int flags, int access, IntPtr sec);
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct Startup
    { public int cb; public string r, desktop, title; public int x, y, w, h, cw, ch, fill, flags; public short show, r2; public IntPtr r3, i, o, e; }
    [StructLayout(LayoutKind.Sequential)] struct Info { public IntPtr process, thread; public int pid, tid; }
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] static extern bool CreateProcess(string app, StringBuilder cmd, IntPtr a, IntPtr b, bool inherit, int flags, IntPtr env, string dir, ref Startup s, out Info i);
    static Minutemoth a; static int failed, count; static string notes;

    static object Get(string n) { return typeof(Minutemoth).GetField(n, F).GetValue(a); }
    static void Set(string n, object v) { typeof(Minutemoth).GetField(n, F).SetValue(a, v); }
    static object Do(string n, params object[] p) { return typeof(Minutemoth).GetMethod(n, F).Invoke(a, p); }
    static TextBox Input { get { return (TextBox)Get("input"); } }
    static RichTextBox Hist { get { return (RichTextBox)Get("hist"); } }
    static string Body { get { return (string)typeof(Minutemoth).GetProperty("Body", F).GetValue(a, null); } }
    static Color At(int i) { Hist.Select(i, 1); return Hist.SelectionColor; }
    static string Now { get { return File.ReadAllText((string)Get("path")); } }
    static int Files { get { return Directory.Exists(notes) ? Directory.GetFiles(notes, "*.md").Length : 0; } }

    static void Pump(int ms) { DateTime e = DateTime.Now.AddMilliseconds(ms); while (DateTime.Now < e) { Application.DoEvents(); Thread.Sleep(5); } }
    // ^ Ctrl, + Shift, % Alt, {ENTER} {ESC} {F4}. Keys go through the program's own message loop, as typed ones do.
    static void Keys_(string s)
    {
        byte mod = 0;
        for (int i = 0; i < s.Length; i++)
        {
            char c = s[i]; int vk;
            if (c == '^') { mod |= 2; continue; } if (c == '+') { mod |= 1; continue; } if (c == '%') { mod |= 4; continue; }
            if (c == '{') { int e = s.IndexOf('}', i); vk = (int)(Keys)Enum.Parse(typeof(Keys), s.Substring(i + 1, e - i - 1).Replace("ESC", "Escape"), true); i = e; }
            else { short v = VkKeyScan(c); vk = v & 0xFF; mod |= (byte)(v >> 8); }
            IntPtr h = GetFocus();
            if (h == IntPtr.Zero) { Console.WriteLine("STOPPED: nothing has the keyboard before: " + s); Quit(2); }
            byte[] st = new byte[256]; if ((mod & 1) != 0) st[0x10] = 0x80; if ((mod & 2) != 0) st[0x11] = 0x80; if ((mod & 4) != 0) st[0x12] = 0x80;
            SetKeyboardState(st); bool sys = (mod & 4) != 0;
            PostMessage(h, sys ? 0x104 : 0x100, (IntPtr)vk, (IntPtr)(sys ? 0x20000001 : 1)); Application.DoEvents();
            SetKeyboardState(new byte[256]); mod = 0;
        }
        Pump(10);
    }
    static void Is(string what, bool ok)
    {
        count++; if (!ok) failed++; Console.WriteLine((ok ? "ok    " : "FAIL  ") + what);
        if (!ok && a != null) Console.WriteLine("      visible=" + a.Visible + " focused=" + a.ContainsFocus + " bounds=" + a.Bounds + " files=" + Files + " box='" + Input.Text + "' message='" + Get("message") + "' notes='" + (Body.Length > 300 ? Body.Substring(Hist.TextLength - 300) : Body) + "'");
    }
    static void Quit(int code) { if (a != null) ((NotifyIcon)Get("tray")).Visible = false; Environment.Exit(code); }
    static void New() { a = new Minutemoth(); IntPtr h = a.Handle; Do("Open"); Pump(200); }
    static void End() { ((NotifyIcon)Get("tray")).Visible = false; ((System.Windows.Forms.Timer)Get("autosave")).Stop(); Do("UnregisterHotKey", a.Handle, 1); a.Dispose(); }

    // Starts every part at once, each on a desktop of its own. "screen" needs the real one for about
    // two seconds, because it switches between programs and takes a screenshot.
    static int All()
    {
        string[] parts = { "notes", "look", "windows", "meetings", "disk", "settings", "screen" }; List<Process> run = new List<Process>(); int bad = 0;
        string logs = Path.Combine(Path.GetTempPath(), "minutemoth-log-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(logs);
        foreach (string p in parts)
        {
            Startup s = new Startup(); s.cb = Marshal.SizeOf(typeof(Startup)); Info i;
            if (p != "screen") { s.desktop = "MinutemothTest-" + p; CreateDesktop(s.desktop, IntPtr.Zero, IntPtr.Zero, 0, 0x10000000, IntPtr.Zero); }
            if (!CreateProcess(null, new StringBuilder("\"" + Application.ExecutablePath + "\" " + p + " \"" + Path.Combine(logs, p) + "\""), IntPtr.Zero, IntPtr.Zero, false, 0x08000000, IntPtr.Zero, null, ref s, out i)) { Console.WriteLine("could not start " + p); return 1; }
            run.Add(Process.GetProcessById(i.pid)); IntPtr keep = run[run.Count - 1].Handle;
        }
        for (int n = 0; n < parts.Length; n++)
        {
            bool done = run[n].WaitForExit(50000); if (!done) run[n].Kill();
            Console.WriteLine("== " + parts[n]); Console.Write(File.ReadAllText(Path.Combine(logs, parts[n])));
            if (!done || run[n].ExitCode != 0) { bad++; Console.WriteLine(done ? "part failed" : "part timed out"); }
        }
        Directory.Delete(logs, true); Console.WriteLine(bad == 0 ? "\nEverything passed" : "\n" + bad + " parts failed"); return bad;
    }

    [STAThread]
    static void Main(string[] args)
    {
        Application.EnableVisualStyles();
        if (args.Length == 0) { Environment.Exit(All()); }
        if (args[0] == "other") { Application.Run(new Form { Text = "Other app", Width = 300, Height = 200 }); return; }
        StreamWriter log = new StreamWriter(args[1]); log.AutoFlush = true; Console.SetOut(log);
        string root = Path.Combine(Path.GetTempPath(), "minutemoth-test-" + Guid.NewGuid().ToString("N"));
        notes = Path.Combine(root, "notes");
        typeof(Settings).GetField("Dir", F).SetValue(null, Path.Combine(root, "settings"));
        if (!((string)typeof(Minutemoth).GetProperty("DraftFile", F).GetValue(null, null)).StartsWith(root)) { Console.WriteLine("not isolated"); Environment.Exit(3); }
        Settings.Set("folder", notes);
        try { typeof(Tests).GetMethod("Part_" + args[0], F).Invoke(null, new object[] { root }); }
        catch (TargetInvocationException x) { Console.WriteLine("FAIL  " + x.InnerException); failed++; if (a != null) Console.WriteLine("      path=" + Get("path") + " message=" + Get("message") + " body=" + Body.Length + " files: " + string.Join(" | ", Array.ConvertAll(Directory.GetFiles(notes), delegate(string f) { return Path.GetFileName(f) + " " + new FileInfo(f).Length + " " + File.GetLastWriteTime(f).ToString("HH:mm:ss.fff"); }))); }
        if (a != null) { End(); a = null; }
        Directory.Delete(root, true);
        Console.WriteLine((count - failed) + " of " + count + " passed"); Environment.Exit(failed);
    }

    static void Part_notes(string root)
    {
        // ---- text rules
        DateTime t = new DateTime(2026, 1, 2, 9, 5, 0);
        string tidy = Notes.Tidy("# M & N\r\n2026\r\n\r\n- 09:05 plain <b>\r\n  second\r\n" + Notes.Format("! call", t) + Notes.Format("? why \u0645", t));
        Is("tidy puts to-dos first", tidy.IndexOf("To do") < tidy.IndexOf("Open questions") && tidy.IndexOf("Open questions") < tidy.IndexOf("## Notes"));
        string html = Notes.Html(tidy);
        Is("html is escaped, with bullets and line breaks", html.StartsWith("<h1>M &amp; N</h1>") && html.Contains("<li>09:05 plain &lt;b&gt;<br>second</li></ul>") && html.Contains("<li>\u2610 09:05 call</li>"));
        byte[] clip = Notes.ClipHtml(html); string head = Encoding.UTF8.GetString(clip);
        int from = int.Parse(head.Substring(head.IndexOf("StartFragment:") + 14, 8)), to = int.Parse(head.Substring(head.IndexOf("EndFragment:") + 12, 8));
        Is("clipboard byte positions are right", Encoding.UTF8.GetString(clip, from, to - from) == html && int.Parse(head.Substring(head.IndexOf("EndHTML:") + 8, 8)) == clip.Length);

        // ---- Enter and stability
        New(); Rectangle home = a.Bounds, box = Input.Bounds;
        Is("window is hidden from captures", (bool)Do("Hidden_"));
        Keys_("{ENTER}{ENTER}{ENTER}"); Is("Enter on an empty box does nothing", a.Visible && a.Bounds == home && Files == 0);
        bool still = true;
        for (int i = 0; i < 25; i++)
        {
            Keys_("point " + i + " some words"); if (i % 5 == 0) { Keys_("+{ENTER}more"); Keys_("+{ENTER}and more"); Keys_("+{ENTER}and a fourth line"); }
            still &= a.Visible && a.Bounds == home && Input.Bounds == box;
            Keys_("{ENTER}"); still &= a.Visible && a.Bounds == home && Input.Bounds == box && Input.Focused && Input.Text == "";
        }
        Is("25 notes: window, box and focus never moved", still);
        Is("all 25 are in one file, in order", Files == 1 && Now.Contains("point 0 some words\r\n  more\r\n  and more\r\n  and a fourth line") && Now.IndexOf("point 23 ") < Now.IndexOf("point 24 ") && Now == Body);
        Keys_("one{ENTER}two{ENTER}three{ENTER}"); Is("fast typing across Enter loses nothing", Now.Contains(" one\r\n") && Now.Contains(" two\r\n") && Now.Contains(" three\r\n"));
        Keys_("! call Dana{ENTER}? which budget{ENTER}"); Is("to-do and question marks", Now.Contains("- [ ] ") && Now.Contains("- (?) "));

        // ---- small and large
        int bottom = a.Bottom; int boxAt = a.Top + Input.Top;
        Keys_("draft^m"); Is("notes hidden, box stays in place, text kept", a.Bottom == bottom && a.Top + Input.Top == boxAt && !Hist.Visible && Input.Text == "draft");
        home = a.Bounds; Keys_("+{ENTER}b+{ENTER}c+{ENTER}d"); Is("small window does not grow", a.Bounds == home);
        Keys_("{ENTER}"); Is("Enter keeps the small window open", a.Visible && a.Bounds == home && Input.Focused && Now.Contains(" draft\r\n  b\r\n  c\r\n  d"));
        Keys_("^m"); Is("notes back, box stays in place", a.Bottom == bottom && a.Top + Input.Top == boxAt && Hist.Visible);

    }

    static void Part_look(string root)
    {
        New(); Keys_("plain{ENTER}! call Dana{ENTER}? which budget{ENTER}");
        string b = Hist.Text; int todo = b.IndexOf("- [ ]"), ask = b.IndexOf("- (?)");
        Is("colours work", Get("paintError") == null && At(todo + 2) == Look.Accent && At(ask + 2) == Look.Warn && At(b.IndexOf("- ")) == Look.Soft && At(b.IndexOf("call")) == Look.Ink);
        Is("colours leave the file alone", Now == Body && !(bool)Do("NotesKey", Keys.A));
        Hist.Select(b.IndexOf("plain") + 5, 0); Hist.Focus(); Keys_("ly"); Is("typing in the notes keeps the cursor", Hist.SelectionStart == b.IndexOf("plain") + 7 && Hist.SelectionLength == 0);
        Is("colours stay right while typing", At(Hist.Text.IndexOf("plainly")) == Look.Ink && At(Hist.Text.IndexOf("plainly") + 6) == Look.Ink && At(Hist.Text.IndexOf("plainly") - 3) == Look.Soft);
        Keys_("^z"); Is("Ctrl+Z takes back typing, not colours", !Hist.Text.Contains("plainly")); Keys_("^e"); Is("no formatting shortcuts", Hist.SelectionAlignment == HorizontalAlignment.Left);
        Pump(1200); string f = (string)Get("path"); File.WriteAllText(f, "# Odd\r\n\r\n- 09:00 tab\tsoft\vbreak nbsp\u00a0 emoji \ud83d\ude00 \u0633\u0644\u0627\u0645\r\n"); Do("Reload"); string before = File.ReadAllText(f);
        Hist.Select(Hist.TextLength, 0); Hist.Focus(); Keys_("- more"); Pump(1300);
        Is("unusual characters survive an edit, with no false conflict", Now == before.Replace("\v", "\r\n") + "- more" && Directory.GetFiles(notes, "*other version*").Length == 0);
        Input.Focus(); bool reached = false; List<IconButton> all = (List<IconButton>)Get("buttons");
        for (int i = 0; i < 8; i++) { Keys_("{TAB}"); reached |= a.ActiveControl == all[0]; }
        Is("Tab reaches the buttons", reached); foreach (IconButton x in all) if (x.AccessibleName == "" || x.Tip == "") reached = false; Is("every button has a name", reached);
        int files = Files; string left = Input.Text; Input.Text = "keep me"; all[5].Focus(); Keys_("{ENTER}"); Pump(100);
        Is("Enter on a button presses it and saves nothing", !Hist.Visible && Input.Text == "keep me" && Files == files && Input.Focused);
        all[5].Focus(); Pump(700); Form tip = (Form)Get("tip"); uint aff;
        Is("button names pop up, hidden from captures", tip.Visible && tip.Text == "Show notes (Ctrl+M)" && GetWindowDisplayAffinity(tip.Handle, out aff) && aff == 0x11);
        Input.Focus(); Pump(50); Is("and go away without taking the keyboard", !tip.Visible && Input.Focused);
        StringBuilder big = new StringBuilder("# Big\r\n\r\n"); for (int i = 0; i < 600; i++) big.Append("- 10:00 a line of notes number ").Append(i).Append("\r\n");
        File.WriteAllText(f, big.ToString()); Stopwatch w = Stopwatch.StartNew(); Do("Reload"); long open = w.ElapsedMilliseconds; w.Restart(); Do("Reload"); long same = w.ElapsedMilliseconds;
        Keys_("next{ENTER}"); w.Restart(); Hist.Focus(); Hist.Select(3000, 0); for (int i = 0; i < 10; i++) Do("Paint_", 3000, 3000); long key = w.ElapsedMilliseconds / 10;
        Is("600 notes: open " + open + " ms, reload " + same + " ms, each key " + key + " ms", open < 1500 && same < 100 && key < 25);
    }

    static Command Cmd(string id) { foreach (Command c in (List<Command>)Get("commands")) if (c.Id == id) return c; return null; }
    static string Give(string id, Keys k) { return (string)Do("Assign", Cmd(id), k); }
    static void Part_settings(string root)
    {
        // ---- Word files
        string text = "# R&D <plan>\r\n2026-01-02, 09:00\r\n\r\n- 09:05 plain  two spaces\ttab\r\n  second\r\n\u0020\u0020\r\n  ![](a%20b.png)\r\n- [ ] 09:06 call\r\n- [x] 09:07 done\r\n- (?) 09:08 why \ud83d\ude00\r\n- 09:09 \u0633\u0644\u0627\u0645 \u062f\u0646\u06cc\u0627\r\n\r\nfree text\r\n## Part\r\n- no time\r\n";
        string back = Docx.Text(new MemoryStream(Docx.Make(text))); Is("a Word file gives back exactly the same notes", back == text); if (back != text) Console.WriteLine(back);
        Settings.Set("format", "docx"); New(); Keys_("first{ENTER}! task{ENTER}"); string word = (string)Get("path");
        string before = Path.Combine(root, "before.docx"), docs = Path.Combine(root, "docs"); File.WriteAllBytes(before, Docx.Make(text));
        using (ZipArchive z = ZipFile.Open(before, ZipArchiveMode.Update))
            foreach (string part in new string[] { "docProps/app.xml", "word/document.xml" })
            {
                string xml; using (StreamReader r = new StreamReader(z.GetEntry(part).Open())) xml = r.ReadToEnd();
                z.GetEntry(part).Delete(); using (StreamWriter w = new StreamWriter(z.CreateEntry(part).Open())) w.Write(xml.Replace("Minutemoth", "Aside"));
            }
        Is("a Word file from Aside is still ours, with the same notes", Docx.Ours(before) && Notes.Read(before) == text);
        MethodInfo home = typeof(Settings).GetMethod("Home", F); Directory.CreateDirectory(Path.Combine(docs, "Aside"));
        Is("only people who used Aside keep its folder", ((string)home.Invoke(null, new object[] { docs, true })).EndsWith("Aside") && ((string)home.Invoke(null, new object[] { docs, false })).EndsWith("Minutemoth")
            && ((string)home.Invoke(null, new object[] { root, true })).EndsWith("Minutemoth"));
        Is("new meetings can be Word files", word.EndsWith(".docx") && Notes.Read(word) == Body && Body.Contains("- [ ] ") && Docx.Ours(word));
        Hist.Focus(); Hist.Select(Hist.TextLength, 0); Keys_("- typed{ENTER}- more"); Pump(1300);
        Is("editing the notes saves the Word file, with no false conflict", Notes.Read(word) == Body + "\r\n" && Directory.GetFiles(notes, "*other version*").Length == 0);
        Input.Focus(); using (System.IO.Compression.ZipArchive z = System.IO.Compression.ZipFile.Open(word, System.IO.Compression.ZipArchiveMode.Update)) { z.GetEntry("docProps/app.xml").Delete(); using (StreamWriter w = new StreamWriter(z.CreateEntry("docProps/app.xml").Open())) w.Write("<P><Application>Microsoft Office Word</Application></P>"); }
        Keys_("after Word{ENTER}"); Is("a file edited in Word is copied before Minutemoth changes it", Directory.GetFiles(notes, "*other version*.docx").Length == 1 && Notes.Read(word).Contains("after Word") && Docx.Ours(word));
        Settings.Set("format", "txt"); Keys_("# Plain{ENTER}x{ENTER}"); string txt = (string)Get("path");
        Is("and plain text", txt.EndsWith("Plain.txt") && File.ReadAllText(txt).StartsWith("Plain\r\n")); Settings.Set("format", "md"); Keys_("# Mark{ENTER}");
        Is("the list shows every kind, without the copies", Notes.All(notes).Length == 3 && ((string)Get("path")).EndsWith("Mark.md"));

        // ---- shortcuts
        Is("typing and editing keys are refused", Give("key-new", Keys.K) != null && Give("key-new", Keys.Shift | Keys.K) != null && Give("key-new", Keys.Control | Keys.C) != null && Give("key-new", Keys.Enter) != null && Give("key-new", Keys.Escape) != null && Give("key-new", Keys.Shift | Keys.Enter) != null && Give("shortcut", Keys.Control | Keys.C) != null && Give("shortcut", Keys.Control | Keys.K) != null);
        Is("a used one is refused by name", Give("key-new", Keys.Control | Keys.O).Contains("Previous meetings") && Cmd("key-new").Key == (Keys.Control | Keys.N));
        Is("a free one is accepted", Give("key-new", Keys.Control | Keys.K) == null); Keys_("^n"); bool old = Input.Text == ""; Keys_("^k"); Is("the new one works, the old one does not", old && Input.Text == "# "); Input.Clear();
        Is("button names follow", ((List<IconButton>)Get("buttons"))[0].Tip == "New meeting (Ctrl+K)");
        Is("Enter can be freed for new lines", Give("key-picture", Keys.Control | Keys.Shift | Keys.Enter) == null && Give("key-save", Keys.Control | Keys.Enter) == null); int files = Files;
        Keys_("a{ENTER}b"); bool line = Input.Text == "a\r\nb"; Keys_("^{ENTER}"); Is("and then Ctrl+Enter saves", line && Input.Text == "" && Now.Contains(" a\r\n  b") && ((InputBox)Input).Hint.EndsWith("Ctrl+Enter"));
        End(); New(); Is("the notes are back after a restart", Now == Body && Body.Contains("  b")); Is("they are remembered", Cmd("key-new").Key == (Keys.Control | Keys.K) && Cmd("key-save").Key == (Keys.Control | Keys.Enter));

        // ---- the window
        Keys_("^,"); Pump(300); Form win = (Form)Get("settings"); uint aff; Is("Ctrl+, opens Settings, hidden from captures", win != null && win.Visible && GetWindowDisplayAffinity(win.Handle, out aff) && aff == 0x11);
        ((List<Choice>)typeof(SettingsWindow).GetField("tabs", F).GetValue(win))[3].Checked = true; Pump(50);
        Dictionary<Command, TextButton> boxes = (Dictionary<Command, TextButton>)typeof(SettingsWindow).GetField("boxes", F).GetValue(win); TextButton box = boxes[Cmd("key-notes")]; Line note = (Line)typeof(SettingsWindow).GetField("note", F).GetValue(win);
        box.Focus(); Keys_("{ENTER}"); bool asked = box.Listening; Keys_("^o"); bool no = box.Listening && note.Text.Contains("Previous meetings"); Keys_("^j"); Is("a shortcut is changed by pressing it", asked && no && !box.Listening && box.Text == "Ctrl+J" && Cmd("key-notes").Key == (Keys.Control | Keys.J));
        foreach (string ask in new string[] { "Browse", "PickColour" })
        {
            int shown = 0, bare = 0; System.Windows.Forms.Timer look = new System.Windows.Forms.Timer(); look.Interval = 1200;
            look.Tick += delegate
            {
                look.Stop(); IntPtr dialog = IntPtr.Zero;
                EnumThreadWindows(GetCurrentThreadId(), delegate(IntPtr h, IntPtr l) { uint x; if (IsWindowVisible(h)) { shown++; if (!GetWindowDisplayAffinity(h, out x) || x != 0x11) bare++; if (h != a.Handle && h != win.Handle && GetWindow(h, 4) == win.Handle) dialog = h; } return true; }, IntPtr.Zero);
                PostMessage(dialog, 0x111, (IntPtr)2, IntPtr.Zero);
            };
            look.Start(); typeof(SettingsWindow).GetMethod(ask, F).Invoke(win, null); Is(ask + ": Windows' own dialog is hidden from captures too (" + shown + " windows)", shown >= 3 && bare == 0);
        }
        box.Focus(); Keys_("{ENTER}"); Keys_("{ESC}"); Is("Esc keeps the old one", !box.Listening && box.Text == "Ctrl+J" && win.Visible); Keys_("{ESC}"); Pump(50); Is("Esc again closes Settings", Get("settings") == null);
        Do("AssignAll"); Is("reset brings all back", Cmd("key-new").Key == (Keys.Control | Keys.N) && Cmd("key-save").Key == Keys.Enter && Settings.Get("key-notes", "") == "Ctrl+M");

        // ---- look
        foreach (string mode in new string[] { "light", "dark" })
        {
            double worst = 99; foreach (string c in new string[] { Look.Teal, "#5B9DFF", "#FB7185", "#F59E42", "#5CC26A", "#000000", "#FFFFFF", "#FFFF00", "#0000FF" })
            { Look.Set(mode, c); foreach (Color x in new Color[] { Look.Ink, Look.Soft, Look.Safe, Look.Warn, Look.Bad, Look.Accent }) worst = Math.Min(worst, Math.Min(Look.Contrast(x, Look.Ground), Look.Contrast(x, Look.Field))); }
            Is(mode + ": all text at least 4.5:1, in any color (" + worst.ToString("0.0") + ")", worst >= 4.5);
        }
        Rectangle was = a.Bounds; Settings.Set("theme", "light"); Do("Restyle"); Is("light mode reaches the whole window", a.BackColor == Look.Ground && Hist.BackColor == Look.Ground && Input.BackColor == Look.Field && !Look.Dark && a.Bounds == was && At(Hist.Text.Length - 3) == Look.Ink);
        Settings.Set("size", "large"); Do("Restyle"); Is("larger text", Input.Font.Size == 13f && Hist.Font.Size == 13f && a.Bottom == was.Bottom);

        // ---- folder, pause
        string other = Path.Combine(root, "elsewhere"), first = (string)Get("path"); Input.Focus(); Keys_("draft"); Is("a bad folder is refused", Do("Folder", Path.Combine(first, "sub")) != null && Settings.Get("folder", "") == notes && (string)Get("path") == first);
        Is("another folder", Do("Folder", other) == null && Get("path") == null && Body == "" && Input.Text == "draft"); Keys_("{ENTER}"); Is("new notes go there, old ones stay", ((string)Get("path")).StartsWith(other) && File.Exists(first));
        string here = (string)Get("path"); File.SetLastWriteTime(here, DateTime.Now.AddDays(-2)); Notes.GapMinutes = 0; Keys_("days later{ENTER}"); Is("no pause limit: stays in the same meeting", (string)Get("path") == here); Notes.GapMinutes = 90;
    }

    static void Part_windows(string root)
    {
        New(); Rectangle home;
        // ---- moving, resizing, hiding, coming back
        a.Bounds = new Rectangle(200, 150, 800, 500); Do("OnResizeEnd", EventArgs.Empty); home = a.Bounds;
        Keys_("after moving{ENTER}"); Is("typing after a move does not pull it back", a.Bounds == home);
        Is("edges resize, the middle does not", (int)Do("Edge", new Point(1, 1)) == 13 && (int)Do("Edge", new Point(799, 250)) == 11 && (int)Do("Edge", new Point(400, 250)) == 1);
        Point corner = a.PointToScreen(new Point(799, 499));
        Is("Windows sees the corner as a resize corner", (int)SendMessage(a.Handle, 0x84, IntPtr.Zero, (IntPtr)((corner.Y << 16) | (corner.X & 0xFFFF))) == 17);
        Keys_("half a thought{ESC}"); Is("Esc hides", !a.Visible);
        Do("Step"); Pump(150); Is("shortcut brings back the draft in the same place", a.Visible && a.Bounds == home && Input.Text == "half a thought" && Input.Focused);

        Pump(200); Do("Open"); Pump(150);

        // ---- interrupted: a new copy finds the draft and the place
        Pump(1200); string draft = Path.Combine(root, "settings", "draft.txt");
        Is("draft is on disk within about a second", File.ReadAllText(draft) == "half a thought");
        Hist.Focus(); Hist.Select(Hist.TextLength, 0); Keys_("typed in the notes"); Pump(1200);
        Is("edits in the notes are on disk without leaving", Now.EndsWith("typed in the notes"));
        End(); New();
        Is("after a restart: draft, notes, size and place are back", Input.Text == "half a thought" && Body.EndsWith("typed in the notes") && a.Bounds == home);
        Keys_("!"); Is("typing after a restart adds to the draft", Input.Text == "half a thought!");

    }

    static void Part_meetings(string root)
    {
        New(); Keys_("point 0 {ENTER}half a thought");
        string first = (string)Get("path");
        Keys_("^n"); Is("New meeting keeps the text in the box", Now.Contains(" half a thought\r\n") && Input.Text == "# ");
        Keys_("Budget: Q1/Q2{ENTER}"); string second = (string)Get("path");
        Is("new meeting with a title", second != first && second.EndsWith("Budget Q1 Q2.md") && Now.StartsWith("# Budget: Q1/Q2") && a.Visible);
        Keys_("^o"); Pump(250); ContextMenuStrip past = (ContextMenuStrip)Get("past"); uint aff;
        Is("previous meetings lists both, by title and date", past.Visible && past.Items.Count == 2 && (past.Items[0].Text == "Budget Q1 Q2" || past.Items[1].Text == "Budget Q1 Q2") && ((ToolStripMenuItem)past.Items[0]).ShortcutKeyDisplayString.StartsWith(DateTime.Now.ToString("d MMM", System.Globalization.CultureInfo.InvariantCulture)));
        Is("that list is hidden from captures too", GetWindowDisplayAffinity(past.Handle, out aff) && aff == 0x11);
        foreach (ToolStripItem i in past.Items) if ((string)i.Tag == first) { past.Close(); i.PerformClick(); break; }
        Pump(150); Is("opened the earlier one", (string)Get("path") == first && Body.Contains(" point 0\r\n"));
        File.SetLastWriteTime(first, DateTime.Now.AddDays(-3)); Keys_("late addition{ENTER}"); Is("a note goes into the meeting on screen", File.ReadAllText(first).Contains("late addition"));
        File.SetLastWriteTime(first, DateTime.Now.AddDays(-3)); Keys_("{ESC}"); Do("Open"); Pump(150); Is("reopening goes back to the recent meeting", (string)Get("path") == second);
        File.SetLastWriteTime(second, DateTime.Now.AddHours(-3)); Keys_("next day{ENTER}"); Is("a long gap starts a new file, with the window left open", Files == 3 && Now.Contains("next day"));
        Keys_("^n{ENTER}"); Is("New meeting without a title is a meeting, not a note '#'", Files == 4 && !Now.Contains(" #\r\n"));

    }

    static void Part_disk(string root)
    {
        New(); Keys_("start{ENTER}");
        string cur = (string)Get("path");
        using (FileStream l = new FileStream(cur, FileMode.Open, FileAccess.Read, FileShare.None))
        { Keys_("must survive{ENTER}"); Pump(300); Is("locked file: text stays in the box, with a message", a.Visible && Input.Text == "must survive" && ((string)Get("message")).StartsWith("Not saved")); }
        Keys_("{ENTER}"); Is("and saves once the file is free", Input.Text == "" && Now.Contains("must survive"));
        using (FileStream l = new FileStream(cur, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            Hist.Focus(); Hist.Select(Hist.TextLength, 0); Keys_("edited while locked"); Keys_("{ESC}"); Do("Open"); Pump(200);
            Is("locked file: edits survive hiding and reopening", Body.EndsWith("edited while locked"));
        }
        Pump(2500); Is("and are saved by themselves later", Now.EndsWith("edited while locked"));
        File.AppendAllText(cur, "\r\nfrom elsewhere\r\n"); Hist.Focus(); Hist.Select(Hist.TextLength, 0); Keys_("+{ENTER}mine"); Pump(1300);
        string[] kept = Directory.GetFiles(notes, "*other version*"); Is("changed by another program: both versions kept", kept.Length == 1 && File.ReadAllText(kept[0]).Contains("from elsewhere") && Now.EndsWith("mine"));

        // ---- long notes, off-screen, start menu, Alt+F4
        Hist.Text = "# Long\r\n" + new string('x', 40000); Hist.Select(Hist.TextLength, 0); Hist.Focus(); Keys_("yz"); Is("can still type after 32,767 characters", Body.EndsWith("xyz"));
        Input.Focus(); a.Location = new Point(-9000, -9000); Do("Close_"); Do("Open"); Pump(200); Is("an off-screen window comes back", Screen.PrimaryScreen.WorkingArea.Contains(a.Bounds));
        Keys_("%{F4}"); Is("Alt+F4 only hides", !a.Visible && !a.IsDisposed); Do("Open"); Pump(200);
        Do("StartMenu", root, Application.ExecutablePath); Do("StartMenu", root, @"C:\Windows\notepad.exe");
        object sh = Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell")), lnk = sh.GetType().InvokeMember("CreateShortcut", BindingFlags.InvokeMethod, null, sh, new object[] { Path.Combine(root, "Minutemoth.lnk") });
        Is("start menu entry follows the program", ((string)lnk.GetType().InvokeMember("TargetPath", BindingFlags.GetProperty, null, lnk, null)).EndsWith("notepad.exe", StringComparison.OrdinalIgnoreCase));

    }

    static void Part_screen(string root)
    {
        Settings.Set("shortcut", "Ctrl+Alt+Shift+F11"); New(); Is("the real shortcut is ours", (string)Get("keyName") == "Ctrl+Alt+Shift+F11"); Keys_("half a thought"); Rectangle home = a.Bounds;
        // ---- other windows
        ProcessStartInfo si = new ProcessStartInfo(Application.ExecutablePath, "other"); si.UseShellExecute = false;
        using (Process other = Process.Start(si))
        {
            while (other.MainWindowHandle == IntPtr.Zero) { Pump(50); other.Refresh(); }
            IntPtr w = other.MainWindowHandle; SetForegroundWindow(w); Pump(300);
            bool away = GetForegroundWindow() == w;
            Is("switched to another app, Minutemoth stays visible in place", away && a.Visible && a.Bounds == home);
            SendKeys.SendWait("^%+{F11}"); Pump(250); Is("shortcut returns to the text", a.ContainsFocus && a.Visible && Input.Text == "half a thought");
            SendKeys.SendWait("^%+{F11}"); Pump(250); Is("shortcut again hides, keyboard goes to the other app", !a.Visible && GetForegroundWindow() == w);
            SendKeys.SendWait("^%+{F11}"); Pump(250); other.Kill();
            Look.SetWindowDisplayAffinity(a.Handle, 0); Pump(300);
        Is("and the check does notice a window that shows", (bool)Do("Seen"));
        Look.SetWindowDisplayAffinity(a.Handle, 0x11); Pump(300); Is("hidden again", !(bool)Do("Seen"));
        Settings.Set("theme", "light"); Do("Restyle"); Pump(300); bool quiet = !(bool)Do("Seen"); Look.SetWindowDisplayAffinity(a.Handle, 0); Pump(300);
        Is("the check works in light mode too", quiet && (bool)Do("Seen")); Look.SetWindowDisplayAffinity(a.Handle, 0x11);
    }
        Pump(100); a.Check(true); Is("the check changes nothing on screen", Hist.Visible && Input.Visible && a.BackColor == Look.Ground); Pump(700);
        using (Bitmap p = new Bitmap(a.Width, a.Height)) { a.DrawToBitmap(p, new Rectangle(Point.Empty, a.Size)); Rectangle f = (Rectangle)Get("field"); Is("the box shows a focus line", p.GetPixel(f.X + f.Width / 2, f.Bottom - 2) == Look.Accent); }
        Is("a real screenshot does not show the window", (int)Get("checkedState") == 1 && Hist.Visible && Input.Visible);
    }
}
