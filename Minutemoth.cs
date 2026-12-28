// Minutemoth: private notes while you share your screen. Windows 10 (version 2004) and 11.
// One file, no libraries, no network access. To rebuild Minutemoth.exe, run this in this folder (PowerShell):
//   & "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /target:winexe /optimize /win32icon:Minutemoth.ico /r:System.IO.Compression.dll /out:Minutemoth.exe Minutemoth.cs
// The key part is one Windows setting, SetWindowDisplayAffinity(window, 0x11): Windows keeps
// drawing the window on your monitor but leaves it out of every screen capture.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using System.Xml;

[assembly: AssemblyTitle("Minutemoth")]
[assembly: AssemblyVersion("2.3.0.0")]

// ---------- Notes: plain text rules, no windows involved ----------
public static class Notes
{
    public static int GapMinutes = 90;   // after this long without a note, the next one starts a new file. 0: never
    static readonly UTF8Encoding Utf8 = new UTF8Encoding(false);

    static bool Word(string path) { return path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase); }
    public static string Read(string path)
    {
        for (int left = 3; ; left--)
            try { return ReadOnce(path); }
            catch (FileNotFoundException) { throw; }
            catch (IOException) { if (left == 0) throw; Thread.Sleep(60); }     // locked for a moment, as in Write
    }
    static string ReadOnce(string path)
    {
        // Shared, because Word keeps a file open while it shows it.
        using (FileStream f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        {
            if (Word(path)) return Docx.Text(f);
            using (StreamReader t = new StreamReader(f, Utf8)) return t.ReadToEnd();
        }
    }
    // A copy beside the file, before something in it would be lost.
    public static void Keep(string path)
    {
        File.Copy(path, Path.ChangeExtension(path, null) + " (other version " + DateTime.Now.ToString("HH-mm-ss") + ")" + Path.GetExtension(path), true);
    }
    public static void Write(string path, string text)
    {
        byte[] b = Word(path) ? Docx.Make(text) : Utf8.GetBytes(text);
        if (Word(path) && File.Exists(path) && !Docx.Ours(path)) Keep(path);      // edited in Word: it may hold pictures or tables, which notes cannot
        // Write beside the file, then swap, so that a crash cannot leave half a file.
        string tmp = path + ".tmp";
        for (int left = 3; ; left--)
        {
            try
            {
                using (FileStream f = File.Create(tmp)) { f.Write(b, 0, b.Length); f.Flush(true); }
                if (File.Exists(path)) File.Replace(tmp, path, null); else File.Move(tmp, path);
                return;
            }
            catch (IOException) { if (left == 0) throw; Thread.Sleep(60); }     // OneDrive and antivirus lock files for a moment
        }
    }
    public static bool Recent(string path, DateTime now) { return File.Exists(path) && (GapMinutes == 0 || (now - File.GetLastWriteTime(path)).TotalMinutes <= GapMinutes); }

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
        string[] f = Array.FindAll(Directory.GetFiles(dir, "????-??-?? ??-?? *"), delegate(string p)
        { return Array.IndexOf(new string[] { ".md", ".docx", ".txt" }, Path.GetExtension(p).ToLowerInvariant()) >= 0 && !p.Contains(" (other version "); });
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

    public static string Start(string dir, string title, DateTime now, string kind)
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
        string stem = Path.Combine(dir, now.ToString("yyyy-MM-dd HH-mm", CultureInfo.InvariantCulture) + " " + safe), path = stem + "." + kind;
        for (int i = 2; File.Exists(path); i++) path = stem + " " + i + "." + kind;
        Write(path, (kind == "txt" ? "" : "# ") + title + "\r\n" + now.ToString("yyyy-MM-dd, HH:mm", CultureInfo.InvariantCulture) + "\r\n\r\n");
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

// ---------- Docx: the same notes as a formatted Word document, and back ----------
// Headings, bullets, to-dos and dimmed times. One paragraph is one note; its further lines are line breaks.
public static class Docx
{
    const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", Rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        Pack = "http://schemas.openxmlformats.org/package/2006/", Kind = "application/vnd.openxmlformats-officedocument.", Top = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";
    static readonly Regex Start = new Regex(@"^(?<mark>\[ \] |\[x\] |\(\?\) )?(?<time>\d\d:\d\d )?");

    public static byte[] Make(string text)
    {
        List<string> l = new List<string>(text.Replace("\r\n", "\n").Split('\n'));
        if (l.Count > 1 && l[l.Count - 1] == "") l.RemoveAt(l.Count - 1);
        StringBuilder b = new StringBuilder();
        for (int i = 0; i < l.Count; i++)
        {
            string s = l[i], style = null; bool rtl = Notes.Rtl(s.StartsWith("- ") ? Start.Replace(s.Substring(2), "") : s); StringBuilder runs = new StringBuilder();
            if (s.StartsWith("# ")) { style = "Heading1"; s = s.Substring(2); }
            else if (s.StartsWith("## ")) { style = "Heading2"; s = s.Substring(3); }
            else if (s.StartsWith("- "))
            {
                s = s.Substring(2); Match m = Start.Match(s); string mark = m.Groups["mark"].Value; style = mark.StartsWith("[") ? "MinutemothTask" : "MinutemothNote";
                if (mark == "(?) ") Run(runs, mark, "<w:b/><w:color w:val=\"8A5A00\"/>", rtl); else if (mark != "") Run(runs, mark == "[ ] " ? "\u2610 " : "\u2611 ", "<w:color w:val=\"00767C\"/>", rtl);
                Run(runs, m.Groups["time"].Value, "<w:color w:val=\"6B7280\"/>", rtl); s = s.Substring(m.Length);
            }
            Run(runs, s, "", rtl);
            while (i + 1 < l.Count && l[i + 1].StartsWith("  "))
            {
                string t = l[++i].Substring(2);
                if (t.StartsWith("![](") && t.EndsWith(")")) t = "[Picture: " + Uri.UnescapeDataString(t.Substring(4, t.Length - 5)) + "]";
                runs.Append("<w:r><w:br/></w:r>"); Run(runs, t, "", rtl);
            }
            b.Append("<w:p><w:pPr>").Append(style == null ? "" : "<w:pStyle w:val=\"" + style + "\"/>").Append(rtl ? "<w:bidi/>" : "").Append("</w:pPr>").Append(runs).Append("</w:p>");
        }
        using (MemoryStream m = new MemoryStream())
        {
            using (ZipArchive z = new ZipArchive(m, ZipArchiveMode.Create, true))
            {
                Part(z, "[Content_Types].xml", "<Types xmlns=\"" + Pack + "content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                    + "<Override PartName=\"/word/document.xml\" ContentType=\"" + Kind + "wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"" + Kind + "wordprocessingml.styles+xml\"/>"
                    + "<Override PartName=\"/word/numbering.xml\" ContentType=\"" + Kind + "wordprocessingml.numbering+xml\"/><Override PartName=\"/docProps/app.xml\" ContentType=\"" + Kind + "extended-properties+xml\"/></Types>");
                Part(z, "_rels/.rels", "<Relationships xmlns=\"" + Pack + "relationships\"><Relationship Id=\"r1\" Type=\"" + Rel + "/officeDocument\" Target=\"word/document.xml\"/><Relationship Id=\"r2\" Type=\"" + Rel + "/extended-properties\" Target=\"docProps/app.xml\"/></Relationships>");
                Part(z, "docProps/app.xml", "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"><Application>Minutemoth</Application></Properties>");
                Part(z, "word/_rels/document.xml.rels", "<Relationships xmlns=\"" + Pack + "relationships\"><Relationship Id=\"r1\" Type=\"" + Rel + "/styles\" Target=\"styles.xml\"/><Relationship Id=\"r2\" Type=\"" + Rel + "/numbering\" Target=\"numbering.xml\"/></Relationships>");
                Part(z, "word/numbering.xml", "<w:numbering xmlns:w=\"" + W + "\"><w:abstractNum w:abstractNumId=\"0\"><w:multiLevelType w:val=\"hybridMultilevel\"/><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"bullet\"/><w:lvlText w:val=\"\u2022\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"360\" w:hanging=\"360\"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
                Part(z, "word/styles.xml", "<w:styles xmlns:w=\"" + W + "\"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\" w:cs=\"Calibri\"/><w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/></w:rPr></w:rPrDefault></w:docDefaults>"
                    + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>"
                    + Style("Heading1", "heading 1", "<w:keepNext/><w:outlineLvl w:val=\"0\"/>", "<w:b/><w:bCs/><w:sz w:val=\"36\"/><w:szCs w:val=\"36\"/>") + Style("Heading2", "heading 2", "<w:keepNext/><w:spacing w:before=\"240\" w:after=\"80\"/><w:outlineLvl w:val=\"1\"/>", "<w:b/><w:bCs/><w:sz w:val=\"26\"/><w:szCs w:val=\"26\"/>")
                    + Style("MinutemothNote", "Minutemoth Note", "<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:spacing w:after=\"80\"/>", "") + Style("MinutemothTask", "Minutemoth To-do", "<w:spacing w:after=\"80\"/><w:ind w:left=\"360\" w:hanging=\"360\"/>", "") + "</w:styles>");
                Part(z, "word/document.xml", "<w:document xmlns:w=\"" + W + "\"><w:body>" + b + "<w:sectPr><w:pgMar w:top=\"1134\" w:right=\"1134\" w:bottom=\"1134\" w:left=\"1134\" w:header=\"709\" w:footer=\"709\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
            }
            return m.ToArray();
        }
    }
    static string Style(string id, string name, string para, string run)
    { return "<w:style w:type=\"paragraph\" w:styleId=\"" + id + "\"><w:name w:val=\"" + name + "\"/><w:basedOn w:val=\"Normal\"/><w:qFormat/><w:pPr>" + para + "</w:pPr><w:rPr>" + run + "</w:rPr></w:style>"; }
    static void Part(ZipArchive z, string name, string xml)
    { using (StreamWriter w = new StreamWriter(z.CreateEntry(name).Open(), new UTF8Encoding(false))) w.Write(Top + xml); }
    static void Run(StringBuilder b, string s, string look, bool rtl)
    {
        if (s == "") return;
        StringBuilder t = new StringBuilder();
        for (int i = 0; i < s.Length; i++)      // only what XML can hold
            if (XmlConvert.IsXmlChar(s[i])) t.Append(s[i]);
            else if (i + 1 < s.Length && char.IsSurrogatePair(s[i], s[i + 1])) t.Append(s[i]).Append(s[++i]);
        b.Append("<w:r><w:rPr>").Append(look).Append(rtl ? "<w:rtl/>" : "").Append("</w:rPr><w:t xml:space=\"preserve\">")
            .Append(System.Security.SecurityElement.Escape(t.ToString()).Replace("\t", "</w:t><w:tab/><w:t xml:space=\"preserve\">")).Append("</w:t></w:r>");
    }

    static XmlDocument Load(ZipArchive z, string name)
    {
        ZipArchiveEntry e = z.GetEntry(name); if (e == null) return null;
        XmlDocument d = new XmlDocument(); d.PreserveWhitespace = true; d.XmlResolver = null;
        using (Stream s = e.Open()) d.Load(s); return d;
    }
    public static bool Ours(string path)       // Word signs a file with its own name when it saves it
    {
        using (FileStream f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (ZipArchive z = new ZipArchive(f)) { XmlDocument d = Load(z, "docProps/app.xml"); return d != null && (d.InnerText == "Minutemoth" || d.InnerText == "Aside"); }     // Aside: its name before 2.3
    }
    public static string Text(Stream f)
    {
        StringBuilder b = new StringBuilder();
        using (ZipArchive z = new ZipArchive(f))
        {
            XmlDocument d = Load(z, "word/document.xml"); if (d == null) throw new IOException("This is not a Word document.");
            XmlNamespaceManager n = new XmlNamespaceManager(d.NameTable); n.AddNamespace("w", W);
            foreach (XmlNode p in d.SelectNodes("//w:p", n))
            {
                StringBuilder t = new StringBuilder();
                foreach (XmlNode c in p.SelectNodes(".//w:r/*", n))
                    if (c.LocalName == "t") t.Append(c.InnerText); else if (c.LocalName == "tab") t.Append('\t'); else if (c.LocalName == "br" || c.LocalName == "cr") t.Append('\n');
                XmlNode v = p.SelectSingleNode("w:pPr/w:pStyle/@w:val", n); string style = v == null ? "" : v.Value, s = t.ToString();
                if (style == "Heading1" || style == "Title") s = "# " + s;
                else if (style.StartsWith("Heading")) s = "## " + s;
                else if (s.StartsWith("\u2610")) s = "- [ ] " + s.Substring(1).TrimStart();
                else if (s.StartsWith("\u2611") || s.StartsWith("\u2612")) s = "- [x] " + s.Substring(1).TrimStart();
                else if (s != "" && (style == "MinutemothNote" || style == "MinutemothTask" || style == "AsideNote" || style == "AsideTask" || style.StartsWith("ListBullet") || p.SelectSingleNode("w:pPr/w:numPr", n) != null)) s = "- " + s;
                string[] l = s.Split('\n');
                for (int i = 0; i < l.Length; i++)
                {
                    if (i > 0 && l[i].StartsWith("[Picture: ") && l[i].EndsWith("]")) l[i] = "![](" + Uri.EscapeDataString(l[i].Substring(10, l[i].Length - 11)) + ")";
                    b.Append(i > 0 ? "  " : "").Append(l[i]).Append("\r\n");
                }
            }
        }
        return b.ToString();
    }
}

// ---------- Settings: a small text file in AppData\Roaming\Minutemoth ----------
public static class Settings
{
    // It was called Aside before 2.3. Whoever used it then keeps the same folders. Other programs are called Aside too, so look for our own file.
    static readonly bool WasAside = File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), @"Aside\aside.ini"));
    public static readonly string Dir = Home(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), WasAside);
    static string File_ { get { return Path.Combine(Dir, WasAside ? "aside.ini" : "minutemoth.ini"); } }
    public static string NotesDir { get { return Home(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), WasAside); } }
    static string Home(string root, bool was)
    { string old = Path.Combine(root, "Aside"); return was && Directory.Exists(old) ? old : Path.Combine(root, "Minutemoth"); }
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
    public static Color Ground, Field, Press, Outline, Ink, Soft, Safe, Warn, Bad, Accent;
    public static bool Dark;
    public const string Teal = "#4FC1C6";
    public static readonly Font Small = Ui(9f), SmallIcons = Icons(11f);
    static Color Rgb(int v) { return Color.FromArgb(255, Color.FromArgb(v)); }
    static Look() { Set("dark", Teal); }
    public static void Set(string theme, string accent)
    {
        Dark = theme == "dark" || (theme != "light" && SystemDark());
        int[] c = Dark ? new int[] { 0x12151F, 0x1E2330, 0x2B3142, 0x697389, 0xECEFF5, 0xA3ABBD, 0x4FC1C6, 0xF2C55C, 0xFF7A60 }
            : new int[] { 0xEEF0F5, 0xFFFFFF, 0xDCE1EA, 0x7C869A, 0x181B24, 0x4F5768, 0x00707A, 0x855600, 0xB42318 };
        Ground = Rgb(c[0]); Field = Rgb(c[1]); Press = Rgb(c[2]); Outline = Rgb(c[3]); Ink = Rgb(c[4]); Soft = Rgb(c[5]); Safe = Rgb(c[6]); Warn = Rgb(c[7]); Bad = Rgb(c[8]);
        Color a; try { a = ColorTranslator.FromHtml(accent); } catch (Exception) { a = ColorTranslator.FromHtml(Teal); }
        for (int i = 0; i < 40 && Math.Min(Contrast(a, Ground), Contrast(a, Field)) < 4.5; i++)       // any colour stays readable
            a = Dark ? Color.FromArgb(a.R + (255 - a.R + 9) / 10, a.G + (255 - a.G + 9) / 10, a.B + (255 - a.B + 9) / 10) : Color.FromArgb(a.R * 9 / 10, a.G * 9 / 10, a.B * 9 / 10);
        Accent = a;
    }
    static bool SystemDark()
    {
        object v = Microsoft.Win32.Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "AppsUseLightTheme", 1);
        return v is int && (int)v == 0;
    }
    static double Light(Color c)
    {
        double[] v = { c.R / 255.0, c.G / 255.0, c.B / 255.0 };
        for (int i = 0; i < 3; i++) v[i] = v[i] <= .03928 ? v[i] / 12.92 : Math.Pow((v[i] + .055) / 1.055, 2.4);
        return .2126 * v[0] + .7152 * v[1] + .0722 * v[2];
    }
    public static double Contrast(Color a, Color b) { double x = Light(a), y = Light(b); return (Math.Max(x, y) + .05) / (Math.Min(x, y) + .05); }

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
    public Line() { AutoSize = false; UseMnemonic = false; }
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
        Graphics g = e.Graphics; g.Clear(BackColor); g.SmoothingMode = SmoothingMode.AntiAlias;
        Rectangle r = new Rectangle(1, 1, Width - 3, Height - 3);
        using (GraphicsPath p = Look.Round(r, Height / 8))
        {
            if (down || over || Filled) using (Brush b = new SolidBrush(down || (over && Filled) || BackColor == Look.Field ? Look.Press : Look.Field)) g.FillPath(b, p);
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
        AutoScaleMode = AutoScaleMode.None; Font = Look.Ui(9f);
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
        BackColor = Look.Press; ForeColor = Look.Ink; Show(); Invalidate();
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

// ---------- Shortcuts: which there are, and which keys are allowed ----------
class Command { public string Id, Name; public Keys Default, Key; public MethodInvoker Go; }

static class Chord
{
    [DllImport("user32.dll")] static extern uint MapVirtualKey(uint code, uint how);
    public static bool Parse(string s, out Keys k)
    {
        k = Keys.None;
        foreach (string part in s.Split('+'))
        {
            string p = part.Trim(); Keys one;
            if (p == "Ctrl") k |= Keys.Control; else if (p == "Alt") k |= Keys.Alt; else if (p == "Shift") k |= Keys.Shift;
            else if (p != "" && char.IsLetter(p[0]) && Enum.TryParse(p, true, out one)) k |= one; else return false;
        }
        return (k & Keys.KeyCode) != Keys.None;
    }
    static string Mods(Keys k) { return ((k & Keys.Control) != 0 ? "Ctrl+" : "") + ((k & Keys.Alt) != 0 ? "Alt+" : "") + ((k & Keys.Shift) != 0 ? "Shift+" : ""); }
    public static string Store(Keys k) { return Mods(k) + (k & Keys.KeyCode); }
    public static string Pretty(Keys k)
    {
        Keys c = k & Keys.KeyCode; string n = c.ToString();
        if (c == Keys.Enter) n = "Enter"; else if (c == Keys.Escape) n = "Esc"; else if (c == Keys.Next) n = "Page Down"; else if (c == Keys.Prior) n = "Page Up";
        else if (c >= Keys.D0 && c <= Keys.D9) n = n.Substring(1);
        else if (n.StartsWith("Oem")) { char ch = (char)(MapVirtualKey((uint)c, 2) & 0xFFFF); if (ch > ' ') n = ch.ToString(); }     // what is printed on the key
        return Mods(k) + n;
    }
    public static string Refuse(Keys k, bool global, bool enter, bool esc)
    {
        Keys c = k & Keys.KeyCode, m = k & Keys.Modifiers; bool f = c >= Keys.F1 && c <= Keys.F24; string n = Pretty(k);
        if (c == Keys.Enter && m == Keys.Shift) return "Shift+Enter always adds a new line.";
        if (k == Keys.Enter && !enter) return "Enter is only for saving a note.";
        if (k == Keys.Escape && !esc) return "Esc is only for hiding the window.";
        if ((m & (Keys.Control | Keys.Alt)) == 0 && !f && k != Keys.Enter && k != Keys.Escape) return "Add Ctrl or Alt. " + n + " alone is for typing.";
        if (k == (Keys.Alt | Keys.F4) || k == (Keys.Alt | Keys.Space) || c == Keys.Tab || (c == Keys.Escape && m != 0)) return n + " belongs to Windows.";
        if (m == Keys.Control || m == (Keys.Control | Keys.Shift))
            if (Array.IndexOf(new Keys[] { Keys.Left, Keys.Right, Keys.Up, Keys.Down, Keys.Home, Keys.End, Keys.Back, Keys.Delete, Keys.Insert }, c) >= 0
                || (m == Keys.Control && Array.IndexOf(new Keys[] { Keys.A, Keys.C, Keys.V, Keys.X, Keys.Y, Keys.Z }, c) >= 0)) return n + " is for editing text.";
        if (global && !f && m != (Keys.Control | Keys.Alt) && m != (Keys.Control | Keys.Shift) && m != (Keys.Alt | Keys.Shift) && m != (Keys.Control | Keys.Alt | Keys.Shift))
            return "Use two of Ctrl, Alt and Shift, or it would block " + n + " in other programs.";
        return null;
    }
}

// ---------- Settings window ----------
// A rounded row: what it is on the left, the control on the right.
class Row : Control
{
    public string About = "";
    public Row() { SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true); TabStop = false; BackColor = Look.Field; }
    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics; g.Clear(Look.Ground); g.SmoothingMode = SmoothingMode.AntiAlias; int pad = Font.Height * 3 / 4;
        using (GraphicsPath p = Look.Round(new Rectangle(0, 0, Width - 1, Height - 1), Font.Height / 2)) using (Brush b = new SolidBrush(Look.Field)) g.FillPath(b, p);
        int right = Width - pad; foreach (Control c in Controls) if (c.Visible) right = Math.Min(right, c.Left - pad / 2);
        TextFormatFlags how = TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine;
        int h = About == "" ? Height : Height / 2;
        TextRenderer.DrawText(g, Text, Font, new Rectangle(pad, About == "" ? 0 : Height / 10, right - pad, h), Look.Ink, how | TextFormatFlags.EndEllipsis);
        if (About != "") TextRenderer.DrawText(g, About, Look.Small, new Rectangle(pad, Height / 2 - Height / 20, right - pad, Height / 2 - Height / 20), Look.Soft, how | (About.Contains("\\") ? TextFormatFlags.PathEllipsis : TextFormatFlags.EndEllipsis));
    }
}

class Switch : CheckBox
{
    public Switch() { SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true); AutoSize = false; }
    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics; g.Clear(BackColor); g.SmoothingMode = SmoothingMode.AntiAlias;
        Rectangle r = new Rectangle(3, 3, Width - 7, Height - 7); int d = r.Height - 8;
        using (GraphicsPath p = Look.Round(r, r.Height / 2))
        {
            if (Checked) using (Brush b = new SolidBrush(Look.Accent)) g.FillPath(b, p); else using (Pen n = new Pen(Look.Outline, 1.5f)) g.DrawPath(n, p);
            using (Brush b = new SolidBrush(Checked ? Look.Field : Look.Soft)) g.FillEllipse(b, Checked ? r.Right - d - 4 : r.X + 4, r.Y + 4, d, d);
        }
        if (Focused && ShowFocusCues) using (GraphicsPath p = Look.Round(new Rectangle(0, 0, Width - 1, Height - 1), Height / 2 - 1)) using (Pen n = new Pen(Look.Ink, 1.5f)) g.DrawPath(n, p);
    }
}

// One of a few choices side by side, a page on the left, or a colour.
class Choice : RadioButton
{
    public string Value, Glyph; public Color Dot; bool over;
    public Choice() { SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true); AutoSize = false; UseMnemonic = false; }
    protected override void OnMouseEnter(EventArgs e) { over = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { over = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics; g.Clear(Parent.BackColor); g.SmoothingMode = SmoothingMode.AntiAlias; Rectangle all = new Rectangle(1, 1, Width - 3, Height - 3);
        if (!Dot.IsEmpty)
        {
            int d = Height / 5; Rectangle dot = Rectangle.Inflate(all, -d, -d); using (Brush b = new SolidBrush(Dot)) g.FillEllipse(b, dot);
            if (Checked || over) using (Pen n = new Pen(Checked ? Look.Ink : Look.Outline, 2f)) g.DrawEllipse(n, Rectangle.Inflate(all, -d / 3, -d / 3));
            if (Focused && ShowFocusCues) using (GraphicsPath p = Look.Round(all, Height / 6)) using (Pen n = new Pen(Look.Ink, 1f)) g.DrawPath(n, p);
            return;
        }
        using (GraphicsPath p = Look.Round(all, Height / 6))
        {
            if (Checked || over) using (Brush b = new SolidBrush(Glyph != null && !Checked ? Look.Field : Look.Press)) g.FillPath(b, p);
            if (Focused && ShowFocusCues) using (Pen n = new Pen(Look.Ink, 1.5f)) g.DrawPath(n, p);
        }
        TextFormatFlags how = TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine; Color ink = Checked || over ? Look.Ink : Look.Soft;
        if (Glyph == null) { TextRenderer.DrawText(g, Text, Font, ClientRectangle, ink, how | TextFormatFlags.HorizontalCenter); return; }
        TextRenderer.DrawText(g, Glyph, Look.SmallIcons, new Rectangle(Height / 3, 0, Height, Height), Checked ? Look.Accent : ink, how);
        TextRenderer.DrawText(g, Text, Font, new Rectangle(Height * 11 / 10, 0, Width, Height), ink, how);
    }
}

class TextButton : Button
{
    public bool Listening; bool over;
    public TextButton() { SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true); UseMnemonic = false; }
    protected override void OnMouseEnter(EventArgs e) { over = true; Invalidate(); base.OnMouseEnter(e); }
    protected override void OnMouseLeave(EventArgs e) { over = false; Invalidate(); base.OnMouseLeave(e); }
    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics; g.Clear(BackColor); g.SmoothingMode = SmoothingMode.AntiAlias;
        using (GraphicsPath p = Look.Round(new Rectangle(1, 1, Width - 3, Height - 3), Height / 6))
        {
            using (Brush b = new SolidBrush(over ? Look.Press : Look.Ground)) g.FillPath(b, p);
            using (Pen n = new Pen(Listening ? Look.Accent : Focused && ShowFocusCues ? Look.Ink : Look.Press, Listening || (Focused && ShowFocusCues) ? 1.5f : 1f)) g.DrawPath(n, p);
        }
        TextRenderer.DrawText(g, Text, Font, ClientRectangle, Listening ? Look.Accent : Look.Ink, TextFormatFlags.NoPrefix | TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
    }
}

class SettingsWindow : Form
{
    delegate IntPtr HookProc(int code, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] static extern IntPtr SetWindowsHookEx(int id, HookProc p, IntPtr module, uint thread);
    [DllImport("user32.dll")] static extern bool UnhookWindowsHookEx(IntPtr h);
    [DllImport("user32.dll")] static extern IntPtr CallNextHookEx(IntPtr h, int code, IntPtr w, IntPtr l);
    [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] static extern bool ReleaseCapture();
    [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int m, IntPtr w, IntPtr l);

    readonly Minutemoth app; readonly float k; readonly Line title = new Line(), note = new Line();
    readonly List<Panel> pages = new List<Panel>(); readonly List<Choice> tabs = new List<Choice>();
    readonly Dictionary<Command, TextButton> boxes = new Dictionary<Command, TextButton>(); readonly Dictionary<Command, IconButton> undo = new Dictionary<Command, IconButton>();
    Row checkRow, folderRow; Panel swatches; Command asking; int y;
    int S(int n) { return (int)Math.Round(n * k); }

    public SettingsWindow(Minutemoth a, int page, Rectangle screen)
    {
        app = a; using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f;
        Text = "Minutemoth settings"; FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = true; KeyPreview = true; DoubleBuffered = true; MaximizeBox = false;
        StartPosition = FormStartPosition.Manual; AutoScaleMode = AutoScaleMode.None; BackColor = Look.Ground; ForeColor = Look.Ink; Font = Look.Ui(10f);

        Panel p = Page("\uE713", "General");
        Group(p, "Windows");
        Toggle(p, "Start with Windows", "", Minutemoth.Autostart(null), delegate(bool on) { Minutemoth.Autostart(on); });
        Toggle(p, "Keep on top of other windows", "When off, the shortcut brings Minutemoth back", app.TopMost, delegate(bool on) { app.TopMost = on; Settings.Set("ontop", on ? "yes" : "no"); });
        Group(p, "Meetings");
        Pick(p, "Start a new meeting after a pause of", "", new string[] { "30 min", "90 min", "3 hours", "Never" }, new string[] { "30", "90", "180", "0" }, Notes.GapMinutes.ToString(), delegate(string v) { Notes.GapMinutes = int.Parse(v); Settings.Set("gap", v); });
        Group(p, "Privacy");
        checkRow = Add(p, "Hidden from viewers", " ", Button("Check now", 100, delegate { app.Check(true); })); ShowCheck();

        p = Page("\uE790", "Appearance");
        Group(p, "Look");
        Pick(p, "Mode", "", new string[] { "System", "Light", "Dark" }, new string[] { "system", "light", "dark" }, Settings.Get("theme", "system"), delegate(string v) { Settings.Set("theme", v); app.Restyle(); });
        swatches = new Panel(); Row colour = Add(p, "Color", "", swatches); swatches.AccessibleName = "Color"; swatches.AccessibleRole = AccessibleRole.Grouping; Swatches(); Resettle(colour);
        Group(p, "Text");
        Pick(p, "Text size", "", new string[] { "Small", "Normal", "Large" }, new string[] { "small", "normal", "large" }, Settings.Get("size", "normal"), delegate(string v) { Settings.Set("size", v); app.Restyle(); });

        p = Page("\uE8B7", "Files");
        Group(p, "New meetings");
        Pick(p, "Save as", "Earlier ones don't change", new string[] { "Markdown (.md)", "Word (.docx)", "Text (.txt)" }, new string[] { "md", "docx", "txt" }, Settings.Get("format", "md"), delegate(string v) { Settings.Set("format", v); Say("The next new meeting is saved as ." + v + ".", false); });
        Group(p, "Where they are");
        folderRow = Add(p, "Notes folder", app.dir, Button("Open", 72, delegate { try { Directory.CreateDirectory(app.dir); System.Diagnostics.Process.Start(app.dir); } catch (Exception x) { Say(x.Message, true); } }), Button("Change\u2026", 88, delegate { Browse(); }));

        p = Page("\uE765", "Shortcuts");
        foreach (Command c in app.commands)
        {
            if (c.Id == "shortcut") Group(p, "In every program"); else if (c.Id == "key-save") Group(p, "In Minutemoth");
            Command m = c; TextButton b = Button("", 150, delegate { Ask(m); }); b.Leave += delegate { if (asking == m) Ask(null); };
            IconButton u = new IconButton(); u.Text = "\uE7A7"; u.Font = Look.Icons(10f); u.Size = new Size(S(28), S(28)); u.AccessibleName = "Undo the change to " + c.Name;
            u.Click += delegate { string no = app.Assign(m, m.Default); boxes[m].Focus(); Say(no ?? m.Name + " is " + Chord.Pretty(m.Key) + " again.", no != null); Keys_(); };
            boxes[c] = b; undo[c] = u; Add(p, c.Name, "", u, b).Height = S(40); y -= S(4);
        }
        TextButton all = Button("Reset all", 96, delegate { app.AssignAll(); Keys_(); Say("All shortcuts are back to the usual ones.", false); }); all.Location = new Point(pages[3].Width - all.Width, S(1)); p.Controls.Add(all);

        // the frame around the pages
        int tallest = 0; foreach (Panel q in pages) foreach (Control c in q.Controls) tallest = Math.Max(tallest, c.Bottom);
        Size = new Size(S(752), Math.Min(S(56) + tallest + S(48), screen.Height));
        Location = new Point(screen.X + (screen.Width - Width) / 2, screen.Y + (screen.Height - Height) / 2);
        Line name = new Line(); name.Text = "Settings"; name.Font = Look.Strong(12f); name.Bounds = new Rectangle(S(20), S(12), S(140), S(36)); Controls.Add(name);
        Line version = new Line(); version.Text = "Minutemoth " + Assembly.GetExecutingAssembly().GetName().Version.ToString(2); version.Font = Look.Small; version.Tag = "soft"; version.Bounds = new Rectangle(S(20), Height - S(40), S(140), S(28)); Controls.Add(version);
        title.Font = Look.Strong(12f); title.Bounds = new Rectangle(S(200), S(12), S(300), S(36)); Controls.Add(title);
        note.Font = Look.Small; note.Bounds = new Rectangle(S(200), Height - S(40), Width - S(220), S(28)); Controls.Add(note);
        IconButton close = new IconButton(); close.Text = "\uE711"; close.Font = Look.Icons(10f); close.AccessibleName = "Close"; close.Bounds = new Rectangle(Width - S(44), S(12), S(32), S(32)); close.Click += delegate { Close(); }; Controls.Add(close);
        foreach (Panel q in pages) { q.Location = new Point(S(200), S(56)); q.Height = Height - S(56) - S(44); q.AutoScroll = tallest > q.Height; }
        foreach (Control c in new Control[] { this, name, version, title, note }) c.MouseDown += delegate(object s, MouseEventArgs e) { if (e.Button == MouseButtons.Left) { ReleaseCapture(); SendMessage(Handle, 0xA1, (IntPtr)2, IntPtr.Zero); } };
        Keys_(); Restyle(); tabs[page].Checked = true; ActiveControl = tabs[page];
    }

    // ---------- building blocks ----------
    Panel Page(string glyph, string name)
    {
        Panel p = new Panel(); p.Width = S(532); p.Visible = false; p.AccessibleName = name; pages.Add(p); int i = tabs.Count;
        Choice t = new Choice(); t.Glyph = glyph; t.Text = name; t.Bounds = new Rectangle(S(12), S(56) + i * S(40), S(168), S(36)); tabs.Add(t);
        t.CheckedChanged += delegate { p.Visible = t.Checked; if (t.Checked) { title.Text = name; Ask(null); Say(app.Taken != null && i == 3 ? app.Taken : "", true); } };
        Controls.Add(t); Controls.Add(p); y = 0; return p;
    }
    void Group(Panel p, string name)
    {
        Line l = new Line(); l.Text = name; l.Font = Look.Small; l.Tag = "soft"; l.Bounds = new Rectangle(S(2), y, S(300), S(28)); p.Controls.Add(l); y += S(30);
    }
    Row Add(Panel p, string name, string about, params Control[] right)
    {
        Row r = new Row(); r.Text = name; r.About = about; r.Bounds = new Rectangle(0, y, p.Width, about == "" ? S(44) : S(58));
        foreach (Control c in right) { r.Controls.Add(c); if (c.AccessibleName == null) c.AccessibleName = c is Button ? name + ": " + c.Text : name; }
        p.Controls.Add(r); y += r.Height + S(4); Resettle(r); r.Resize += delegate { Resettle(r); }; return r;
    }
    void Resettle(Row r)        // controls sit at the right, in order, in the middle
    {
        int x = r.Width - S(10);
        for (int i = r.Controls.Count - 1; i >= 0; i--) { Control c = r.Controls[i]; x -= c.Width; c.Location = new Point(x, (r.Height - c.Height) / 2); x -= S(6); }
        r.Invalidate();
    }
    TextButton Button(string text, int width, MethodInvoker go)
    {
        TextButton b = new TextButton(); b.Text = text; b.Size = new Size(S(width), S(30)); b.Font = Look.Small; b.Click += delegate { go(); }; return b;
    }
    void Toggle(Panel p, string name, string about, bool on, Action<bool> go)
    {
        Switch s = new Switch(); s.Size = new Size(S(46), S(26)); s.Checked = on; s.CheckedChanged += delegate { go(s.Checked); };
        Row r = Add(p, name, about, s); r.Click += delegate { s.Checked = !s.Checked; s.Focus(); };
    }
    void Pick(Panel p, string name, string about, string[] texts, string[] values, string now, Action<string> go)
    {
        Panel box = new Panel(); int x = 0; box.AccessibleName = name; box.AccessibleRole = AccessibleRole.Grouping;
        for (int i = 0; i < texts.Length; i++)
        {
            Choice c = new Choice(); c.Text = texts[i]; c.Value = values[i]; c.Font = Look.Small; c.Checked = values[i] == now;
            c.Bounds = new Rectangle(x, 0, Math.Max(S(64), TextRenderer.MeasureText(c.Text, c.Font).Width + S(14)), S(30)); x = c.Right + S(2);
            c.CheckedChanged += delegate { if (c.Checked) go(c.Value); }; box.Controls.Add(c);
        }
        box.Size = new Size(x, S(30)); Add(p, name, about, box);
    }
    void Swatches()
    {
        string now = Settings.Get("color", Look.Teal).ToUpperInvariant(); int x = 0; bool found = false;
        string[] hex = { Look.Teal, "#5B9DFF", "#9B8CFF", "#E879C6", "#FB7185", "#F59E42", "#5CC26A" }, name = { "Teal", "Blue", "Violet", "Pink", "Rose", "Orange", "Green" };
        while (swatches.Controls.Count > 0) swatches.Controls[0].Dispose();
        for (int i = 0; i <= hex.Length; i++)
        {
            string h = i < hex.Length ? hex[i] : now; if (i == hex.Length && found) break;
            Color dot; try { dot = ColorTranslator.FromHtml(h); } catch (Exception) { break; }
            found |= h == now; Choice c = new Choice(); c.Value = h; c.Dot = dot; c.Text = c.AccessibleName = i < hex.Length ? name[i] : "Your own color"; c.Checked = h == now; c.Bounds = new Rectangle(x, 0, S(32), S(32)); x = c.Right;
            c.CheckedChanged += delegate { if (c.Checked) Colour(c.Value); }; swatches.Controls.Add(c);
        }
        TextButton other = Button("Other\u2026", 72, delegate { BeginInvoke((MethodInvoker)PickColour); }); other.Location = new Point(x + S(6), S(1)); swatches.Controls.Add(other); swatches.Size = new Size(other.Right, S(32));
    }
    void Colour(string hex) { Settings.Set("color", hex); app.Restyle(); }
    void PickColour()
    {
        using (ColorDialog d = new ColorDialog())
        {
            d.FullOpen = true; d.Color = Look.Accent; if (Unseen(d) != DialogResult.OK) return;
            Colour("#" + d.Color.R.ToString("X2") + d.Color.G.ToString("X2") + d.Color.B.ToString("X2"));
        }
        Swatches(); Resettle((Row)swatches.Parent);
    }
    void Browse()
    {
        using (FolderBrowserDialog d = new FolderBrowserDialog())
        {
            d.Description = "Where should new meetings be saved? Earlier ones stay where they are."; d.SelectedPath = app.dir;
            if (Unseen(d) != DialogResult.OK || d.SelectedPath == app.dir) return;
            string no = app.Folder(d.SelectedPath); folderRow.About = app.dir; folderRow.Invalidate();
            Say(no ?? "New meetings go here. Earlier ones stay where they were.", no != null);
        }
    }
    // Windows' own dialogs, with every window they open kept out of captures.
    DialogResult Unseen(CommonDialog d)
    {
        IntPtr hook = IntPtr.Zero;
        HookProc hide = delegate(int code, IntPtr w, IntPtr l) { if (code == 3 || code == 5) Look.SetWindowDisplayAffinity(w, 0x11); return CallNextHookEx(hook, code, w, l); };
        hook = SetWindowsHookEx(5, hide, IntPtr.Zero, GetCurrentThreadId());
        try { return d.ShowDialog(this); } finally { UnhookWindowsHookEx(hook); GC.KeepAlive(hide); }
    }

    // ---------- shortcuts ----------
    void Keys_()
    {
        foreach (KeyValuePair<Command, TextButton> b in boxes)
        {
            b.Value.Listening = b.Key == asking; b.Value.Text = b.Key == asking ? "Press the keys\u2026" : Chord.Pretty(b.Key.Key); b.Value.AccessibleName = b.Key.Name + ": " + b.Value.Text;
            undo[b.Key].Visible = b.Key.Key != b.Key.Default; b.Value.Invalidate(); b.Value.Parent.Invalidate();
        }
    }
    void Ask(Command c)
    {
        if (asking == c) return;
        asking = c; if (c == null) app.Hotkey(); else { app.Unhook(); Say(c.Id == "key-hide" ? "" : "Press the new shortcut, or Esc to keep it.", false); }
        Keys_();
    }
    protected override bool ProcessCmdKey(ref Message m, Keys key)
    {
        if (asking == null) { if (key == Keys.Escape) { Close(); return true; } return base.ProcessCmdKey(ref m, key); }
        Keys code = key & Keys.KeyCode; Command c = asking;
        if (code == Keys.ControlKey || code == Keys.Menu || code == Keys.ShiftKey || code == Keys.LWin || code == Keys.RWin) return true;
        if (key == Keys.Escape && c.Id != "key-hide") { Ask(null); Say("", false); return true; }
        string no = app.Assign(c, key);
        if (no != null) { app.Unhook(); Say(no + " Try another.", true); return true; }       // still listening
        Ask(null); Say(c.Name + " is now " + Chord.Pretty(c.Key) + ".", false); return true;
    }
    protected override void OnDeactivate(EventArgs e) { base.OnDeactivate(e); Ask(null); }
    protected override void OnFormClosed(FormClosedEventArgs e) { Ask(null); base.OnFormClosed(e); }

    // ---------- the rest ----------
    void Say(string s, bool bad) { note.Text = s; note.Tag = bad ? "bad" : "soft"; note.ForeColor = bad ? Look.Warn : Look.Soft; note.AccessibleName = s; }
    public void ShowCheck()
    {
        checkRow.About = Settings.Get("checked", "") == "hidden" ? "The last check found it hidden" : "Not confirmed. Don't use Minutemoth while sharing"; checkRow.Invalidate();
    }
    public void Restyle() { BackColor = Look.Ground; ForeColor = Look.Ink; Restyle(this); Look.Dwm(Handle, 34, ColorTranslator.ToWin32(Look.Press)); Invalidate(true); }
    static void Restyle(Control c)
    {
        foreach (Control i in c.Controls)
        {
            if (i is Row) i.BackColor = Look.Field;
            string t = i.Tag as string; if (t != null) i.ForeColor = t == "bad" ? Look.Warn : Look.Soft;
            Restyle(i);
        }
    }
    protected override CreateParams CreateParams { get { CreateParams p = base.CreateParams; p.ExStyle |= 0x80; return p; } }
    protected override void OnHandleCreated(EventArgs e) { base.OnHandleCreated(e); Look.SetWindowDisplayAffinity(Handle, 0x11); Look.Dwm(Handle, 33, 2); }
    public void Reveal()        // drawn before it shows
    {
        Look.Dwm(Handle, 13, 1);
        try { Show(); Refresh(); Draw(this); } finally { Look.Dwm(Handle, 13, 0); }
    }
    static void Draw(Control c) { foreach (Control i in c.Controls) if (i.Visible) { i.Update(); Draw(i); } }
    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e); using (Pen n = new Pen(Look.Press)) e.Graphics.DrawLine(n, S(190), S(16), S(190), Height - S(16));
    }
}

public class Minutemoth : Form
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
    internal string dir;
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
    internal readonly List<Command> commands = new List<Command>();
    Command global, save, hide;
    SettingsWindow settings;
    readonly Microsoft.Win32.UserPreferenceChangedEventHandler themeChanged;
    System.Windows.Forms.Timer autosave, tipSoon, checkSoon;
    IntPtr back;                            // the window to return to
    string path, disk = "", loaded = "", message = "", keyName = "";
    string draft = "";                      // what draft.txt holds: the unsent text, kept in case of a crash
    int tall;                               // window height with the notes showing
    bool open, wide, filling, quitting, warned, asked, border;
    bool pinned;                            // an earlier meeting was opened by hand: stay in it until the window is hidden
    int checkedState;                       // 0 not checked, 1 hidden, 2 visible

    int S(int n) { return (int)Math.Round(n * k); }

    Command Add(string id, string name, string usual, MethodInvoker go)
    {
        Command c = new Command(); c.Id = id; c.Name = name; c.Go = go; Chord.Parse(usual, out c.Default);
        if (!Chord.Parse(Settings.Get(id, usual), out c.Key)) c.Key = c.Default;
        commands.Add(c); return c;
    }

    public Minutemoth()
    {
        using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) k = g.DpiX / 96f;
        dir = Settings.Get("folder", Settings.NotesDir);
        int gap; if (int.TryParse(Settings.Get("gap", "90"), out gap) && gap >= 0) Notes.GapMinutes = gap;
        Look.Set(Settings.Get("theme", "system"), Settings.Get("color", Look.Teal));
        global = Add("shortcut", "Show or hide Minutemoth", "Ctrl+Alt+N", null);
        save = Add("key-save", "Save the note", "Enter", delegate { Save(false); });
        Add("key-picture", "Save it with a screenshot", "Ctrl+Enter", delegate { Save(true); });
        Command fresh = Add("key-new", "New meeting", "Ctrl+N", delegate { NewMeeting(); }), older = Add("key-previous", "Previous meetings", "Ctrl+O", delegate { Previous(); }),
            copy = Add("key-copy", "Copy tidy notes", "Ctrl+Shift+C", delegate { CopyTidy(); }), show = Add("key-notes", "Show or hide the notes", "Ctrl+M", delegate { Wide(!wide); }),
            folder = Add("key-folder", "Open the notes folder", "Ctrl+Shift+O", delegate { OpenFolder(); });
        Add("key-write", "Save everything now", "Ctrl+S", delegate { if (SaveAll()) { message = "Saved"; Status(); } });
        Command gear = Add("key-settings", "Settings", "Ctrl+Oemcomma", delegate { ShowSettings(0); });
        hide = Add("key-hide", "Hide the window", "Escape", delegate { Close_(); });
        Text = "Minutemoth"; FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = Settings.Get("ontop", "yes") == "yes";
        StartPosition = FormStartPosition.Manual; AutoScaleMode = AutoScaleMode.None; BackColor = Look.Ground; ForeColor = Look.Ink; KeyPreview = true;
        Font = Look.Ui(9f);
        MaximizeBox = false; DoubleBuffered = true;
        input = new InputBox(); input.AcceptsReturn = true; input.BackColor = Look.Field;
        hist = new RichTextBox(); hist.DetectUrls = false; hist.BackColor = Look.Ground; hist.ScrollBars = RichTextBoxScrollBars.Vertical;
        hist.HandleCreated += delegate { SetWindowTheme(hist.Handle, Look.Dark ? "DarkMode_Explorer" : "Explorer", null); };      // the scroll bar
        foreach (TextBoxBase t in new TextBoxBase[] { input, hist })
        {
            t.Multiline = true; t.BorderStyle = BorderStyle.None; t.ForeColor = Look.Ink; t.Font = TextFont(); t.WordWrap = true; t.MaxLength = 0;
            t.ContextMenu = new ContextMenu();  // the standard right-click menu is a separate window that viewers would see
            Controls.Add(t);
        }
        input.AccessibleName = "New note"; hist.AccessibleName = "Notes so far";
        input.GotFocus += delegate { Invalidate(); }; input.LostFocus += delegate { Invalidate(); };
        Icon_("\uE710", fresh).Filled = true; Icon_("\uE81C", older); Icon_("\uE8C8", copy); Icon_("\uE8B7", folder); Icon_("\uE713", gear);
        toggle = Icon_("", show);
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
            SaveAll(); Status();
            if (IsHandleCreated) BeginInvoke((MethodInvoker)delegate { Remember(); });
        };
        Tray();
        Place(); Labels();
        themeChanged = delegate(object s, Microsoft.Win32.UserPreferenceChangedEventArgs e)
        { if (e.Category == Microsoft.Win32.UserPreferenceCategory.General && IsHandleCreated) BeginInvoke((MethodInvoker)delegate { bool was = Look.Dark; Look.Set(Settings.Get("theme", "system"), Settings.Get("color", Look.Teal)); if (Look.Dark != was) Restyle(); }); };
        Microsoft.Win32.SystemEvents.UserPreferenceChanged += themeChanged;       // Windows switched between light and dark
    }
    protected override void Dispose(bool all) { if (all) Microsoft.Win32.SystemEvents.UserPreferenceChanged -= themeChanged; base.Dispose(all); }
    static string DraftFile { get { return Path.Combine(Settings.Dir, "draft.txt"); } }

    Line Text_()
    {
        Line l = new Line(); l.ForeColor = Look.Soft; Controls.Add(l); return l;
    }
    IconButton Icon_(string glyph, Command c)
    {
        IconButton b = new IconButton(); b.Text = glyph; b.Font = Look.Icons(12f); b.Tag = c;
        b.Click += delegate { TipOff(); input.Focus(); c.Go(); };
        b.MouseEnter += delegate { tipFor = b; tipSoon.Start(); }; b.MouseLeave += delegate { TipOff(); };
        b.GotFocus += delegate { if (MouseButtons == MouseButtons.None) { tipFor = b; tipSoon.Start(); } }; b.LostFocus += delegate { TipOff(); };
        Controls.Add(b); buttons.Add(b); return b;
    }
    // Everything on screen that names a shortcut.
    void Labels()
    {
        foreach (IconButton b in buttons)
        {
            Command c = (Command)b.Tag; b.AccessibleName = b == toggle ? (wide ? "Hide notes" : "Show notes") : c.Name;
            b.Tip = b.AccessibleName + " (" + Chord.Pretty(c.Key) + ")";
        }
        input.Hint = "Type a note, then press " + Chord.Pretty(save.Key); input.Invalidate();
    }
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
    internal void Hotkey()
    {
        UnregisterHotKey(Handle, HK); keyName = "";
        foreach (Keys k in new Keys[] { global.Key, global.Default, Keys.Control | Keys.Shift | Keys.F9, Keys.Control | Keys.Alt | Keys.F9 })
            if (Register(k)) { keyName = Chord.Pretty(k); break; }
        if (tray != null) tray.Text = keyName == "" ? "Minutemoth: no shortcut is free, pick one" : "Minutemoth: press " + keyName;
    }
    bool Register(Keys k)
    {
        uint m = ((k & Keys.Alt) != 0 ? 1u : 0) | ((k & Keys.Control) != 0 ? 2u : 0) | ((k & Keys.Shift) != 0 ? 4u : 0);
        return RegisterHotKey(Handle, HK, m | 0x4000, (uint)(k & Keys.KeyCode));
    }
    internal void Unhook() { UnregisterHotKey(Handle, HK); }      // while a new shortcut is being pressed
    internal string Taken { get { return keyName == Chord.Pretty(global.Key) ? null : Chord.Pretty(global.Key) + " is used by another program. " + (keyName == "" ? "Choose another." : "For now it is " + keyName + "."); } }

    // Gives a command another shortcut. Returns why not, or null when it is done.
    internal string Assign(Command c, Keys k)
    {
        string no = Chord.Refuse(k, c == global, c == save || c.Id == "key-picture", c == hide);
        if (no != null) return no;
        foreach (Command o in commands) if (o != c && o.Key == k) return Chord.Pretty(k) + " is already \u201C" + o.Name + "\u201D.";
        if (c == global)
        {
            Unhook(); bool ok = Register(k); if (!ok) { Hotkey(); return Chord.Pretty(k) + " is used by another program."; }
        }
        c.Key = k; Settings.Set(c.Id, Chord.Store(k));
        if (c == global) Hotkey();
        Labels(); Status(); return null;
    }
    internal void AssignAll()       // back to the usual ones
    {
        foreach (Command c in commands) { c.Key = c.Default; Settings.Set(c.Id, Chord.Store(c.Key)); }
        Hotkey(); Labels(); Status();
    }

    // ---------- settings ----------
    static Font TextFont() { string s = Settings.Get("size", "normal"); return Look.Ui(s == "small" ? 9.5f : s == "large" ? 13f : 10.5f); }
    internal void ShowSettings(int page)
    {
        if (settings == null) { settings = new SettingsWindow(this, page, Screen.FromHandle(open ? Handle : GetForegroundWindow()).WorkingArea); settings.FormClosed += delegate { settings = null; }; settings.Reveal(); }
        settings.Activate(); SetForegroundWindow(settings.Handle);
    }
    // Colours or text size changed.
    internal void Restyle()
    {
        Look.Set(Settings.Get("theme", "system"), Settings.Get("color", Look.Teal));
        BackColor = Look.Ground; ForeColor = Look.Ink; input.BackColor = Look.Field; hist.BackColor = Look.Ground; input.ForeColor = hist.ForeColor = Look.Ink;
        SetWindowTheme(hist.Handle, Look.Dark ? "DarkMode_Explorer" : "Explorer", null);
        foreach (ContextMenuStrip m in new ContextMenuStrip[] { menu, past }) if (m != null) { m.BackColor = Look.Field; m.ForeColor = Look.Ink; }
        Font f = TextFont();
        if (f.Size != input.Font.Size) { filling = true; input.Font = f; hist.Font = f; filling = false; tall = Math.Max(tall, SmallestTall); Sized(); }
        Paint_(0, hist.TextLength); Arrange(); Status(); Invalidate(true);
        if (settings != null) settings.Restyle();
    }
    // Moves to another folder. Returns why not, or null when it is done.
    internal string Folder(string to)
    {
        if (!SaveAll()) return "The current notes could not be saved, so nothing was changed.";
        try { Directory.CreateDirectory(to); string t = Path.Combine(to, "minutemoth-test.tmp"); File.WriteAllText(t, ""); File.Delete(t); }
        catch (Exception x) { return "Minutemoth cannot write there: " + x.Message; }
        dir = to; Settings.Set("folder", to); path = null; pinned = false; Reload(); ToEnd(); Status(); return null;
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
        if (open && GetForegroundWindow() == Handle) Close_(); else Open();       // ContainsFocus can be true behind another program
    }
    // The window to give the keyboard back to. The taskbar does not count.
    void Remember()
    {
        IntPtr f = GetForegroundWindow(); StringBuilder s = new StringBuilder(64);
        if (f == IntPtr.Zero || f == Handle || (settings != null && f == settings.Handle)) return;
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
        bool front = GetForegroundWindow() == Handle;
        TipOff(); SaveAll(); pinned = false; open = false; Visible = false;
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
        wide = on; Sized(); Settings.Set("notes", on ? "shown" : "hidden");
        Labels(); input.Focus(); Status();
    }
    void Sized()
    {
        int bottom = Bottom, h = wide ? tall : Small;
        MinimumSize = new Size(S(420), wide ? SmallestTall : Small);
        Bounds = new Rectangle(Left, bottom - h, Width, h);
        Fit(); Arrange(); Remembered(); if (wide) ToEnd();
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
            if (input.Focused) using (Brush b = new SolidBrush(Look.Accent)) g.FillRectangle(b, field.X + S(2), field.Bottom - S(2), field.Width - S(4), S(2));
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
        toggle.Text = wide ? "\uE70D" : "\uE70E";
        bool idle = message == "";
        hint.ForeColor = idle && ContainsFocus || message.StartsWith("Saved") ? Look.Soft : Look.Warn;
        hint.Text = !idle ? message : ContainsFocus ? Chord.Pretty(hide.Key) + " hides" : "Click here to type";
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
                if (g.Success && g.Value != "[x] ") Tint(doc, from, from + 2 + g.Length, g.Value[0] == '[' ? Look.Accent : Look.Warn);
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
            if (File.Exists(path) && Lines(Notes.Read(path)) != disk) Notes.Keep(path);
            Notes.Write(path, all); loaded = all; disk = Lines(Notes.Read(path)); message = "";
        }
        catch (Exception x) { Failed("Not saved", x); return false; }
        Status(); return true;
    }
    void Failed(string what, Exception x) { message = what + ": " + x.Message; Status(); hint.Text = message; }

    static string Kind_ { get { string s = Settings.Get("format", "md"); return s == "docx" || s == "txt" ? s : "md"; } }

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
                path = Notes.Start(dir, text.Substring(1), now, Kind_); pinned = false; done = "Started a new meeting";
            }
            else
            {
                string line = Notes.Format(text == "" ? "Screenshot" : text, now);
                if (line == "") return false;                   // only "!" or "?" so far
                bool stale = path != null && !pinned && !Notes.Recent(path, now);
                if (stale) done = "Started a new meeting";
                if (path == null || stale || !File.Exists(path)) { path = Notes.Start(dir, "", now, Kind_); pinned = false; }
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
            string tidy = Notes.Tidy((path.EndsWith(".txt", StringComparison.OrdinalIgnoreCase) && !hist.Text.StartsWith("#") ? "# " : "") + hist.Text); DataObject d = new DataObject();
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
        TextBoxBase t = hist.Focused ? (TextBoxBase)hist : input;
        if (key == (Keys.Control | Keys.A)) { t.SelectAll(); return true; }
        if (key == (Keys.Control | Keys.Back)) { WordBack(t); return true; }
        foreach (Command c in commands)
            if (c.Key == key && c != global)
            {
                if ((c == save || c.Id == "key-picture") && (hist.Focused || ActiveControl is IconButton)) break;     // there, Enter is a new line or a press
                c.Go(); return true;
            }
        if (hist.Focused && NotesKey(key)) return true;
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
        Status(); if (settings != null) settings.ShowCheck();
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
        Item("Open Minutemoth", delegate { Open(); });
        Item("Open notes folder", delegate { OpenFolder(); });
        menu.Items.Add(new ToolStripSeparator());
        Item("Check that it is hidden", delegate { Check(true); });
        Item("Settings", delegate { ShowSettings(0); });
        ToolStripMenuItem auto = Item("Start with Windows", null);
        auto.Click += delegate { Autostart(!Autostart(null)); };
        menu.Opening += delegate { auto.Text = Autostart(null) ? "Stop starting with Windows" : "Start with Windows"; };
        menu.Items.Add(new ToolStripSeparator());
        Item("Quit", delegate { Quit(); });
        tray = new NotifyIcon(); tray.Icon = OwnIcon(); tray.Text = "Minutemoth"; tray.ContextMenuStrip = menu; tray.Visible = true;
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
    internal static bool Autostart(bool? on)
    {
        using (Microsoft.Win32.RegistryKey r = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run"))
        {
            if (on == true) r.SetValue("Minutemoth", "\"" + Application.ExecutablePath + "\" /quiet");
            if (on == false) r.DeleteValue("Minutemoth", false);
            return r.GetValue("Minutemoth") != null;
        }
    }
    static bool AsideStarted()      // takes over the entry from before 2.3, if it is ours
    {
        using (Microsoft.Win32.RegistryKey r = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run"))
        {
            string old = r.GetValue("Aside") as string;
            if (old == null || !old.EndsWith("\\Aside.exe\" /quiet", StringComparison.OrdinalIgnoreCase)) return false;
            r.DeleteValue("Aside", false); return true;
        }
    }
    static Icon OwnIcon()       // the one in Minutemoth.exe, at the small size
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
            object link = shell.GetType().InvokeMember("CreateShortcut", Call, null, shell, new object[] { Path.Combine(folder, "Minutemoth.lnk") });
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
        // Still the old name, so that Aside 2.2 and this never run at once on the same notes.
        wakeMsg = RegisterWindowMessage("Aside.Wake");
        using (Mutex one = new Mutex(true, "Aside.OneCopy", out first))
        {
            if (!first) { PostMessage((IntPtr)0xFFFF, wakeMsg, IntPtr.Zero, IntPtr.Zero); return; }   // already running: open it
            SetProcessDPIAware();
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
            Settings.Load();
            if (AsideStarted() || Autostart(null)) Autostart(true);       // Minutemoth.exe may have been moved
            StartMenu(Environment.GetFolderPath(Environment.SpecialFolder.Programs), Application.ExecutablePath);
            Minutemoth a = new Minutemoth();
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
