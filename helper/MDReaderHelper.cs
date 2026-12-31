// MDReader 小助手：由網頁以 mdreader: 網址呼叫，找出資料夾在電腦上的位置，
// 然後在檔案總管選取檔案，或把完整路徑放到剪貼簿。只讀取檔案清單，不執行、不修改、不連網。
// 以 Windows 內建的 .NET Framework 編譯，語法限 C# 5
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

[assembly: AssemblyTitle("MDReader 小助手")]
[assembly: AssemblyProduct("MDReader 小助手")]
[assembly: AssemblyVersion("1.0.0.0")]

namespace MDReader {

public class Sample { public string Path; public long Size, Time; }

// 網址格式：mdreader:<base64url>，內容為 UTF-8 文字，一行一欄：
// 版本、動作、資料夾代號、資料夾名稱、使用者填的位置、目標路徑、其後每行一個樣本「大小|修改時間|路徑」
public class Request {
    public string Action, Key, Name, Hint, Target;
    public List<Sample> Samples = new List<Sample>();

    // 任何網頁都可能呼叫，內容不合規定就拒絕
    public static Request Parse(string url) {
        const string scheme = "mdreader:";
        if (url == null || !url.StartsWith(scheme, StringComparison.OrdinalIgnoreCase)) throw new FormatException();
        string b = url.Substring(scheme.Length).Trim('/').Replace('-', '+').Replace('_', '/');
        b += new string('=', (4 - b.Length % 4) % 4);
        string[] f = new UTF8Encoding(false, true).GetString(Convert.FromBase64String(b)).Split('\n');
        if (f.Length < 7 || f[0] != "1") throw new FormatException();
        var r = new Request { Action = f[1], Key = f[2], Name = f[3], Hint = f[4], Target = f[5] };
        if (r.Action != "reveal" && r.Action != "copy") throw new FormatException();
        if (r.Key.Length == 0 || r.Key.Any(char.IsControl) || r.Name.Any(char.IsControl)) throw new FormatException();
        if (r.Hint != "" && !Files.IsAbsolute(r.Hint)) throw new FormatException();
        if (r.Target != "" && !Files.IsRelative(r.Target)) throw new FormatException();
        foreach (string line in f.Skip(6)) {
            string[] p = line.Split(new[] { '|' }, 3);
            if (p.Length != 3 || !Files.IsRelative(p[2])) throw new FormatException();
            r.Samples.Add(new Sample { Size = long.Parse(p[0]), Time = long.Parse(p[1]), Path = p[2] });
        }
        return r;
    }

    // 目標存在，而且所有樣本的大小與修改時間都相同，才算是同一個資料夾
    public bool Matches(string root) {
        long size, time; bool dir;
        if (!Files.Stat(root, out dir, out size, out time) || !dir) return false;
        if (Target != "" && !Files.Stat(Files.Join(root, Target), out dir, out size, out time)) return false;
        foreach (Sample s in Samples) {
            if (!Files.Stat(Files.Join(root, s.Path), out dir, out size, out time) || dir) return false;
            if (size != s.Size || Math.Abs(time - s.Time) > 2000) return false;
        }
        return true;
    }
}

public static class Files {
    [StructLayout(LayoutKind.Sequential)]
    struct AttributeData { public uint Attr, C1, C2, A1, A2, WLow, WHigh, SizeHigh, SizeLow; }
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct FindData {
        public uint Attr, C1, C2, A1, A2, W1, W2, SizeHigh, SizeLow, Tag, Reserved;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string Name;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 14)] public string Alternate;
    }
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool GetFileAttributesExW(string name, int level, out AttributeData data);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern IntPtr FindFirstFileExW(string name, int level, out FindData data, int op, IntPtr filter, int flags);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool FindNextFileW(IntPtr h, out FindData data);
    [DllImport("kernel32.dll")] static extern bool FindClose(IntPtr h);

    static readonly char[] Bad = { '\\', ':', '*', '?', '"', '<', '>', '|' };

    public static bool IsRelative(string p) {
        return p.Split('/').All(s => s != "" && s != "." && s != ".." && s.IndexOfAny(Bad) < 0 && !s.Any(char.IsControl));
    }
    public static bool IsUnc(string p) { return p.StartsWith(@"\\"); }
    public static bool IsAbsolute(string p) {
        bool drive = p.Length >= 2 && p[1] == ':' && ((p[0] | 32) >= 'a' && (p[0] | 32) <= 'z') && (p.Length == 2 || p[2] == '\\');
        if (!drive && !IsUnc(p)) return false;
        string[] rest = p.Substring(2).Split('\\');
        return rest.All(s => s != "." && s != ".." && s.IndexOfAny(Bad) < 0 && !s.Any(char.IsControl));
    }
    public static string Join(string root, string relative) {
        string r = root.TrimEnd('\\');
        return relative == "" ? (r.EndsWith(":") ? r + "\\" : r) : r + "\\" + relative.Replace('/', '\\');
    }
    // 加上前綴以支援超過 260 字的路徑
    static string Long(string p) { return IsUnc(p) ? @"\\?\UNC\" + p.Substring(2) : @"\\?\" + p; }

    public static bool Stat(string path, out bool dir, out long size, out long time) {
        AttributeData d;
        dir = false; size = time = 0;
        if (!GetFileAttributesExW(Long(Join(path, "")), 0, out d)) return false;
        dir = (d.Attr & 0x10) != 0;
        size = ((long)d.SizeHigh << 32) | d.SizeLow;
        // FILETIME（1601 年起，100 奈秒）轉為 1970 年起的毫秒，與瀏覽器的 lastModified 相同
        time = ((((long)d.WHigh << 32) | d.WLow) - 116444736000000000L) / 10000;
        return true;
    }

    // 列出子資料夾；略過捷徑式的連結（junction、symlink）避免繞圈，OneDrive 資料夾不受影響
    public static List<string> Folders(string path) {
        var list = new List<string>();
        FindData d;
        IntPtr h = FindFirstFileExW(Long(path.TrimEnd('\\')) + "\\*", 1, out d, 1, IntPtr.Zero, 2);
        if (h == new IntPtr(-1)) return list;
        try {
            do {
                if ((d.Attr & 0x10) == 0 || d.Name == "." || d.Name == "..") continue;
                if ((d.Attr & 0x400) != 0 && (d.Tag & 0x20000000) != 0) continue;
                list.Add(d.Name);
            } while (FindNextFileW(h, out d));
        } finally { FindClose(h); }
        return list;
    }
}

// 在本機磁碟由淺到深尋找，多執行緒進行。整個磁碟找完可能要一兩分鐘，
// 因此找到第一個後只再找 Grace 這麼久，看附近有沒有內容相同的另一份
public class Scanner {
    static readonly HashSet<string> SkipTop = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Windows", "Windows.old", "Program Files", "Program Files (x86)", "ProgramData", "$Recycle.Bin", "System Volume Information", "Recovery", "$WinREAgent" };
    static readonly HashSet<string> SkipAny = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "node_modules", "AppData" };

    readonly Request req;
    readonly Queue<string> queue = new Queue<string>();
    readonly List<string> found = new List<string>();
    readonly HashSet<string> tops;
    int busy;
    const int Grace = 3000;
    readonly System.Diagnostics.Stopwatch since = new System.Diagnostics.Stopwatch();
    public volatile bool Cancelled;
    public volatile int Count;
    public readonly ManualResetEvent Done = new ManualResetEvent(false);

    public Scanner(Request r, IEnumerable<string> starts) {
        req = r;
        var list = starts.ToList();
        tops = new HashSet<string>(list, StringComparer.OrdinalIgnoreCase);
        foreach (string s in list) { Check(s, null); queue.Enqueue(s); }
    }
    public static IEnumerable<string> LocalDrives() {
        return DriveInfo.GetDrives().Where(d => (d.DriveType == DriveType.Fixed || d.DriveType == DriveType.Removable) && d.IsReady).Select(d => d.Name);
    }
    public List<string> Found { get { lock (found) return new List<string>(found); } }

    // 回傳是否符合
    bool Check(string path, string name) {
        // 磁碟根目錄在瀏覽器裡的名稱不固定，一律比對內容
        if (name != null && !name.Equals(req.Name, StringComparison.OrdinalIgnoreCase)) return false;
        if (!req.Matches(path)) return false;
        lock (found) { found.Add(path); since.Start(); }
        return true;
    }
    public void Start() {
        int n = Math.Max(2, Math.Min(8, Environment.ProcessorCount)), left = n;
        for (int i = 0; i < n; i++) {
            new Thread(() => {
                try { Work(); } finally { if (Interlocked.Decrement(ref left) == 0) Done.Set(); }
            }) { IsBackground = true }.Start();
        }
    }
    void Work() {
        while (!Cancelled) {
            lock (found) if (since.ElapsedMilliseconds > Grace) return;
            string dir;
            lock (queue) {
                while (queue.Count == 0) {
                    if (busy == 0 || Cancelled) { Monitor.PulseAll(queue); return; }
                    Monitor.Wait(queue, 200);
                }
                dir = queue.Dequeue();
                busy++;
                Count++;
            }
            var next = new List<string>();
            try {
                bool top = tops.Contains(dir);
                foreach (string name in Files.Folders(dir)) {
                    string path = Files.Join(dir, name);
                    if (Check(path, name) || name[0] == '.') continue;
                    if (!SkipAny.Contains(name) && !(top && SkipTop.Contains(name))) next.Add(path);
                }
            } finally {
                lock (queue) {
                    foreach (string p in next) queue.Enqueue(p);
                    busy--;
                    Monitor.PulseAll(queue);
                }
            }
        }
    }
}

// 找到過的位置，下次不必再找
public static class Memory {
    static string FilePath { get { return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "locations.txt"); } }
    public static Dictionary<string, string> Load() {
        var map = new Dictionary<string, string>();
        try {
            foreach (string line in File.ReadAllLines(FilePath, Encoding.UTF8)) {
                string[] p = line.Split('\t');
                if (p.Length == 2 && Files.IsAbsolute(p[1])) map[p[0]] = p[1];
            }
        } catch (IOException) { } catch (UnauthorizedAccessException) { }
        return map;
    }
    public static void Save(string key, string path) {
        var map = Load();
        string old;
        if (map.TryGetValue(key, out old) && old == path) return;
        map[key] = path;
        try { File.WriteAllLines(FilePath, map.Select(p => p.Key + "\t" + p.Value).ToArray(), Encoding.UTF8); }
        catch (IOException) { } catch (UnauthorizedAccessException) { }
    }
}

class FindForm : Form {
    readonly Request req;
    readonly Scanner scan;
    readonly Label status = new Label { AutoSize = false, Dock = DockStyle.Fill };
    readonly ListBox list = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false, HorizontalScrollbar = true };
    readonly Button ok = new Button { AutoSize = true, Enabled = false };
    readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval = 200 };
    public string Result;

    public FindForm(Request r, Scanner s) {
        req = r; scan = s;
        Text = "MDReader 小助手";
        Font = new Font("Microsoft JhengHei UI", 9.5f);
        AutoScaleMode = AutoScaleMode.Font;
        ClientSize = new Size(620, 260);
        MinimumSize = new Size(420, 220);
        StartPosition = FormStartPosition.CenterScreen;
        MinimizeBox = MaximizeBox = false;
        TopMost = true;
        ok.Text = r.Action == "copy" ? "複製路徑" : "在檔案總管中顯示";
        var browse = new Button { AutoSize = true, Text = "手動選擇…" };
        var cancel = new Button { AutoSize = true, Text = "取消", DialogResult = DialogResult.Cancel };
        var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true };
        buttons.Controls.AddRange(new Control[] { ok, browse, cancel });
        var grid = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 1, RowCount = 3 };
        grid.RowStyles.Add(new RowStyle(SizeType.Absolute, Font.Height * 2 + 12));
        grid.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        grid.Controls.Add(status, 0, 0);
        grid.Controls.Add(list, 0, 1);
        grid.Controls.Add(buttons, 0, 2);
        Controls.Add(grid);
        AcceptButton = ok;
        CancelButton = cancel;
        list.SelectedIndexChanged += (o, e) => ok.Enabled = list.SelectedIndex >= 0;
        list.DoubleClick += (o, e) => Choose();
        ok.Click += (o, e) => Choose();
        browse.Click += (o, e) => Browse();
        timer.Tick += (o, e) => Tick();
        Shown += (o, e) => { Activate(); Tick(); timer.Start(); };
        FormClosed += (o, e) => { timer.Stop(); scan.Cancelled = true; };
    }
    void Finish(string path) { Result = path; DialogResult = DialogResult.OK; Close(); }
    void Choose() { if (list.SelectedItem != null) Finish((string)list.SelectedItem); }
    void Tick() {
        bool done = scan.Done.WaitOne(0);
        List<string> found = scan.Found;
        for (int i = list.Items.Count; i < found.Count; i++) list.Items.Add(found[i]);
        if (!done) {
            status.Text = "正在尋找「" + req.Name + "」的位置，已檢查 " + scan.Count.ToString("N0") + " 個資料夾…\r\n只需找一次，之後會記住。";
            return;
        }
        timer.Stop();
        if (found.Count == 1) { Finish(found[0]); return; }
        status.Text = found.Count == 0
            ? "在這台電腦的磁碟中找不到「" + req.Name + "」。\r\n若它在網路磁碟或系統資料夾中，請按「手動選擇」。"
            : "有 " + found.Count + " 個內容相同的「" + req.Name + "」，請選擇正確的一個。之後會記住。";
    }
    void Browse() {
        timer.Stop();
        using (var d = new FolderBrowserDialog { Description = "選擇在 MDReader 中開啟的「" + req.Name + "」資料夾", ShowNewFolderButton = false }) {
            if (d.ShowDialog(this) == DialogResult.OK) {
                if (req.Matches(d.SelectedPath)) { Finish(d.SelectedPath); return; }
                MessageBox.Show(this, "這個資料夾的內容和 MDReader 中的「" + req.Name + "」不同，請重新選擇。", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
        timer.Start();
    }
}

public static class Program {
    const string Title = "MDReader 小助手";
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    static extern int SHParseDisplayName(string name, IntPtr ctx, out IntPtr pidl, uint sfgaoIn, out uint sfgaoOut);
    [DllImport("shell32.dll")]
    static extern int SHOpenFolderAndSelectItems(IntPtr pidl, uint count, IntPtr items, uint flags);

    static DialogResult Say(string text, MessageBoxButtons b, MessageBoxIcon i) {
        return MessageBox.Show(text, Title, b, i, MessageBoxDefaultButton.Button1, MessageBoxOptions.DefaultDesktopOnly);
    }

    [STAThread]
    public static int Main(string[] args) {
        SetProcessDPIAware();
        Application.EnableVisualStyles();
        Request req;
        try { req = Request.Parse(args.Length == 1 ? args[0] : null); }
        catch (Exception) {
            Say("這個程式由 MDReader 的右鍵選單呼叫，不需要自行開啟。", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return 1;
        }
        bool first;
        using (var mutex = new Mutex(true, "MDReaderHelper", out first)) {
            if (!first) {
                Say("正在處理上一個要求，請先完成或關閉該視窗。", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return 1;
            }
            try {
                string root = Resolve(req);
                if (root == null) return 1;
                Memory.Save(req.Key, root);
                string path = Files.Join(root, req.Target);
                if (req.Action == "copy") Clipboard.SetDataObject(path, true, 10, 100);
                else Reveal(path);
                return 0;
            } catch (Exception e) {
                Say("無法完成：" + e.Message, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return 1;
            }
        }
    }

    static string Resolve(Request req) {
        string known;
        Memory.Load().TryGetValue(req.Key, out known);
        if (req.Hint != "") {
            // 連到網路位置會送出登入資訊，不認得的主機先問過使用者
            bool trusted = !Files.IsUnc(req.Hint) || string.Equals(req.Hint, known, StringComparison.OrdinalIgnoreCase)
                || Say("要連線到這個網路位置嗎？\r\n\r\n" + req.Hint, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;
            if (trusted && req.Matches(req.Hint)) return req.Hint;
        }
        if (known != null && req.Matches(known)) return known;
        var scan = new Scanner(req, Scanner.LocalDrives());
        scan.Start();
        if (scan.Done.WaitOne(700) && scan.Found.Count == 1) return scan.Found[0];
        using (var f = new FindForm(req, scan)) {
            Application.Run(f);
            return f.Result;
        }
    }

    // 以系統 API 選取項目，不組命令列，檔名含逗號等符號也沒問題
    static void Reveal(string path) {
        IntPtr pidl;
        uint attr;
        Marshal.ThrowExceptionForHR(SHParseDisplayName(path, IntPtr.Zero, out pidl, 0, out attr));
        try { Marshal.ThrowExceptionForHR(SHOpenFolderAndSelectItems(pidl, 0, IntPtr.Zero, 0)); }
        finally { Marshal.FreeCoTaskMem(pidl); }
    }
}
}
