using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

static class Program
{
    [DllImport("user32.dll")] static extern bool SetProcessDPIAware();

    [STAThread]
    static void Main()
    {
        SetProcessDPIAware();
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.Run(new MainForm());
    }
}

// Records 16 kHz mono audio with the built-in Windows API (no extra libraries).
sealed class Mic : IDisposable
{
    [StructLayout(LayoutKind.Sequential)]
    struct WaveFormat
    {
        public ushort Tag, Channels;
        public uint Rate, BytesPerSec;
        public ushort BlockAlign, Bits, Extra;
    }

    [StructLayout(LayoutKind.Sequential)]
    struct WaveHeader
    {
        public IntPtr Data;
        public uint Length, Recorded;
        public IntPtr User;
        public uint Flags, Loops;
        public IntPtr Next, Reserved;
    }

    [DllImport("winmm.dll")] static extern int waveInOpen(out IntPtr h, int device, ref WaveFormat f, IntPtr cb, IntPtr inst, int flags);
    [DllImport("winmm.dll")] static extern int waveInPrepareHeader(IntPtr h, IntPtr hdr, int size);
    [DllImport("winmm.dll")] static extern int waveInUnprepareHeader(IntPtr h, IntPtr hdr, int size);
    [DllImport("winmm.dll")] static extern int waveInAddBuffer(IntPtr h, IntPtr hdr, int size);
    [DllImport("winmm.dll")] static extern int waveInStart(IntPtr h);
    [DllImport("winmm.dll")] static extern int waveInReset(IntPtr h);
    [DllImport("winmm.dll")] static extern int waveInClose(IntPtr h);

    const int BlockBytes = 3200;   // 0.1 s
    const int Count = 50;
    readonly IntPtr[] headers = new IntPtr[Count];
    readonly int headerSize = Marshal.SizeOf(typeof(WaveHeader));
    IntPtr handle;
    int next;

    public Mic()
    {
        WaveFormat f = new WaveFormat();
        f.Tag = 1; f.Channels = 1; f.Rate = 16000; f.BytesPerSec = 32000; f.BlockAlign = 2; f.Bits = 16;
        if (waveInOpen(out handle, -1, ref f, IntPtr.Zero, IntPtr.Zero, 0) != 0)
            throw new InvalidOperationException("تعذر فتح الميكروفون. تأكد من توصيله ومن إذن ويندوز.");
        for (int i = 0; i < Count; i++)
        {
            WaveHeader h = new WaveHeader();
            h.Data = Marshal.AllocHGlobal(BlockBytes);
            h.Length = BlockBytes;
            headers[i] = Marshal.AllocHGlobal(headerSize);
            Marshal.StructureToPtr(h, headers[i], false);
            waveInPrepareHeader(handle, headers[i], headerSize);
            waveInAddBuffer(handle, headers[i], headerSize);
        }
        if (waveInStart(handle) != 0)
        {
            Dispose();
            throw new InvalidOperationException("تعذر بدء التسجيل.");
        }
    }

    // Returns the finished blocks in recording order.
    public List<byte[]> Read()
    {
        List<byte[]> blocks = new List<byte[]>();
        for (int n = 0; n < Count; n++)
        {
            WaveHeader h = (WaveHeader)Marshal.PtrToStructure(headers[next], typeof(WaveHeader));
            if ((h.Flags & 1) == 0) break;
            byte[] data = new byte[h.Recorded];
            Marshal.Copy(h.Data, data, 0, data.Length);
            blocks.Add(data);
            h.Flags &= ~1u;
            h.Recorded = 0;
            Marshal.StructureToPtr(h, headers[next], false);
            waveInAddBuffer(handle, headers[next], headerSize);
            next = (next + 1) % Count;
        }
        return blocks;
    }

    public void Dispose()
    {
        if (handle == IntPtr.Zero) return;
        waveInReset(handle);
        foreach (IntPtr p in headers)
        {
            if (p == IntPtr.Zero) continue;
            WaveHeader h = (WaveHeader)Marshal.PtrToStructure(p, typeof(WaveHeader));
            waveInUnprepareHeader(handle, p, headerSize);
            Marshal.FreeHGlobal(h.Data);
            Marshal.FreeHGlobal(p);
        }
        waveInClose(handle);
        handle = IntPtr.Zero;
    }
}

sealed class MainForm : Form
{
    readonly TextBox box = new TextBox();
    readonly ToolStripButton micButton;
    readonly ToolStripStatusLabel status = new ToolStripStatusLabel("جاهز - اضغط F9 وتكلم");
    readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
    readonly Queue<byte[]> jobs = new Queue<byte[]>();
    readonly Queue<byte[]> pre = new Queue<byte[]>();
    readonly List<byte[]> parts = new List<byte[]>();
    readonly string workDir = Path.Combine(Path.GetTempPath(), "VoiceNotepad-" + Process.GetCurrentProcess().Id);
    Mic mic;
    Process engine;
    string path;
    bool dirty, working;
    int silent, voiced;
    double noise = 100;

    public MainForm()
    {
        Text = "المفكرة الصوتية";
        ClientSize = new Size(900, 600);
        RightToLeft = RightToLeft.Yes;
        RightToLeftLayout = true;
        KeyPreview = true;

        box.Multiline = true;
        box.Dock = DockStyle.Fill;
        box.ScrollBars = ScrollBars.Vertical;
        box.Font = new Font("Segoe UI", 15);
        box.MaxLength = 0;
        box.AcceptsTab = true;
        box.TextChanged += delegate { dirty = true; };

        ToolStrip bar = new ToolStrip();
        bar.Font = new Font("Segoe UI", 11);
        bar.GripStyle = ToolStripGripStyle.Hidden;
        micButton = AddButton(bar, "🎤 ابدأ التسجيل (F9)", delegate { Toggle(); });
        AddButton(bar, "جديد", delegate { NewFile(); });
        AddButton(bar, "فتح", delegate { OpenFile(); });
        AddButton(bar, "حفظ", delegate { SaveFile(); });
        AddButton(bar, "نسخ الكل", delegate { if (box.TextLength > 0) Clipboard.SetText(box.Text); });

        StatusStrip strip = new StatusStrip();
        strip.Items.Add(status);
        Controls.Add(box);
        Controls.Add(bar);
        Controls.Add(strip);

        timer.Interval = 50;
        timer.Tick += delegate { Pump(); };
        KeyDown += OnKey;
        FormClosing += OnClosingForm;
        Directory.CreateDirectory(workDir);
    }

    static ToolStripButton AddButton(ToolStrip bar, string text, EventHandler click)
    {
        ToolStripButton b = new ToolStripButton(text);
        b.DisplayStyle = ToolStripItemDisplayStyle.Text;
        b.Click += click;
        bar.Items.Add(b);
        return b;
    }

    void OnKey(object sender, KeyEventArgs e)
    {
        if (e.KeyCode == Keys.F9) Toggle();
        else if (e.Control && e.KeyCode == Keys.S) SaveFile();
        else if (e.Control && e.KeyCode == Keys.O) OpenFile();
        else if (e.Control && e.KeyCode == Keys.N) NewFile();
        else if (e.Control && e.KeyCode == Keys.A) box.SelectAll();
        else return;
        e.SuppressKeyPress = true;
    }

    void Toggle()
    {
        if (mic != null)
        {
            Pump();
            timer.Stop();
            mic.Dispose();
            mic = null;
            Flush();
            micButton.Text = "🎤 ابدأ التسجيل (F9)";
            if (!working) status.Text = "جاهز";
            return;
        }
        try { mic = new Mic(); }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, Text); return; }
        pre.Clear(); parts.Clear(); silent = 0; voiced = 0; noise = 100;
        micButton.Text = "⏹ أوقف التسجيل (F9)";
        status.Text = "أستمع...";
        timer.Start();
    }

    // Splits the audio into sentences at pauses.
    void Pump()
    {
        if (mic == null) return;
        foreach (byte[] block in mic.Read())
        {
            double sum = 0;
            for (int i = 0; i + 1 < block.Length; i += 2)
            {
                double s = BitConverter.ToInt16(block, i);
                sum += s * s;
            }
            double level = Math.Sqrt(sum / Math.Max(1, block.Length / 2));
            bool speaking = level > Math.Max(260, noise * 3);
            if (parts.Count == 0)
            {
                if (speaking)
                {
                    parts.AddRange(pre);
                    pre.Clear();
                    parts.Add(block);
                    voiced = 1;
                    silent = 0;
                }
                else
                {
                    noise = 0.9 * noise + 0.1 * level;
                    pre.Enqueue(block);
                    if (pre.Count > 3) pre.Dequeue();
                }
                continue;
            }
            parts.Add(block);
            if (speaking) { voiced++; silent = 0; } else silent++;
            if (silent >= 8 || parts.Count >= 200) Flush();
        }
    }

    void Flush()
    {
        // Very short noises make the model invent words, so they are dropped.
        if (parts.Count > 0 && voiced >= 3)
        {
            MemoryStream all = new MemoryStream();
            foreach (byte[] p in parts) all.Write(p, 0, p.Length);
            jobs.Enqueue(all.ToArray());
            StartNext();
        }
        parts.Clear();
        silent = 0;
        voiced = 0;
    }

    void StartNext()
    {
        if (working || jobs.Count == 0) return;
        working = true;
        byte[] audio = jobs.Dequeue();
        status.Text = "جارٍ تحويل الكلام...";
        ThreadPool.QueueUserWorkItem(delegate
        {
            string text = "", error = null;
            try { text = Transcribe(audio); }
            catch (Exception ex) { error = ex.Message; }
            BeginInvoke((MethodInvoker)delegate
            {
                if (text.Length > 0) Insert(text);
                working = false;
                status.Text = error ?? (mic != null ? "أستمع..." : "جاهز");
                StartNext();
            });
        });
    }

    string Transcribe(byte[] pcm)
    {
        string wav = Path.Combine(workDir, "seg.wav");
        string txt = Path.Combine(workDir, "seg.txt");
        File.Delete(txt);
        using (BinaryWriter w = new BinaryWriter(File.Create(wav)))
        {
            w.Write(Encoding.ASCII.GetBytes("RIFF")); w.Write(36 + pcm.Length);
            w.Write(Encoding.ASCII.GetBytes("WAVEfmt ")); w.Write(16);
            w.Write((short)1); w.Write((short)1); w.Write(16000); w.Write(32000); w.Write((short)2); w.Write((short)16);
            w.Write(Encoding.ASCII.GetBytes("data")); w.Write(pcm.Length); w.Write(pcm);
        }
        StartEngine();
        engine.StandardInput.WriteLine("go");
        engine.StandardInput.Flush();
        if (ReadReply() != "ok" || !File.Exists(txt))
        {
            StopEngine();
            throw new InvalidOperationException("تعذر تحويل الكلام، حاول مرة أخرى");
        }
        return File.ReadAllText(txt, Encoding.UTF8).Replace("\r", " ").Replace("\n", " ").Trim();
    }

    // The engine stays running so the model is loaded only once.
    void StartEngine()
    {
        if (engine != null && !engine.HasExited) return;
        string app = Application.StartupPath;
        ProcessStartInfo info = new ProcessStartInfo(Path.Combine(app, "engine.exe"),
            "\"" + Path.Combine(app, "model.int8.onnx") + "\" \"" + Path.Combine(app, "tokens.txt") + "\"");
        info.WorkingDirectory = workDir;
        info.UseShellExecute = false;
        info.CreateNoWindow = true;
        info.RedirectStandardInput = true;
        info.RedirectStandardOutput = true;
        info.RedirectStandardError = true;
        engine = new Process();
        engine.StartInfo = info;
        engine.Start();
        engine.BeginErrorReadLine();
        if (ReadReply() != "ready")
        {
            StopEngine();
            throw new InvalidOperationException("تعذر تشغيل محرك التعرف على الصوت. أعد تثبيت البرنامج.");
        }
    }

    string ReadReply()
    {
        string line;
        while ((line = engine.StandardOutput.ReadLine()) != null)
            if (line == "ready" || line == "ok" || line == "err") return line;
        return null;
    }

    void StopEngine()
    {
        if (engine == null) return;
        try { if (!engine.HasExited) { engine.Kill(); engine.WaitForExit(2000); } }
        catch (InvalidOperationException) { }
        engine = null;
    }

    void Insert(string text)
    {
        if (text.Trim(' ', '.', '،', '!', '؟') == "سطر جديد") { box.SelectedText = "\r\n"; return; }
        int at = box.SelectionStart;
        if (at > 0 && !char.IsWhiteSpace(box.Text[at - 1])) text = " " + text;
        box.SelectedText = text;
        box.ScrollToCaret();
    }

    bool ConfirmDiscard()
    {
        if (!dirty || (box.TextLength == 0 && path == null)) return true;
        DialogResult r = MessageBox.Show(this, "هل تريد حفظ التغييرات؟", Text, MessageBoxButtons.YesNoCancel,
            MessageBoxIcon.Question, MessageBoxDefaultButton.Button1,
            MessageBoxOptions.RtlReading | MessageBoxOptions.RightAlign);
        if (r == DialogResult.Yes) return SaveFile();
        return r == DialogResult.No;
    }

    void NewFile()
    {
        if (!ConfirmDiscard()) return;
        box.Clear(); path = null; dirty = false;
    }

    void OpenFile()
    {
        if (!ConfirmDiscard()) return;
        using (OpenFileDialog d = new OpenFileDialog())
        {
            d.Filter = "ملف نصي (*.txt)|*.txt";
            if (d.ShowDialog(this) != DialogResult.OK) return;
            try { box.Text = File.ReadAllText(d.FileName, Encoding.UTF8); path = d.FileName; dirty = false; }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, Text); }
        }
    }

    bool SaveFile()
    {
        string target = path;
        if (target == null)
        {
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Filter = "ملف نصي (*.txt)|*.txt";
                d.DefaultExt = "txt";
                if (d.ShowDialog(this) != DialogResult.OK) return false;
                target = d.FileName;
            }
        }
        try { File.WriteAllText(target, box.Text, new UTF8Encoding(true)); }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, Text); return false; }
        path = target;
        dirty = false;
        status.Text = "تم الحفظ";
        return true;
    }

    void OnClosingForm(object sender, FormClosingEventArgs e)
    {
        if (mic != null) Toggle();
        if (working || jobs.Count > 0)
        {
            e.Cancel = true;
            status.Text = "انتظر حتى يكتمل تحويل الكلام ثم أغلق";
            return;
        }
        if (!ConfirmDiscard()) { e.Cancel = true; return; }
        StopEngine();
        try { Directory.Delete(workDir, true); }
        catch (IOException) { }
    }
}
