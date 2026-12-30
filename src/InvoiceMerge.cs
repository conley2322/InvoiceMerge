// 发票拼版 v15：自绘面板版（单文件，两个 DLL 已嵌入 exe；不产生任何日志文件）
// ---------------------------------------------------------------------------
// 【日常用法】双击 exe → 直接打开面板（空状态）→ 拖入 PDF 或点中间区域选文件 → 选专用/普通发票 → 自动生成并打开成品
//            把 1~N 个发票 PDF 或整个文件夹拖到 exe 图标上 → 打开面板（已选状态）→ 选类型
//
// 【静默用法】命令行模式，供脚本/程序调用（此路径零弹窗、零 UI、零文件写入）：
//            InvoiceMerge.exe <发票类型> <PDF路径...>
//              发票类型：0 / 专用发票 / 专票  → 专票模式（每张票上下复制两份，一票一页）
//                        1 / 普通发票 / 普票  → 普票模式（两两配对，上=票1 下=票2；奇数尾张下半留白）
//            每页自动裁掉四周白边（A4 上半页的电子票也能铺满半页），空白页自动跳过
//            InvoiceMerge.exe --version   版本戳（打印到控制台）
//            InvoiceMerge.exe --where     自身路径与 iTextSharp 加载来源（打印到控制台）
//
// 布局与 V4 一致：A4 竖版、边距 28pt、间距 16pt、0.5pt 灰色 4-4 裁切虚线、等比缩放居中
// 输出命名：<源目录>\专票拼版_/普票拼版_<时间戳>.pdf，生成后自动打开
// 退出码：0 成功 / 2 无有效输入（含用户取消） / 3 出错
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using iText = iTextSharp.text;             // 用别名避免与 System.Drawing.Font 等类型冲突
using iTextSharp.text.pdf;
using iParsing = iTextSharp.text.pdf.parser;   // 别名避免 Path 与 System.IO.Path 冲突

static class Program
{
    const string Ver = "v20";

    [STAThread]
    static int Main(string[] args)
    {
        // 先挂装配解析钩子，再进主流程：保证任何 iTextSharp 类型被 JIT 解析前钩子已生效
        AppDomain.CurrentDomain.AssemblyResolve += ResolveFromEmbedded;

        // 静默路径：自检参数，或「类型参数 + 文件」的命令行调用（Quicker 走这里，绝不弹窗）
        if (args.Length >= 1 && (args[0] == "--version" || args[0] == "-v" || args[0] == "--where"))
            return MainCore(args);
        if (args.Length >= 1 && LooksLikeModeArg(args[0]))
            return MainCore(args);

        return RunUi(args);
    }

    // 判断首参数是「发票类型」而不是文件路径：含路径分隔符、以 .pdf/.txt 结尾、真实存在的文件，都不算类型
    static bool LooksLikeModeArg(string s)
    {
        if (string.IsNullOrWhiteSpace(s)) return false;
        s = s.Trim();
        if (s == "0" || s == "1") return true;
        if (s.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) return false;
        if (s.EndsWith(".txt", StringComparison.OrdinalIgnoreCase)) return false;
        if (s.IndexOf('\\') >= 0 || s.IndexOf('/') >= 0) return false;
        try { if (File.Exists(s)) return false; } catch { }
        return IsTypeArg(s);
    }

    // 同目录缺 DLL 时从 exe 内嵌资源加载，实现单文件可移植
    static Assembly ResolveFromEmbedded(object sender, ResolveEventArgs e)
    {
        try
        {
            string want = new AssemblyName(e.Name).Name;
            Assembly self = Assembly.GetExecutingAssembly();
            foreach (string res in self.GetManifestResourceNames())
            {
                if (!res.EndsWith(".dll", StringComparison.OrdinalIgnoreCase)) continue;
                if (!string.Equals(Path.GetFileNameWithoutExtension(res), want, StringComparison.OrdinalIgnoreCase))
                    continue;
                using (Stream s = self.GetManifestResourceStream(res))
                {
                    if (s == null) continue;
                    byte[] buf = new byte[s.Length];
                    int off = 0;
                    while (off < buf.Length)
                    {
                        int n = s.Read(buf, off, buf.Length - off);
                        if (n <= 0) break;
                        off += n;
                    }
                    return Assembly.Load(buf);
                }
            }
        }
        catch { }
        return null;
    }

    // ===================== 交互模式（双击 / 拖放） =====================
    const string MutexName = "Local\\InvoiceMerge_SingleInstance_v1";
    const string PipeName = "InvoiceMerge_Pipe_v1";

    static int RunUi(string[] args)
    {
        // 单实例：把多个文件一起拖到 exe 图标上时，Windows 会给每个文件各启动一个进程。
        // 这里只让第一个进程开窗口，其余进程把路径通过命名管道交给它后直接退出，避免开出多个窗口。
        bool createdNew;
        Mutex mutex = null;
        try { mutex = new Mutex(true, MutexName, out createdNew); }
        catch { createdNew = true; }
        if (!createdNew)
        {
            if (ForwardArgs(args)) return 0;
            // 转发失败（旧窗口刚好退出等）：尝试重新抢锁后自己开窗口
            try { mutex = new Mutex(true, MutexName, out createdNew); }
            catch { }
        }

        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        // 拖进来的东西先展开、过滤；空参数（双击）则直接进面板空状态
        List<string> files = new List<string>();
        if (args.Length > 0)
        {
            List<string> collected = CollectFiles(args);
            if (collected.Count == 0)
            {
                MessageBox.Show("拖进来的内容里没有可用的 PDF 文件。\r\n\r\n请直接把发票 PDF（或存放 PDF 的文件夹）拖到本程序图标上。",
                    "发票拼版", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return 2;
            }
            files = ResolveInputPaths(collected.ToArray());
            if (files.Count == 0)
            {
                MessageBox.Show("没有可处理的 PDF。\r\n\r\n以「专票拼版_」「普票拼版_」开头的成品文件会被自动跳过，避免重复拼版。",
                    "发票拼版", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return 2;
            }
        }

        using (var form = new PickForm(files))
        {
            form.Shown += delegate { StartPipeServer(form); };
            form.ShowDialog();
            return form.ExitCode;
        }
    }

    // 把本次启动收到的路径发给已存在的窗口；成功返回 true
    static bool ForwardArgs(string[] args)
    {
        for (int attempt = 0; attempt < 30; attempt++)
        {
            try
            {
                using (var cli = new NamedPipeClientStream(".", PipeName, PipeDirection.Out))
                {
                    cli.Connect(200);
                    using (var sw = new StreamWriter(cli, new UTF8Encoding(false)))
                    {
                        foreach (string a in args)
                        {
                            if (string.IsNullOrWhiteSpace(a)) continue;
                            sw.WriteLine(a.Trim().Trim('"'));
                        }
                        sw.Flush();
                    }
                    return true;
                }
            }
            catch { Thread.Sleep(100); }
        }
        return false;
    }

    // 首个窗口在后台监听管道：收到后续进程转发来的路径就合并到当前窗口
    static void StartPipeServer(PickForm form)
    {
        var t = new Thread(delegate()
        {
            while (true)
            {
                try
                {
                    using (var srv = new NamedPipeServerStream(PipeName, PipeDirection.In, 4, PipeTransmissionMode.Byte, PipeOptions.None))
                    {
                        srv.WaitForConnection();
                        var lines = new List<string>();
                        using (var sr = new StreamReader(srv, Encoding.UTF8))
                        {
                            string line;
                            while ((line = sr.ReadLine()) != null)
                            {
                                line = line.Trim();
                                if (line.Length > 0) lines.Add(line);
                            }
                        }
                        if (form != null && !form.IsDisposed)
                        {
                            string[] arr = lines.ToArray();
                            try { form.BeginInvoke((Action)(delegate { form.AddExternalFiles(arr); })); }
                            catch { }
                        }
                    }
                }
                catch { Thread.Sleep(200); }
            }
        });
        t.IsBackground = true;
        t.Start();
    }

    // 展开拖入的内容：文件夹自动取其中的 PDF；其余原样保留（后续统一做存在性过滤）
    static List<string> CollectFiles(string[] args)
    {
        var list = new List<string>();
        foreach (string a in args)
        {
            if (string.IsNullOrWhiteSpace(a)) continue;
            string p = a.Trim().Trim('"');
            try
            {
                if (Directory.Exists(p))
                {
                    var found = Directory.GetFiles(p, "*.pdf");
                    Array.Sort(found, StringComparer.OrdinalIgnoreCase);
                    list.AddRange(found);
                }
                else
                {
                    list.Add(p);
                }
            }
            catch { list.Add(p); }
        }
        return list;
    }

    // ===================== 视觉令牌（换肤只改这一块） =====================
    internal static class Skin
    {
        public static Color Accent       = Color.FromArgb(47, 107, 255);   // 主色
        public static Color AccentDeep   = Color.FromArgb(24, 58, 140);    // 卡片标题
        public static Color TextStrong   = Color.FromArgb(20, 46, 110);    // 窗口标题
        public static Color TextBody     = Color.FromArgb(105, 115, 135);  // 正文灰
        public static Color TextMuted    = Color.FromArgb(150, 158, 172);  // 弱化灰
        public static Color TextFaint    = Color.FromArgb(168, 176, 189);  // 提示灰

        public static Color CardFill     = Color.FromArgb(246, 249, 255);
        public static Color CardFillHot  = Color.FromArgb(233, 241, 255);
        public static Color CardLine     = Color.FromArgb(201, 214, 245);
        public static Color CardDisabled = Color.FromArgb(247, 248, 250);
        public static Color CardDisText  = Color.FromArgb(168, 176, 189);
        public static Color CardDisSub   = Color.FromArgb(188, 194, 205);

        public static Color Surface      = Color.White;
        public static Color WindowLine   = Color.FromArgb(227, 232, 242);
        public static Color DropFill     = Color.FromArgb(250, 251, 254);
        public static Color DropLine     = Color.FromArgb(195, 211, 245);
        public static Color BarFill      = Color.FromArgb(242, 246, 254);
        public static Color BarLine      = Color.FromArgb(220, 230, 250);

        public static Color BtnLine      = Color.FromArgb(213, 220, 232);
        public static Color BtnText      = Color.FromArgb(60, 70, 88);
        public static Color BadgeText    = Color.FromArgb(150, 158, 172);
        public static Color ErrorRed     = Color.FromArgb(190, 40, 40);
        public static Color HoverTint    = Color.FromArgb(240, 244, 251);

        public static Color GhRest       = Color.FromArgb(110, 120, 140);  // GitHub 图标默认
        public static Color GhHoverBg    = Color.FromArgb(234, 240, 255);  // GitHub 图标悬停底
        public static Color TipLine      = Color.FromArgb(221, 227, 239);  // 悬停气泡描边

        public static int Radius = 12;     // 窗口圆角
    }

    // ===================== 绘图基元 =====================
    internal static class Draw
    {
        public static GraphicsPath RoundRect(RectangleF r, float radius)
        {
            var p = new GraphicsPath();
            if (radius <= 0.1f) { p.AddRectangle(r); return p; }
            float d = radius * 2f;
            if (d > r.Width) d = r.Width;
            if (d > r.Height) d = r.Height;
            p.AddArc(r.X, r.Y, d, d, 180f, 90f);
            p.AddArc(r.Right - d, r.Y, d, d, 270f, 90f);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0f, 90f);
            p.AddArc(r.X, r.Bottom - d, d, d, 90f, 90f);
            p.CloseFigure();
            return p;
        }

        public static void Fill(Graphics g, RectangleF r, float radius, Color fill)
        {
            using (GraphicsPath p = RoundRect(r, radius))
            using (var b = new SolidBrush(fill))
                g.FillPath(b, p);
        }

        public static void Stroke(Graphics g, RectangleF r, float radius, Color line, float width)
        {
            using (GraphicsPath p = RoundRect(r, radius))
            using (var pen = new Pen(line, width))
                g.DrawPath(pen, p);
        }

        // 应用图标：0..64 坐标系手绘，任意尺寸缩放
        public static void AppIcon(Graphics g, RectangleF rr)
        {
            GraphicsState st = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(rr.X, rr.Y);
            g.ScaleTransform(rr.Width / 64f, rr.Height / 64f);

            using (GraphicsPath bg = RoundRect(new RectangleF(0, 0, 64, 64), 14f))
            using (var b = new SolidBrush(Skin.Accent))
                g.FillPath(b, bg);

            using (GraphicsPath paper = RoundRect(new RectangleF(12, 7, 40, 50), 3.5f))
            using (var b = new SolidBrush(Color.White))
                g.FillPath(b, paper);

            using (var b = new SolidBrush(Color.FromArgb(228, 236, 255)))
            {
                using (GraphicsPath t1 = RoundRect(new RectangleF(16.5f, 12.5f, 31, 15), 1.8f)) g.FillPath(b, t1);
                using (GraphicsPath t2 = RoundRect(new RectangleF(16.5f, 36.5f, 31, 15), 1.8f)) g.FillPath(b, t2);
            }
            using (var b = new SolidBrush(Color.FromArgb(155, 184, 242)))
            {
                g.FillRectangle(b, 20f, 16.8f, 15f, 2.4f);
                g.FillRectangle(b, 20f, 21.8f, 21f, 2.4f);
                g.FillRectangle(b, 20f, 40.8f, 15f, 2.4f);
                g.FillRectangle(b, 20f, 45.8f, 21f, 2.4f);
            }
            using (var pen = new Pen(Skin.Accent, 2f))
            {
                pen.DashStyle = DashStyle.Custom;
                pen.DashPattern = new float[] { 1.6f, 1.3f };  // 会乘以线宽 → 视觉 3.2/2.6
                g.DrawLine(pen, 13.5f, 32f, 50.5f, 32f);
            }
            using (var b = new SolidBrush(Color.FromArgb(255, 138, 43)))
            using (var pen = new Pen(Color.White, 2.4f))
            {
                g.FillEllipse(b, 42.5f, 37.5f, 19f, 19f);
                g.DrawEllipse(pen, 42.5f, 37.5f, 19f, 19f);
            }
            var bolt = new PointF[]
            {
                new PointF(54.2f, 41.2f), new PointF(47.4f, 48.6f), new PointF(51.5f, 48.6f),
                new PointF(50.2f, 53.4f), new PointF(57.0f, 46.0f), new PointF(52.9f, 46.0f)
            };
            using (var b = new SolidBrush(Color.White))
                g.FillPolygon(b, bolt);

            g.Restore(st);
        }

        // 上传/投放图标：0..24 坐标系
        public static void Inbox(Graphics g, RectangleF rr, Color c)
        {
            GraphicsState st = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(rr.X, rr.Y);
            g.ScaleTransform(rr.Width / 24f, rr.Height / 24f);
            using (var pen = new Pen(c, 1.8f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                g.DrawLine(pen, 12f, 15.5f, 12f, 4.5f);
                g.DrawLines(pen, new PointF[] { new PointF(7.5f, 9f), new PointF(12f, 4.5f), new PointF(16.5f, 9f) });
                g.DrawLines(pen, new PointF[]
                {
                    new PointF(4f, 15.5f), new PointF(4f, 18.5f),
                    new PointF(4.5f, 19.8f), new PointF(5.8f, 20.5f), new PointF(7f, 20.5f)
                });
                g.DrawLine(pen, 4f, 20.5f, 20f, 20.5f);
                g.DrawLines(pen, new PointF[]
                {
                    new PointF(17f, 20.5f), new PointF(18.2f, 20.5f),
                    new PointF(19.5f, 19.8f), new PointF(20f, 18.5f), new PointF(20f, 15.5f)
                });
            }
            g.Restore(st);
        }

        // 专票图标：竖版票价，0..24
        public static void SpecialIcon(Graphics g, RectangleF rr, Color c)
        {
            GraphicsState st = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(rr.X, rr.Y);
            g.ScaleTransform(rr.Width / 24f, rr.Height / 24f);
            using (var pen = new Pen(c, 1.4f))
            using (GraphicsPath p = RoundRect(new RectangleF(4.5f, 2.5f, 15f, 19f), 2.2f))
                g.DrawPath(pen, p);
            using (var pen = new Pen(Color.FromArgb(155, 184, 242), 1.4f))
            {
                g.DrawLine(pen, 8f, 8f, 16f, 8f);
                g.DrawLine(pen, 8f, 12f, 16f, 12f);
                g.DrawLine(pen, 8f, 16f, 13f, 16f);
            }
            g.Restore(st);
        }

        // 普票图标：横版双联，0..24
        public static void NormalIcon(Graphics g, RectangleF rr, Color c)
        {
            GraphicsState st = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(rr.X, rr.Y);
            g.ScaleTransform(rr.Width / 24f, rr.Height / 24f);
            using (var pen = new Pen(c, 1.4f))
            using (GraphicsPath p = RoundRect(new RectangleF(2.5f, 5f, 19f, 14f), 2.2f))
                g.DrawPath(pen, p);
            using (var pen = new Pen(Color.FromArgb(155, 184, 242), 1.3f))
            {
                pen.DashStyle = DashStyle.Custom;
                pen.DashPattern = new float[] { 1.6f, 1.4f };
                g.DrawLine(pen, 12f, 5.5f, 12f, 18.5f);
                g.DrawLine(pen, 5f, 9.5f, 9.5f, 9.5f);
                g.DrawLine(pen, 14.5f, 14f, 19f, 14f);
            }
            g.Restore(st);
        }

        // 小 PDF 图标（状态条左侧）
        public static void PdfIcon(Graphics g, RectangleF rr, Color c)
        {
            GraphicsState st = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(rr.X, rr.Y);
            g.ScaleTransform(rr.Width / 24f, rr.Height / 24f);
            using (var pen = new Pen(c, 1.6f))
            using (GraphicsPath p = RoundRect(new RectangleF(4.5f, 2.5f, 15f, 19f), 2f))
                g.DrawPath(pen, p);
            using (var pen = new Pen(Color.FromArgb(155, 184, 242), 1.5f))
            {
                g.DrawLine(pen, 8f, 8.5f, 16f, 8.5f);
                g.DrawLine(pen, 8f, 13f, 16f, 13f);
            }
            g.Restore(st);
        }

        public static void Chevron(Graphics g, float cx, float cy, Color c)
        {
            using (var pen = new Pen(c, 1.6f))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                g.DrawLines(pen, new PointF[] {
                    new PointF(cx - 2.5f, cy - 4f), new PointF(cx + 2f, cy), new PointF(cx - 2.5f, cy + 4f)
                });
            }
        }

        // GitHub Octocat 标志（官方 16x16 路径转 GDI+ 贝塞尔）
        public static GraphicsPath GithubPath()
        {
            var p = new GraphicsPath();
            p.AddBezier(8f, 0f, 3.58f, 0f, 0f, 3.58f, 0f, 8f);
            p.AddBezier(0f, 8f, 0f, 11.54f, 2.29f, 14.53f, 5.47f, 15.59f);
            p.AddBezier(5.47f, 15.59f, 5.87f, 15.66f, 6.02f, 15.42f, 6.02f, 15.21f);
            p.AddBezier(6.02f, 15.21f, 6.02f, 15.02f, 6.01f, 14.39f, 6.01f, 13.72f);
            p.AddBezier(6.01f, 13.72f, 4f, 14.09f, 3.48f, 13.23f, 3.32f, 12.78f);
            p.AddBezier(3.32f, 12.78f, 3.23f, 12.55f, 2.84f, 11.84f, 2.5f, 11.65f);
            p.AddBezier(2.5f, 11.65f, 2.22f, 11.5f, 1.82f, 11.13f, 2.49f, 11.12f);
            p.AddBezier(2.49f, 11.12f, 3.12f, 11.11f, 3.57f, 11.7f, 3.72f, 11.94f);
            p.AddBezier(3.72f, 11.94f, 4.44f, 13.15f, 5.59f, 12.81f, 6.05f, 12.6f);
            p.AddBezier(6.05f, 12.6f, 6.12f, 12.08f, 6.33f, 11.73f, 6.56f, 11.53f);
            p.AddBezier(6.56f, 11.53f, 4.78f, 11.33f, 2.92f, 10.64f, 2.92f, 7.58f);
            p.AddBezier(2.92f, 7.58f, 2.92f, 6.71f, 3.23f, 5.99f, 3.74f, 5.43f);
            p.AddBezier(3.74f, 5.43f, 3.66f, 5.23f, 3.38f, 4.41f, 3.82f, 3.31f);
            p.AddBezier(3.82f, 3.31f, 3.82f, 3.31f, 4.49f, 3.1f, 6.02f, 4.13f);
            p.AddBezier(6.02f, 4.13f, 6.66f, 3.95f, 7.34f, 3.86f, 8.02f, 3.86f);
            p.AddBezier(8.02f, 3.86f, 8.7f, 3.86f, 9.38f, 3.95f, 10.02f, 4.13f);
            p.AddBezier(10.02f, 4.13f, 11.55f, 3.09f, 12.22f, 3.31f, 12.22f, 3.31f);
            p.AddBezier(12.22f, 3.31f, 12.66f, 4.41f, 12.38f, 5.23f, 12.3f, 5.43f);
            p.AddBezier(12.3f, 5.43f, 12.81f, 5.99f, 13.12f, 6.7f, 13.12f, 7.58f);
            p.AddBezier(13.12f, 7.58f, 13.12f, 10.65f, 11.25f, 11.33f, 9.47f, 11.53f);
            p.AddBezier(9.47f, 11.53f, 9.76f, 11.78f, 10.01f, 12.26f, 10.01f, 13.01f);
            p.AddBezier(10.01f, 13.01f, 10.01f, 14.08f, 10f, 14.94f, 10f, 15.21f);
            p.AddBezier(10f, 15.21f, 10f, 15.42f, 10.15f, 15.67f, 10.55f, 15.59f);
            p.AddBezier(10.55f, 15.59f, 13.806f, 14.491f, 15.999f, 11.437f, 16f, 8f);
            p.AddBezier(16f, 8f, 16f, 3.58f, 12.42f, 0f, 8f, 0f);
            p.CloseFigure();
            return p;
        }

        public static void Github(Graphics g, RectangleF rr, Color c)
        {
            GraphicsState st = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(rr.X, rr.Y);
            g.ScaleTransform(rr.Width / 16f, rr.Height / 16f);
            using (GraphicsPath p = GithubPath())
            using (var b = new SolidBrush(c))
                g.FillPath(b, p);
            g.Restore(st);
        }

        // Quicker 闪电标志（官网 32x32 logo 路径转 GDI+ 贝塞尔）
        public static GraphicsPath QuickerPath()
        {
            var p = new GraphicsPath();
            p.AddLine(5.8f, 29.5f, 14.2f, 16.5f);
            p.AddBezier(14.2f, 16.5f, 14.4f, 16.3f, 14.3f, 15.9f, 14.1f, 15.8f);
            p.AddLine(14.1f, 15.8f, 5.9f, 10.2f);
            p.AddBezier(5.9f, 10.2f, 5.6f, 10f, 5.6f, 9.6f, 5.9f, 9.4f);
            p.AddLine(5.9f, 9.4f, 16.7f, 0.6f);
            p.AddLine(16.7f, 0.6f, 22.7f, 7.1f);
            p.AddBezier(22.7f, 7.1f, 22.9f, 7.4f, 22.9f, 7.8f, 22.6f, 7.9f);
            p.AddLine(22.6f, 7.9f, 19.3f, 9.4f);
            p.AddBezier(19.3f, 9.4f, 18.9f, 9.6f, 18.9f, 10.1f, 19.2f, 10.3f);
            p.AddLine(19.2f, 10.3f, 27f, 15.6f);
            p.AddBezier(27f, 15.6f, 27.3f, 15.8f, 27.3f, 16.3f, 27f, 16.5f);
            p.AddLine(27f, 16.5f, 6.5f, 30.2f);
            p.AddBezier(6.5f, 30.2f, 6f, 30.5f, 5.5f, 30f, 5.8f, 29.5f);
            p.CloseFigure();
            return p;
        }

        public static void Quicker(Graphics g, RectangleF rr, Color c)
        {
            GraphicsState st = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(rr.X, rr.Y);
            g.ScaleTransform(rr.Width / 32f, rr.Height / 32f);
            using (GraphicsPath p = QuickerPath())
            using (var b = new SolidBrush(c))
                g.FillPath(b, p);
            g.Restore(st);
        }
    }

    // ===================== 主面板（整窗自绘） =====================
    class PickForm : Form
    {
        enum Phase { Empty, Ready, Busy, Fail }

        // 布局常量（ClientSize 720 x 420 = 左侧操作区 300 + 右侧预览区 420）
        const int CW = 300, CH = 420, PadX = 20;
        const int PreviewW = 420;
        const int TotalW = CW + PreviewW;
        const int CardW = CW - PadX * 2;
        const int CardH = 62;
        const string RepoUrl = "https://github.com/conley2322/InvoiceMerge";
        const string QuickUrl = "https://getquicker.net/Sharedaction?code=e42cf181-8242-4428-776e-08df37bc8114";

        readonly Rectangle _rcClose = new Rectangle(TotalW - PadX - 24, 16, 24, 24);
        readonly Rectangle _rcGit = new Rectangle(TotalW - PadX - 56, 16, 24, 24);
        readonly Rectangle _rcQuick = new Rectangle(TotalW - PadX - 88, 16, 24, 24);
        readonly Rectangle _rcDrop = new Rectangle(PadX, 20, CardW, 96);        // 仅空状态使用
        readonly Rectangle _rcCard1 = new Rectangle(PadX, 132, CardW, CardH);   // 空状态（禁用）
        readonly Rectangle _rcCard2 = new Rectangle(PadX, 206, CardW, CardH);
        readonly Rectangle _rcCard1R = new Rectangle(PadX, 24, CardW, CardH);   // 已选状态
        readonly Rectangle _rcCard2R = new Rectangle(PadX, 98, CardW, CardH);
        readonly Rectangle _rcGen = new Rectangle(PadX, 292, CardW, 42);
        readonly Rectangle _rcClear = new Rectangle(CW - PadX - 74 - 46, CH - 44, 40, 20);
        readonly Rectangle _rcCancel = new Rectangle(CW - PadX - 74, CH - 48, 74, 28);
        readonly Rectangle _rcPrev = new Rectangle(TotalW - PadX - 142, 42, 24, 22);
        readonly Rectangle _rcRange = new Rectangle(TotalW - PadX - 112, 42, 82, 22);
        readonly Rectangle _rcNext = new Rectangle(TotalW - PadX - 24, 42, 24, 22);
        readonly Rectangle _rcTip = new Rectangle(TotalW - PadX - 244, 48, 244, 52);
        readonly Rectangle _rcTipHit = new Rectangle(TotalW - PadX - 244, 40, 244, 60);

        // 预览用的发票条目（页号 + 来源文件名 + 识别出的类型/金额）
        class PrevInv
        {
            public int No;
            public string Name;
            public string Path;
            public int PageNo;
            public int Type;        // 0 未识别 / 1 普通发票 / 2 专用发票
            public string Amount;   // 如 "50.00"，未识别为 null
        }

        // 一页的两个格子（上/下）
        class PageSlot
        {
            public PrevInv Top;
            public PrevInv Bottom;
        }

        // 预览格子命中区（用于拖拽调换 / 右键删除）
        class SlotHit
        {
            public RectangleF Rect;
            public int Page;
            public int Slot;        // 0 上 / 1 下
            public PrevInv Inv;     // null 表示空白格
        }

        Phase _phase = Phase.Empty;
        List<string> _files = new List<string>();
        List<PrevInv> _preview = new List<PrevInv>();   // 未删除的发票（按页序展平，用于识别汇总与模式切换）
        List<PageSlot> _pages = new List<PageSlot>();   // 预览/生成用的格子布局
        bool _selSpecial;           // 当前选中的模式：true 专票 / false 普票
        readonly List<SlotHit> _slotHits = new List<SlotHit>();
        SlotHit _dragHit;           // 拖拽源格子
        SlotHit _dropHit;           // 拖拽中悬停的目标格子
        bool _invDragActive;
        Point _invDragPoint;
        int _pageOffset;            // 预览翻页起点（每屏 6 页）
        bool _hoverSlot;
        int _skipped;
        int _hover;                 // 0 无 / 1 投放区 / 2 卡1 / 3 卡2 / 4 取消 / 5 关闭 / 6 GitHub / 7 Quicker / 8 清空 / 9 上一屏 / 10 下一屏 / 11 生成
        bool _dragOver;
        bool _dragging;
        int _tipKind;               // 气泡当前显示：0 无 / 1 GitHub / 2 Quicker
        int _tipWant;               // 计时中的目标气泡
        readonly System.Windows.Forms.Timer _tipTimer = new System.Windows.Forms.Timer();
        Point _dragFrom;
        string _failText = "";
        public int ExitCode = 0;

        public PickForm(List<string> files)
        {
            if (files != null && files.Count > 0) _files = files;
            BuildWindow();
            RefreshPreview();
            _phase = _files.Count > 0 ? Phase.Ready : Phase.Empty;
        }

        void BuildWindow()
        {
            Text = "发票拼版";
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = true;
            ShowIcon = false;
            KeyPreview = true;
            AllowDrop = true;
            BackColor = Skin.Surface;
            DoubleBuffered = true;
            Font = new Font("微软雅黑", 9f);
            ClientSize = new Size(TotalW, CH);
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer
                | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);

            KeyDown += OnKeyDown;
            MouseDown += OnMouseDown;
            MouseMove += OnMouseMove;
            MouseUp += OnMouseUp;
            MouseWheel += OnMouseWheel;
            MouseLeave += delegate { _hover = 0; HideTip(); Invalidate(); };
            DragEnter += OnDragEnter;
            DragLeave += delegate { _dragOver = false; Invalidate(); };
            DragDrop += OnDragDrop;

            _tipTimer.Interval = 400;
            _tipTimer.Tick += delegate
            {
                _tipTimer.Stop();
                _tipKind = _tipWant;
                Invalidate();
            };
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= 0x20000;   // CS_DROPSHADOW：无边框窗也给一点投影
                return cp;
            }
        }

        [DllImport("dwmapi.dll")]
        static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            // Win11 上交给系统做圆角；失败（Win10/7）则退回 Region 硬裁剪
            int round = 2;  // DWMWCP_ROUND
            int hr = -1;
            try { hr = DwmSetWindowAttribute(Handle, 33, ref round, sizeof(int)); }
            catch { hr = -1; }
            if (hr != 0)
                Region = new Region(Draw.RoundRect(new RectangleF(0, 0, TotalW, CH), Skin.Radius));
        }

        // ---------- 状态 ----------
        void SetFiles(List<string> files, int skipped)
        {
            _files = files;
            _skipped = skipped;
            _pageOffset = 0;
            RefreshPreview();
            _phase = _files.Count > 0 ? Phase.Ready : Phase.Empty;
            _failText = "";
            Invalidate();
        }

        // 扫描输入文件，生成预览用的发票页清单（与 Build 的空白页规则一致），并识别类型与金额
        void RefreshPreview()
        {
            _preview = new List<PrevInv>();
            _slotHits.Clear();
            for (int fi = 0; fi < _files.Count; fi++)
            {
                PdfReader r = null;
                try
                {
                    r = new PdfReader(_files[fi]);
                    string baseName = Path.GetFileNameWithoutExtension(_files[fi]);
                    for (int p = 1; p <= r.NumberOfPages; p++)
                    {
                        if (Program.AnalyzePage(r, p) == null) continue;
                        PrevInv inv = new PrevInv();
                        inv.No = _preview.Count + 1;
                        inv.Name = r.NumberOfPages > 1 ? baseName + " #" + p : baseName;
                        inv.Path = _files[fi];
                        inv.PageNo = p;
                        Program.InvInfo info = Program.ExtractInfo(r, p);
                        inv.Type = info.Type;
                        inv.Amount = info.Amount;
                        _preview.Add(inv);
                    }
                }
                catch { }
                finally { if (r != null) { try { r.Close(); } catch { } } }
            }

            // 识别结果全是同一种类型时，自动选中对应模式
            int nSpecial = 0, nNormal = 0;
            foreach (PrevInv inv in _preview)
            {
                if (inv.Type == 2) nSpecial++;
                else if (inv.Type == 1) nNormal++;
            }
            if (nSpecial > 0 && nNormal == 0) _selSpecial = true;
            else if (nNormal > 0 && nSpecial == 0) _selSpecial = false;
            RebuildPages();
        }

        // 按当前发票顺序生成格子布局（普票两两配对 / 专票上下同票）
        void RebuildPages()
        {
            _pages = new List<PageSlot>();
            if (_selSpecial)
            {
                foreach (PrevInv inv in _preview)
                {
                    PageSlot p = new PageSlot();
                    p.Top = inv;
                    p.Bottom = inv;
                    _pages.Add(p);
                }
            }
            else
            {
                for (int i = 0; i < _preview.Count; i += 2)
                {
                    PageSlot p = new PageSlot();
                    p.Top = _preview[i];
                    p.Bottom = (i + 1 < _preview.Count) ? _preview[i + 1] : null;
                    _pages.Add(p);
                }
            }
        }

        // 拖拽/删除后同步发票清单：按页序展平，跳过被删掉的格子并重新编号
        void SyncPreviewFromPages()
        {
            List<PrevInv> list = new List<PrevInv>();
            foreach (PageSlot p in _pages)
            {
                if (p.Top != null) list.Add(p.Top);
                if (p.Bottom != null && p.Bottom != p.Top) list.Add(p.Bottom);
            }
            for (int i = 0; i < list.Count; i++) list[i].No = i + 1;
            _preview = list;
        }

        void AddPaths(string[] paths)
        {
            if (_phase == Phase.Busy) return;
            var raw = new List<string>();
            foreach (string p in paths)
            {
                if (string.IsNullOrWhiteSpace(p)) continue;
                try
                {
                    if (Directory.Exists(p))
                    {
                        var found = Directory.GetFiles(p, "*.pdf");
                        Array.Sort(found, StringComparer.OrdinalIgnoreCase);
                        raw.AddRange(found);
                    }
                    else raw.Add(p.Trim().Trim('"'));
                }
                catch { raw.Add(p); }
            }
            int before = raw.Count;
            List<string> ok = Program.ResolveInputPaths(raw.ToArray());
            int skipped = Math.Max(0, before - ok.Count);
            if (ok.Count == 0)
            {
                if (skipped > 0) SetFiles(_files, _skipped + skipped);   // 全是无效文件：保留原有选择
                return;
            }

            // 追加到已有列表（按完整路径去重）
            List<string> merged = new List<string>(_files);
            foreach (string f in ok)
            {
                string full = Path.GetFullPath(f);
                bool dup = false;
                foreach (string e in merged)
                {
                    if (string.Equals(Path.GetFullPath(e), full, StringComparison.OrdinalIgnoreCase)) { dup = true; break; }
                }
                if (!dup) merged.Add(f);
            }
            SetFiles(merged, skipped);
        }

        // 其它进程（多文件拖到 exe 图标）转发过来的路径
        public void AddExternalFiles(string[] paths)
        {
            if (IsDisposed) return;
            AddPaths(paths);
            try { Activate(); } catch { }
            Invalidate();
        }

        void ClearFiles()
        {
            if (_phase == Phase.Busy) return;
            SetFiles(new List<string>(), 0);
        }

        void PickFiles()
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = "选择要拼版的发票 PDF（可多选）";
                dlg.Filter = "PDF 文件 (*.pdf)|*.pdf";
                dlg.Multiselect = true;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                AddPaths(dlg.FileNames);
            }
        }

        // ---------- 命中 ----------
        int HitTest(Point pt)
        {
            if (_rcClose.Contains(pt)) return 5;
            if (_rcGit.Contains(pt) || (_tipKind == 1 && _rcTipHit.Contains(pt))) return 6;
            if (_rcQuick.Contains(pt) || (_tipKind == 2 && _rcTipHit.Contains(pt))) return 7;
            if (_phase == Phase.Ready)
            {
                if (_rcClear.Contains(pt)) return 8;
                if (_rcCard1R.Contains(pt)) return 2;
                if (_rcCard2R.Contains(pt)) return 3;
                if (_rcGen.Contains(pt)) return 11;
                if (PreviewPages() > 6)
                {
                    if (_rcPrev.Contains(pt)) return 9;
                    if (_rcNext.Contains(pt)) return 10;
                }
            }
            else if (_phase == Phase.Empty && _rcDrop.Contains(pt)) return 1;
            if (_rcCancel.Contains(pt) && _phase != Phase.Busy) return 4;
            return 0;
        }

        // 当前版式下的输出页数
        int PreviewPages()
        {
            return _pages.Count;
        }

        // 预览格子命中：没点到格子返回 null
        SlotHit SlotAt(Point pt)
        {
            foreach (SlotHit hit in _slotHits)
            {
                if (hit.Rect.Contains(pt)) return hit;
            }
            return null;
        }

        // 拖拽调换：两格都有票 → 互换；目标为空白格 → 移过去，原格留白
        void ApplyMove(SlotHit from, SlotHit to)
        {
            if (from == null || to == null || from.Inv == null) return;
            if (from.Page < 0 || from.Page >= _pages.Count || to.Page < 0 || to.Page >= _pages.Count) return;
            if (from.Page == to.Page && from.Slot == to.Slot) return;

            if (_selSpecial)
            {
                // 专票：整页互换（上下同票）
                if (from.Page == to.Page) return;
                PageSlot a = _pages[from.Page], b = _pages[to.Page];
                PrevInv ta = a.Top, ba = a.Bottom;
                a.Top = b.Top; a.Bottom = b.Bottom;
                b.Top = ta; b.Bottom = ba;
            }
            else
            {
                PageSlot pa = _pages[from.Page], pb = _pages[to.Page];
                PrevInv src = from.Slot == 0 ? pa.Top : pa.Bottom;
                PrevInv dst = to.Slot == 0 ? pb.Top : pb.Bottom;
                if (to.Slot == 0) pb.Top = src; else pb.Bottom = src;
                if (from.Slot == 0) pa.Top = dst; else pa.Bottom = dst;
            }
            SyncPreviewFromPages();
        }

        // 右键删除格子里的票：该格留白，其余位置不变
        void DeleteSlot(SlotHit hit)
        {
            if (hit == null || hit.Inv == null) return;
            if (hit.Page < 0 || hit.Page >= _pages.Count) return;
            PageSlot p = _pages[hit.Page];
            if (_selSpecial)
            {
                p.Top = null;
                p.Bottom = null;
            }
            else
            {
                if (hit.Slot == 0) p.Top = null; else p.Bottom = null;
            }
            SyncPreviewFromPages();
        }

        void PageStep(int delta)
        {
            int pages = PreviewPages();
            if (pages <= 6) return;
            int maxOff = ((pages + 5) / 6 - 1) * 6;
            int off = _pageOffset + delta;
            if (off < 0) off = 0;
            if (off > maxOff) off = maxOff;
            if (off != _pageOffset) { _pageOffset = off; Invalidate(); }
        }

        void OnMouseWheel(object sender, MouseEventArgs e)
        {
            if (_phase != Phase.Ready) return;
            PageStep(e.Delta > 0 ? -3 : 3);
        }

        void HideTip()
        {
            _tipTimer.Stop();
            _tipWant = 0;
            if (_tipKind != 0) { _tipKind = 0; Invalidate(); }
        }

        void OpenRepo()
        {
            try { Process.Start(new ProcessStartInfo(RepoUrl) { UseShellExecute = true }); }
            catch { }
        }

        void OpenQuicker()
        {
            try { Process.Start(new ProcessStartInfo(QuickUrl) { UseShellExecute = true }); }
            catch { }
        }

        void OnMouseMove(object sender, MouseEventArgs e)
        {
            if (_dragging)
            {
                HideTip();
                Location = new Point(Location.X + (e.X - _dragFrom.X), Location.Y + (e.Y - _dragFrom.Y));
                return;
            }
            if (_dragHit != null)
            {
                if (!_invDragActive && (Math.Abs(e.X - _dragFrom.X) > 4 || Math.Abs(e.Y - _dragFrom.Y) > 4))
                    _invDragActive = true;
                if (_invDragActive)
                {
                    _invDragPoint = e.Location;
                    _dropHit = SlotAt(e.Location);
                    Invalidate();
                    return;
                }
            }
            int h = HitTest(e.Location);
            SlotHit sh = _phase == Phase.Ready ? SlotAt(e.Location) : null;
            bool overSlot = sh != null && sh.Inv != null;
            if (h != _hover || overSlot != (_hoverSlot))
            {
                _hoverSlot = overSlot;
                if (h == 6 || h == 7)
                {
                    int want = h == 6 ? 1 : 2;
                    if (_tipKind != want)
                    {
                        if (_tipKind != 0) { _tipKind = 0; Invalidate(); }
                        if (_tipWant != want)
                        {
                            _tipWant = want;
                            _tipTimer.Stop();
                            _tipTimer.Start();
                        }
                    }
                }
                else HideTip();
                _hover = h;
                Cursor = overSlot ? Cursors.SizeAll : (h == 0 ? Cursors.Default : Cursors.Hand);
                Invalidate();
            }
        }

        Program.PageRef MakeRef(PrevInv inv)
        {
            Program.PageRef pr = new Program.PageRef();
            if (inv != null)
            {
                pr.Path = inv.Path;
                pr.PageNo = inv.PageNo;
            }
            return pr;
        }

        void OnMouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Right)
            {
                if (_phase == Phase.Ready)
                {
                    SlotHit hit = SlotAt(e.Location);
                    if (hit != null && hit.Inv != null)
                    {
                        DeleteSlot(hit);
                        Invalidate();
                    }
                }
                return;
            }
            if (e.Button != MouseButtons.Left) return;
            _dragFrom = e.Location;
            if (_phase == Phase.Ready)
            {
                SlotHit hit = SlotAt(e.Location);
                if (hit != null && hit.Inv != null)
                {
                    _dragHit = hit;
                    _dropHit = null;
                    _invDragActive = false;
                    _invDragPoint = e.Location;
                    return;
                }
            }
            if (HitTest(e.Location) == 0)
            {
                _dragging = true;
                return;
            }
        }

        void OnMouseUp(object sender, MouseEventArgs e)
        {
            if (_dragging) { _dragging = false; return; }
            if (_dragHit != null)
            {
                SlotHit from = _dragHit;
                bool active = _invDragActive;
                _dragHit = null;
                _dropHit = null;
                _invDragActive = false;
                if (active)
                {
                    SlotHit to = SlotAt(e.Location);
                    if (to != null) ApplyMove(from, to);
                    Invalidate();
                    return;
                }
            }
            int h = HitTest(e.Location);
            if (h == 5) { HideTip(); Close(); return; }
            if (h == 6) { HideTip(); OpenRepo(); return; }
            if (h == 7) { HideTip(); OpenQuicker(); return; }
            if (h == 4) { Close(); return; }
            if (h == 1) { PickFiles(); return; }
            if (h == 8) { ClearFiles(); return; }
            if (h == 9) { PageStep(-3); return; }
            if (h == 10) { PageStep(3); return; }
            if (h == 2) { SelectMode(true); return; }
            if (h == 3) { SelectMode(false); return; }
            if (h == 11) { Run(_selSpecial); return; }
        }

        void SelectMode(bool special)
        {
            if (_phase != Phase.Ready) return;
            if (_selSpecial != special)
            {
                _selSpecial = special;
                _pageOffset = 0;
                RebuildPages();
                Invalidate();
            }
        }

        void OnKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape) { Close(); return; }
            if (_phase != Phase.Ready) return;
            if (e.KeyCode == Keys.D1 || e.KeyCode == Keys.NumPad1) SelectMode(true);
            else if (e.KeyCode == Keys.D2 || e.KeyCode == Keys.NumPad2) SelectMode(false);
            else if (e.KeyCode == Keys.Enter) Run(_selSpecial);
        }

        void OnDragEnter(object sender, DragEventArgs e)
        {
            HideTip();
            if (e.Data != null && e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effect = DragDropEffects.Copy;
                _dragOver = true;
                Invalidate();
            }
        }

        void OnDragDrop(object sender, DragEventArgs e)
        {
            _dragOver = false;
            if (e.Data == null || !e.Data.GetDataPresent(DataFormats.FileDrop)) { Invalidate(); return; }
            var arr = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (arr != null) AddPaths(arr);
            Invalidate();
        }

        // ---------- 主流程 ----------
        void Run(bool special)
        {
            HideTip();
            _phase = Phase.Busy;
            _hover = 0;
            Invalidate();
            Update();
            Application.DoEvents();

            try
            {
                // 按预览里的格子布局拼版（支持拖拽调换、留白、删除后的自定义排布）
                List<Program.PageRef> slots = new List<Program.PageRef>();
                foreach (PageSlot pg in _pages)
                {
                    slots.Add(MakeRef(pg.Top));
                    slots.Add(MakeRef(pg.Bottom));
                }
                int invoiceCount = 0, outPages = 0;
                byte[] bytes = Program.BuildLayout(slots, ref invoiceCount, ref outPages);

                if (bytes.Length < 2000)
                    throw new Exception("生成结果仅 " + bytes.Length + " 字节，已阻止写入。");

                using (PdfReader v = new PdfReader(bytes))
                {
                    int n = v.NumberOfPages;
                    v.Close();
                    if (n != outPages)
                        throw new Exception("自校验失败：预期 " + outPages + " 页，实际 " + n + " 页。");
                }

                string dir = Path.GetDirectoryName(Path.GetFullPath(_files[0]));
                if (string.IsNullOrEmpty(dir)) dir = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string outPath = Path.Combine(dir,
                    (special ? "专票拼版_" : "普票拼版_") + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".pdf");
                File.WriteAllBytes(outPath, bytes);

                ExitCode = 0;
                try { Process.Start(new ProcessStartInfo(outPath) { UseShellExecute = true }); }
                catch { }
                Close();
            }
            catch (Exception ex)
            {
                ExitCode = 3;
                _failText = ex.Message;
                _phase = Phase.Fail;
                Invalidate();
            }
        }

        // ---------- 绘制 ----------
        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit;
            g.Clear(Skin.Surface);

            // 外框
            Draw.Stroke(g, new RectangleF(0.5f, 0.5f, TotalW - 1f, CH - 1f), Skin.Radius, Skin.WindowLine, 1f);

            DrawHeader(g);

            if (_phase == Phase.Empty) DrawEmpty(g);
            else if (_phase == Phase.Ready) DrawReady(g);
            else if (_phase == Phase.Busy) DrawBusy(g);
            else DrawFail(g);

            if (_phase == Phase.Empty || _phase == Phase.Ready)
            {
                _slotHits.Clear();
                DrawPreview(g);
            }

            if (_phase != Phase.Busy) DrawFooter(g);

            if (_invDragActive && _dragHit != null) DrawDragGhost(g);

            DrawTip(g);   // 最上层
        }

        void DrawHeader(Graphics g)
        {
            // GitHub 图标
            bool ghot = _hover == 6;
            if (ghot) Draw.Fill(g, _rcGit, 6f, Skin.GhHoverBg);
            Draw.Github(g, new RectangleF(_rcGit.X + 3.5f, _rcGit.Y + 3.5f, 17f, 17f),
                ghot ? Skin.Accent : Skin.GhRest);

            // Quicker 图标
            bool qhot = _hover == 7;
            if (qhot) Draw.Fill(g, _rcQuick, 6f, Skin.GhHoverBg);
            Draw.Quicker(g, new RectangleF(_rcQuick.X + 3.5f, _rcQuick.Y + 3.5f, 17f, 17f),
                qhot ? Skin.Accent : Skin.GhRest);

            // 关闭按钮
            if (_hover == 5)
                Draw.Fill(g, _rcClose, 6f, Skin.HoverTint);
            using (var pen = new Pen(Skin.TextMuted, 1.3f))
            {
                pen.StartCap = LineCap.Round; pen.EndCap = LineCap.Round;
                float cx = _rcClose.X + _rcClose.Width / 2f, cy = _rcClose.Y + _rcClose.Height / 2f;
                g.DrawLine(pen, cx - 4f, cy - 4f, cx + 4f, cy + 4f);
                g.DrawLine(pen, cx + 4f, cy - 4f, cx - 4f, cy + 4f);
            }
        }

        // 左侧投放区（仅空状态）
        void DrawDropZone(Graphics g)
        {
            bool hot = _dragOver || _hover == 1;
            Draw.Fill(g, _rcDrop, 10f, hot ? Color.FromArgb(243, 247, 255) : Skin.DropFill);
            using (GraphicsPath p = Draw.RoundRect(_rcDrop, 10f))
            using (var pen = new Pen(hot ? Skin.Accent : Skin.DropLine, 1.5f))
            {
                pen.DashStyle = DashStyle.Custom;
                pen.DashPattern = new float[] { 2.2f, 1.8f };
                g.DrawPath(pen, p);
            }

            Draw.Inbox(g, new RectangleF(CW / 2f - 12f, _rcDrop.Y + 10f, 24f, 24f), Skin.Accent);
            using (var f = new Font("微软雅黑", 9.5f, FontStyle.Bold))
            using (var b = new SolidBrush(Skin.AccentDeep))
            {
                StringFormat sf = Center();
                g.DrawString(_dragOver ? "松开即可添加" : "拖入发票 PDF，或点击选择", f, b,
                    new RectangleF(_rcDrop.X, _rcDrop.Y + 40f, _rcDrop.Width, 20f), sf);
            }
            using (var f = new Font("微软雅黑", 8f))
            using (var b = new SolidBrush(Skin.TextMuted))
            {
                StringFormat sf = Center();
                g.DrawString("支持多选，也可以直接拖整个文件夹", f, b,
                    new RectangleF(_rcDrop.X, _rcDrop.Y + 62f, _rcDrop.Width, 18f), sf);
            }
        }

        void DrawEmpty(Graphics g)
        {
            DrawDropZone(g);
            DrawCard(g, _rcCard1, true, false, false, 1, "专用发票", "一票一页，上下同票");
            DrawCard(g, _rcCard2, false, false, false, 2, "普通发票", "两两配对，一页两张");
        }

        void DrawReady(Graphics g)
        {
            DrawCard(g, _rcCard1R, true, _hover == 2, _selSpecial, 1, "专用发票", "一票一页，上下同票");
            DrawCard(g, _rcCard2R, false, _hover == 3, !_selSpecial, 2, "普通发票", "两两配对，一页两张");

            // 识别结果：类型 + 合计金额
            int nSpecial = 0, nNormal = 0;
            decimal total = 0m;
            bool hasAmt = false;
            foreach (PrevInv inv in _preview)
            {
                if (inv.Type == 2) nSpecial++;
                else if (inv.Type == 1) nNormal++;
                if (inv.Amount != null)
                {
                    decimal v;
                    if (decimal.TryParse(inv.Amount, NumberStyles.Number, CultureInfo.InvariantCulture, out v))
                    {
                        total += v;
                        hasAmt = true;
                    }
                }
            }
            int nUnknown = _preview.Count - nSpecial - nNormal;

            string recog;
            Color rcColor;
            if (nSpecial + nNormal == 0)
            {
                recog = "未识别到发票类型，请手动选择";
                rcColor = Skin.TextFaint;
            }
            else if (nSpecial > 0 && nNormal > 0)
            {
                recog = "含专票 " + nSpecial + " 张、普票 " + nNormal + " 张，建议分开拼版";
                rcColor = Color.FromArgb(180, 120, 40);
            }
            else if (nNormal > 0)
            {
                recog = "识别：普通发票 " + nNormal + " 张";
                rcColor = Skin.TextBody;
            }
            else
            {
                recog = "识别：专用发票 " + nSpecial + " 张";
                rcColor = Skin.TextBody;
            }
            if (nUnknown > 0 && nSpecial + nNormal > 0) recog += "（" + nUnknown + " 张未识别）";

            using (var f = new Font("微软雅黑", 8.25f))
            using (var b = new SolidBrush(rcColor))
            using (var sf = new StringFormat())
            {
                sf.Trimming = StringTrimming.EllipsisCharacter;
                sf.FormatFlags = StringFormatFlags.NoWrap;
                g.DrawString(recog, f, b, new RectangleF(PadX, 180f, CardW, 18f), sf);
            }
            if (hasAmt)
            {
                using (var f = new Font("微软雅黑", 9.5f, FontStyle.Bold))
                using (var b = new SolidBrush(Skin.AccentDeep))
                    g.DrawString("合计 ¥" + total.ToString("0.00", CultureInfo.InvariantCulture), f, b, PadX, 204f);
            }
            if (_skipped > 0)
            {
                using (var f = new Font("微软雅黑", 8f))
                using (var b = new SolidBrush(Color.FromArgb(180, 120, 40)))
                    g.DrawString("已跳过 " + _skipped + " 个（成品文件或非 PDF）", f, b, PadX, 232f);
            }

            // 生成按钮
            bool ghot = _hover == 11;
            Draw.Fill(g, _rcGen, 8f, ghot ? Color.FromArgb(36, 92, 235) : Skin.Accent);
            using (var f = new Font("微软雅黑", 10f, FontStyle.Bold))
            using (var b = new SolidBrush(Color.White))
            {
                StringFormat sf = Center();
                g.DrawString(_selSpecial ? "生成拼版（专用发票）" : "生成拼版（普通发票）", f, b, _rcGen, sf);
            }
        }

        void DrawCard(Graphics g, Rectangle rc, bool special, bool hot, bool selected, int index, string title, string desc)
        {
            bool on = _phase == Phase.Ready;
            Color fill = !on ? Skin.CardDisabled : ((selected || hot) ? Skin.CardFillHot : Skin.CardFill);
            Color line = !on ? Color.FromArgb(230, 234, 242) : ((selected || hot) ? Skin.Accent : Skin.CardLine);

            Draw.Fill(g, rc, 9f, fill);
            Draw.Stroke(g, rc, 9f, line, (selected || hot) ? 2f : 1f);

            RectangleF iconRc = new RectangleF(rc.X + 14, rc.Y + (rc.Height - 26) / 2f, 26, 26);
            if (special) Draw.SpecialIcon(g, iconRc, on ? Skin.Accent : Skin.CardDisSub);
            else Draw.NormalIcon(g, iconRc, on ? Skin.Accent : Skin.CardDisSub);

            RectangleF trc = new RectangleF(rc.X + 52, rc.Y + 12f, rc.Width - 110, 18f);
            using (var f = new Font("微软雅黑", 9.75f, FontStyle.Bold))
            using (var b = new SolidBrush(on ? Skin.AccentDeep : Skin.CardDisText))
                g.DrawString(title, f, b, trc);

            using (var f = new Font("微软雅黑", 8.25f))
            using (var b = new SolidBrush(on ? Color.FromArgb(110, 120, 140) : Skin.CardDisSub))
                g.DrawString(desc, f, b, new RectangleF(rc.X + 52, rc.Y + 34f, rc.Width - 110, 18f));

            // 快捷键徽章（选中时实心）
            RectangleF br = new RectangleF(rc.Right - 52, rc.Y + (rc.Height - 22) / 2f, 22, 22);
            if (selected) Draw.Fill(g, br, 6f, Skin.Accent);
            else if (on) Draw.Fill(g, br, 6f, Color.White);
            Draw.Stroke(g, br, 6f, !on ? Color.FromArgb(232, 236, 243) : (selected ? Skin.Accent : Skin.CardLine), 1f);
            using (var f = new Font("微软雅黑", 8.25f))
            using (var b = new SolidBrush(!on ? Color.FromArgb(198, 203, 213) : (selected ? Color.White : Skin.Accent)))
            {
                StringFormat sf = Center();
                g.DrawString(index.ToString(), f, b, br, sf);
            }

            if (on) Draw.Chevron(g, rc.Right - 20f, rc.Y + rc.Height / 2f, selected ? Skin.Accent : Color.FromArgb(170, 190, 235));
        }

        void DrawBusy(Graphics g)
        {
            using (var f = new Font("微软雅黑", 10.5f, FontStyle.Bold))
            using (var b = new SolidBrush(Skin.TextStrong))
            {
                StringFormat sf = Center();
                g.DrawString("正在生成拼版…", f, b, new RectangleF(PadX, CH / 2f - 30f, CardW, 26f), sf);
            }
            using (var f = new Font("微软雅黑", 8.25f))
            using (var b = new SolidBrush(Skin.TextMuted))
            {
                StringFormat sf = Center();
                g.DrawString("页数较多时需要几秒，请不要关闭窗口", f, b,
                    new RectangleF(PadX, CH / 2f + 2f, CardW, 20f), sf);
            }
        }

        void DrawFail(Graphics g)
        {
            using (var f = new Font("微软雅黑", 9f, FontStyle.Bold))
            using (var b = new SolidBrush(Skin.ErrorRed))
                g.DrawString("处理失败", f, b, PadX, 96f);

            using (var f = new Font("微软雅黑", 8.25f))
            using (var b = new SolidBrush(Skin.TextBody))
                g.DrawString(_failText, f, b, new RectangleF(PadX, 122f, CardW, 180f));
        }

        void DrawFooter(Graphics g)
        {
            string hint;
            if (_phase == Phase.Empty) hint = "添加文件后才能选择发票类型";
            else if (_phase == Phase.Fail) hint = "按 Esc 或点取消关闭";
            else hint = "拖拽调换 · 右键删除 · Enter 生成";

            using (var f = new Font("微软雅黑", 8.25f))
            using (var b = new SolidBrush(Skin.TextFaint))
                g.DrawString(hint, f, b, PadX, 380f);

            if (_phase == Phase.Ready)
            {
                bool chot = _hover == 8;
                using (var f = new Font("微软雅黑", 8.25f))
                using (var b = new SolidBrush(chot ? Skin.Accent : Skin.TextMuted))
                {
                    StringFormat sf = Center();
                    g.DrawString("清空", f, b, _rcClear, sf);
                }
            }

            bool hot = _hover == 4;
            Draw.Fill(g, _rcCancel, 6f, hot ? Skin.HoverTint : Color.White);
            Draw.Stroke(g, _rcCancel, 6f, hot ? Color.FromArgb(190, 202, 222) : Skin.BtnLine, 1f);
            using (var f = new Font("微软雅黑", 9f))
            using (var b = new SolidBrush(Skin.BtnText))
            {
                StringFormat sf = Center();
                g.DrawString(_phase == Phase.Fail ? "关闭" : "取消", f, b, _rcCancel, sf);
            }
        }

        void DrawTip(Graphics g)
        {
            if (_tipKind == 0) return;
            Draw.Fill(g, _rcTip, 8f, Color.White);
            Draw.Stroke(g, _rcTip, 8f, Skin.TipLine, 1f);

            string t1 = _tipKind == 1 ? "在 GitHub 上查看源码" : "在 Quicker 动作库查看";
            string t2 = _tipKind == 1 ? "github.com/conley2322/InvoiceMerge" : "getquicker.net · 一键A4发票拼版";
            using (var f = new Font("微软雅黑", 9f, FontStyle.Bold))
            using (var b = new SolidBrush(Skin.TextStrong))
                g.DrawString(t1, f, b, _rcTip.X + 12f, _rcTip.Y + 9f);
            using (var f = new Font("微软雅黑", 8f))
            using (var b = new SolidBrush(Skin.TextMuted))
                g.DrawString(t2, f, b, _rcTip.X + 12f, _rcTip.Y + 28f);

            using (var pen = new Pen(Skin.TextMuted, 1.2f))
            {
                pen.StartCap = LineCap.Round; pen.EndCap = LineCap.Round;
                float ax = _rcTip.Right - 18f, ay = _rcTip.Y + 17f;
                g.DrawLine(pen, ax - 3.5f, ay + 3.5f, ax + 3f, ay - 3f);
                g.DrawLine(pen, ax - 2.6f, ay - 3.2f, ax + 3.2f, ay - 3.2f);
                g.DrawLine(pen, ax + 3.2f, ay - 3.2f, ax + 3.2f, ay + 2.8f);
            }
        }

        static StringFormat Center()
        {
            var sf = new StringFormat();
            sf.Alignment = StringAlignment.Center;
            sf.LineAlignment = StringAlignment.Center;
            sf.Trimming = StringTrimming.EllipsisCharacter;
            sf.FormatFlags = StringFormatFlags.NoWrap;
            return sf;
        }

        // ---------- 拼版预览（右侧） ----------
        void DrawPreview(Graphics g)
        {
            using (var pen = new Pen(Skin.WindowLine, 1f))
                g.DrawLine(pen, CW + 2f, 16f, CW + 2f, CH - 16f);

            float x0 = CW + 20f, w = PreviewW - 40f;
            using (var f = new Font("微软雅黑", 11.5f, FontStyle.Bold))
            using (var b = new SolidBrush(Skin.TextStrong))
                g.DrawString("拼版预览", f, b, x0, 18f);

            if (_phase == Phase.Empty || _pages.Count == 0 || _preview.Count == 0)
            {
                using (var f = new Font("微软雅黑", 8.25f))
                using (var b = new SolidBrush(Skin.TextFaint))
                {
                    StringFormat sf = Center();
                    g.DrawString(_phase == Phase.Empty ? "添加文件后在这里预览拼版效果" : "没有可用的发票页",
                        f, b, new RectangleF(x0, 160f, w, 40f), sf);
                }
                return;
            }

            bool special = _selSpecial;   // 点击卡片选中后预览对应版式
            int invCount = _preview.Count;
            int pages = _pages.Count;

            // 模式标签：紧跟标题右侧（不再占用右上角图标区）
            float titleW;
            using (var tf = new Font("微软雅黑", 11.5f, FontStyle.Bold))
                titleW = g.MeasureString("拼版预览", tf).Width;
            RectangleF tagRc = new RectangleF(x0 + titleW + 6f, 22f, 62f, 20f);
            Draw.Fill(g, tagRc, 10f, Skin.CardFillHot);
            using (var f = new Font("微软雅黑", 8.25f, FontStyle.Bold))
            using (var b = new SolidBrush(Skin.AccentDeep))
            {
                StringFormat sf = Center();
                g.DrawString(special ? "专用发票" : "普通发票", f, b, tagRc, sf);
            }

            // 副标题：文件数 · 票数 → 页数
            string sub = _files.Count + " 个文件 · " + invCount + " 张票 → " + pages + " 页 A4";
            float subW = pages > 6 ? (_rcPrev.X - x0 - 8f) : w;
            using (var f = new Font("微软雅黑", 8.25f))
            using (var b = new SolidBrush(Skin.TextMuted))
            using (var sf = new StringFormat())
            {
                sf.Trimming = StringTrimming.EllipsisCharacter;
                sf.FormatFlags = StringFormatFlags.NoWrap;
                g.DrawString(sub, f, b, new RectangleF(x0, 44f, subW, 18f), sf);
            }

            // 翻页控件（超过 6 页才显示）
            if (pages > 6)
            {
                int maxOff = ((pages + 5) / 6 - 1) * 6;
                if (_pageOffset > maxOff) _pageOffset = maxOff;
                if (_pageOffset < 0) _pageOffset = 0;

                bool hotPrev = _hover == 9, hotNext = _hover == 10;
                Draw.Fill(g, _rcPrev, 5f, hotPrev ? Skin.HoverTint : Color.White);
                Draw.Stroke(g, _rcPrev, 5f, hotPrev ? Skin.Accent : Skin.BtnLine, 1f);
                Draw.Fill(g, _rcNext, 5f, hotNext ? Skin.HoverTint : Color.White);
                Draw.Stroke(g, _rcNext, 5f, hotNext ? Skin.Accent : Skin.BtnLine, 1f);

                float py = _rcPrev.Y + _rcPrev.Height / 2f;
                using (var pen = new Pen(_pageOffset > 0 ? Skin.BtnText : Skin.CardDisSub, 1.5f))
                {
                    pen.StartCap = LineCap.Round; pen.EndCap = LineCap.Round; pen.LineJoin = LineJoin.Round;
                    float pcx = _rcPrev.X + _rcPrev.Width / 2f;
                    g.DrawLines(pen, new PointF[] {
                        new PointF(pcx + 2.5f, py - 4f), new PointF(pcx - 2f, py), new PointF(pcx + 2.5f, py + 4f)
                    });
                    float ncx = _rcNext.X + _rcNext.Width / 2f;
                    g.DrawLines(pen, new PointF[] {
                        new PointF(ncx - 2.5f, py - 4f), new PointF(ncx + 2f, py), new PointF(ncx - 2.5f, py + 4f)
                    });
                }
                int shownEnd = Math.Min(pages, _pageOffset + 6);
                using (var f = new Font("微软雅黑", 8f))
                using (var b = new SolidBrush(Skin.TextMuted))
                {
                    StringFormat sf = Center();
                    g.DrawString((_pageOffset + 1) + "-" + shownEnd + " / " + pages + " 页", f, b, _rcRange, sf);
                }
            }

            const float tw = 96f, th = 136f, gapX = 16f, capH = 14f, gapY = 8f;
            float gridW = tw * 3f + gapX * 2f;
            float sx0 = x0 + (w - gridW) / 2f;
            float sy0 = 84f;
            for (int i = 0; i < 6; i++)
            {
                int p = _pageOffset + i + 1;
                if (p > pages) break;
                int row = i / 3, col = i % 3;
                float sx = sx0 + col * (tw + gapX);
                float sy = sy0 + row * (th + capH + gapY);
                DrawThumb(g, new RectangleF(sx, sy, tw, th), p - 1, p);

                // 拖拽中：悬停在可放置的格子上时高亮提示
                if (_invDragActive && _dropHit != null && _dropHit.Page == p - 1 && !SameSlot(_dropHit, _dragHit))
                {
                    Draw.Fill(g, _dropHit.Rect, 3f, Color.FromArgb(60, 47, 107, 255));
                    Draw.Stroke(g, _dropHit.Rect, 3f, Skin.Accent, 2.5f);
                }
            }
        }

        static bool SameSlot(SlotHit a, SlotHit b)
        {
            return a != null && b != null && a.Page == b.Page && a.Slot == b.Slot;
        }

        void DrawThumb(Graphics g, RectangleF rc, int pageIdx, int pageNo)
        {
            Draw.Fill(g, rc, 3f, Color.White);
            Draw.Stroke(g, rc, 3f, Skin.CardLine, 1f);

            PageSlot pg = _pages[pageIdx];
            float pad = 5f, mid = rc.Y + rc.Height / 2f;
            float slotH = (rc.Height - pad * 2f - 8f) / 2f;
            RectangleF s1 = new RectangleF(rc.X + pad, rc.Y + pad, rc.Width - pad * 2f, slotH);
            RectangleF s2 = new RectangleF(rc.X + pad, rc.Bottom - pad - slotH, rc.Width - pad * 2f, slotH);
            SlotHit h1 = new SlotHit();
            h1.Rect = s1;
            h1.Page = pageIdx;
            h1.Slot = 0;
            h1.Inv = pg.Top;
            _slotHits.Add(h1);
            SlotHit h2 = new SlotHit();
            h2.Rect = s2;
            h2.Page = pageIdx;
            h2.Slot = 1;
            h2.Inv = pg.Bottom;
            _slotHits.Add(h2);
            DrawSlot(g, s1, pg.Top);
            DrawSlot(g, s2, pg.Bottom);

            using (var pen = new Pen(Color.FromArgb(190, 198, 214), 0.8f))
            {
                pen.DashStyle = DashStyle.Custom;
                pen.DashPattern = new float[] { 2.2f, 1.8f };
                g.DrawLine(pen, rc.X + 2f, mid, rc.Right - 2f, mid);
            }

            using (var f = new Font("微软雅黑", 7.5f))
            using (var b = new SolidBrush(Skin.TextMuted))
            {
                StringFormat sf = Center();
                g.DrawString("第 " + pageNo + " 页", f, b,
                    new RectangleF(rc.X, rc.Bottom + 1f, rc.Width, 14f), sf);
            }
        }

        // 拖拽中的半透明幽灵 + 操作提示（松开即消失）
        void DrawDragGhost(Graphics g)
        {
            if (_dragHit == null || _dragHit.Inv == null) return;
            string hint;
            if (_dropHit == null || SameSlot(_dropHit, _dragHit)) hint = "拖到其他格子";
            else if (_dropHit.Inv == null) hint = "松开放到这里";
            else hint = "松开交换位置";

            RectangleF rc = new RectangleF(_invDragPoint.X - 46f, _invDragPoint.Y - 22f, 92f, 44f);
            using (GraphicsPath p = Draw.RoundRect(rc, 6f))
            using (var b = new SolidBrush(Color.FromArgb(205, 47, 107, 255)))
                g.FillPath(b, p);
            using (var f = new Font("微软雅黑", 8.5f, FontStyle.Bold))
            using (var b = new SolidBrush(Color.White))
            using (var sf = Center())
            {
                g.DrawString("票 " + _dragHit.Inv.No, f, b,
                    new RectangleF(rc.X, rc.Y + 3f, rc.Width, 18f), sf);
                g.DrawString(hint, f, b,
                    new RectangleF(rc.X, rc.Y + 21f, rc.Width, 18f), sf);
            }
        }

        void DrawSlot(Graphics g, RectangleF rc, PrevInv inv)
        {
            if (inv == null)
            {
                using (GraphicsPath p = Draw.RoundRect(rc, 2f))
                using (var pen = new Pen(Color.FromArgb(215, 222, 236), 1f))
                {
                    pen.DashStyle = DashStyle.Custom;
                    pen.DashPattern = new float[] { 2f, 1.8f };
                    g.DrawPath(pen, p);
                }
                using (var f = new Font("微软雅黑", 7.5f))
                using (var b = new SolidBrush(Skin.TextFaint))
                {
                    StringFormat sf = Center();
                    g.DrawString("空白", f, b, rc, sf);
                }
                return;
            }
            Draw.Fill(g, rc, 2f, Color.FromArgb(233, 241, 255));
            Draw.Stroke(g, rc, 2f, Color.FromArgb(201, 214, 245), 1f);

            string line2 = inv.Amount != null ? "¥" + inv.Amount
                : (inv.Type == 2 ? "专用发票" : (inv.Type == 1 ? "普通发票" : ""));

            using (var f = new Font("微软雅黑", 8.5f, FontStyle.Bold))
            using (var b = new SolidBrush(Skin.AccentDeep))
            using (var sf = Center())
            {
                float textY = line2.Length > 0 ? rc.Y + 6f : rc.Y + (rc.Height - 16f) / 2f;
                g.DrawString("票 " + inv.No, f, b, new RectangleF(rc.X + 2f, textY, rc.Width - 4f, 16f), sf);
            }
            if (line2.Length > 0)
            {
                using (var f = new Font("微软雅黑", 8f))
                using (var b = new SolidBrush(Skin.TextBody))
                using (var sf = Center())
                    g.DrawString(line2, f, b, new RectangleF(rc.X + 2f, rc.Y + rc.Height - 22f, rc.Width - 4f, 16f), sf);
            }
        }
    }

    // ===================== 静默（命令行 / Quicker）模式 =====================
    static int MainCore(string[] args)
    {
        try
        {
            if (args.Length >= 1 && args[0] == "--where")
            {
                string self = Assembly.GetExecutingAssembly().Location;
                string dep;
                try { dep = typeof(PdfReader).Assembly.Location; }
                catch { dep = "(加载失败)"; }
                Say("WHERE " + Ver);
                Say("exe: " + self);
                Say("iTextSharp 来源: " + dep);
                return 0;
            }

            if (args.Length >= 1 && (args[0] == "--version" || args[0] == "-v"))
            {
                Say("VERSION " + Ver);
                return 0;
            }

            bool specialMode = false;
            string typeArg = "(未指定)";
            var rest = new List<string>(args);

            if (rest.Count >= 1 && IsTypeArg(rest[0]))
            {
                specialMode = IsSpecial(rest[0]);
                typeArg = rest[0].Trim();
                rest.RemoveAt(0);
            }

            List<string> paths = ResolveInputPaths(rest.ToArray());
            if (paths.Count == 0)
            {
                SayError("ERROR 未取得有效的 PDF 输入 | 类型参数=" + typeArg
                    + " | 参数：" + (args.Length == 0 ? "(无)" : string.Join(" | ", args)));
                return 2;
            }

            int invoiceCount = 0;
            int outPages = 0;
            byte[] bytes = Build(paths, specialMode, ref invoiceCount, ref outPages);

            if (bytes.Length < 2000)
                throw new Exception("生成结果仅 " + bytes.Length + " 字节，已阻止写入。");

            int expectPages = specialMode ? invoiceCount : (invoiceCount + 1) / 2;
            using (PdfReader v = new PdfReader(bytes))
            {
                int n = v.NumberOfPages;
                v.Close();
                if (n != expectPages)
                    throw new Exception("自校验失败：预期 " + expectPages + " 页，实际 " + n + " 页。");
            }

            string dir = Path.GetDirectoryName(Path.GetFullPath(paths[0]));
            if (string.IsNullOrEmpty(dir)) dir = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            string outPath = Path.Combine(dir,
                (specialMode ? "专票拼版_" : "普票拼版_") + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".pdf");
            File.WriteAllBytes(outPath, bytes);

            try { Process.Start(new ProcessStartInfo(outPath) { UseShellExecute = true }); }
            catch { }

            Say("OK " + (specialMode ? "专票模式" : "普票模式")
                + " | 输入 " + paths.Count + " 个文件 / " + invoiceCount + " 张票 → 输出 " + outPages + " 页 A4");
            Say(outPath);
            return 0;
        }
        catch (Exception ex)
        {
            SayError("ERROR " + ex.GetType().Name + "：" + ex.Message);
            return 3;
        }
    }

    static bool IsTypeArg(string s)
    {
        if (string.IsNullOrEmpty(s)) return false;
        s = s.Trim();
        if (s == "0" || s == "1") return true;
        if (s.Contains("专")) return true;      // 专用发票 / 专票
        if (s.Contains("普")) return true;      // 普通发票 / 普票
        return false;
    }

    static bool IsSpecial(string s)
    {
        s = (s ?? "").Trim();
        if (s == "0") return true;
        if (s == "1") return false;
        return s.Contains("专");
    }

    // 命令行模式需要往控制台输出：winexe 不自动继承父控制台，主动挂上去。
    // 双击运行时没有父控制台，挂接失败也没关系，不写任何文件。
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool AttachConsole(int dwProcessId);
    const int AttachParentProcess = -1;
    static bool _consoleTried;

    static void Say(string text)
    {
        try
        {
            if (!_consoleTried) { _consoleTried = true; AttachConsole(AttachParentProcess); }
            Console.WriteLine(text);
        }
        catch { }
    }

    static void SayError(string text)
    {
        try
        {
            if (!_consoleTried) { _consoleTried = true; AttachConsole(AttachParentProcess); }
            Console.Error.WriteLine(text);
        }
        catch { }
    }

    // ===== 源 PDF 单页：记录裁掉白边后的内容外接框（导入模板坐标系） =====
    internal class SrcPage
    {
        public PdfReader Reader;
        public int PageNo;
        public bool Crop;
        public float X0, Y0, X1, Y1;
    }

    // 扫描页面内容流，累计所有可见绘制（路径 / 图片 / 文字）的外接框
    class BoxListener : iParsing.IExtRenderListener
    {
        readonly float _pageW, _pageH;
        public bool Has;
        public float MinX, MinY, MaxX, MaxY;
        bool _pathHas;
        float _pMinX, _pMinY, _pMaxX, _pMaxY;

        public BoxListener(float pageW, float pageH) { _pageW = pageW; _pageH = pageH; }

        void Merge(float x0, float y0, float x1, float y1)
        {
            if (x0 > x1) { float t = x0; x0 = x1; x1 = t; }
            if (y0 > y1) { float t = y0; y0 = y1; y1 = t; }
            if (!Has) { Has = true; MinX = x0; MinY = y0; MaxX = x1; MaxY = y1; return; }
            if (x0 < MinX) MinX = x0;
            if (y0 < MinY) MinY = y0;
            if (x1 > MaxX) MaxX = x1;
            if (y1 > MaxY) MaxY = y1;
        }

        void AddPathPoint(iParsing.Matrix m, float x, float y)
        {
            float px = x * m[iParsing.Matrix.I11] + y * m[iParsing.Matrix.I21] + m[iParsing.Matrix.I31];
            float py = x * m[iParsing.Matrix.I12] + y * m[iParsing.Matrix.I22] + m[iParsing.Matrix.I32];
            if (!_pathHas) { _pathHas = true; _pMinX = _pMaxX = px; _pMinY = _pMaxY = py; return; }
            if (px < _pMinX) _pMinX = px;
            if (py < _pMinY) _pMinY = py;
            if (px > _pMaxX) _pMaxX = px;
            if (py > _pMaxY) _pMaxY = py;
        }

        public void ModifyPath(iParsing.PathConstructionRenderInfo info)
        {
            if (info.SegmentData == null) return;
            IList<float> d = info.SegmentData;
            iParsing.Matrix m = info.Ctm;
            switch (info.Operation)
            {
                case iParsing.PathConstructionRenderInfo.MOVETO:
                case iParsing.PathConstructionRenderInfo.LINETO:
                    AddPathPoint(m, d[0], d[1]);
                    break;
                case iParsing.PathConstructionRenderInfo.CURVE_123:
                    AddPathPoint(m, d[0], d[1]);
                    AddPathPoint(m, d[2], d[3]);
                    AddPathPoint(m, d[4], d[5]);
                    break;
                case iParsing.PathConstructionRenderInfo.CURVE_23:
                case iParsing.PathConstructionRenderInfo.CURVE_13:
                    AddPathPoint(m, d[0], d[1]);
                    AddPathPoint(m, d[2], d[3]);
                    break;
                case iParsing.PathConstructionRenderInfo.RECT:
                    {
                        float x = d[0], y = d[1], w = d[2], h = d[3];
                        AddPathPoint(m, x, y);
                        AddPathPoint(m, x + w, y);
                        AddPathPoint(m, x, y + h);
                        AddPathPoint(m, x + w, y + h);
                        break;
                    }
            }
        }

        public iParsing.Path RenderPath(iParsing.PathPaintingRenderInfo info)
        {
            if (info.Operation != iParsing.PathPaintingRenderInfo.NO_OP && _pathHas)
            {
                // 铺满整页的矩形通常是白色底图，不算有效内容
                bool coversPage = (_pMaxX - _pMinX) >= _pageW * 0.98f && (_pMaxY - _pMinY) >= _pageH * 0.98f;
                if (!coversPage)
                    Merge(_pMinX, _pMinY, _pMaxX, _pMaxY);
            }
            _pathHas = false;
            return null;
        }

        public void ClipPath(int rule) { }
        public void BeginTextBlock() { }
        public void EndTextBlock() { }

        public void RenderImage(iParsing.ImageRenderInfo info)
        {
            iParsing.Matrix m = info.GetImageCTM();
            float[] px = { 0, 1, 0, 1 }, py = { 0, 0, 1, 1 };
            float minX = float.MaxValue, minY = float.MaxValue, maxX = float.MinValue, maxY = float.MinValue;
            for (int i = 0; i < 4; i++)
            {
                float x = px[i] * m[iParsing.Matrix.I11] + py[i] * m[iParsing.Matrix.I21] + m[iParsing.Matrix.I31];
                float y = px[i] * m[iParsing.Matrix.I12] + py[i] * m[iParsing.Matrix.I22] + m[iParsing.Matrix.I32];
                if (x < minX) minX = x;
                if (x > maxX) maxX = x;
                if (y < minY) minY = y;
                if (y > maxY) maxY = y;
            }
            Merge(minX, minY, maxX, maxY);
        }

        public void RenderText(iParsing.TextRenderInfo info)
        {
            try
            {
                AddLine(info.GetBaseline());
                AddLine(info.GetAscentLine());
                AddLine(info.GetDescentLine());
            }
            catch { }
        }

        void AddLine(iParsing.LineSegment seg)
        {
            if (seg == null) return;
            iParsing.Vector s = seg.GetStartPoint(), e = seg.GetEndPoint();
            Merge(Math.Min(s[0], e[0]), Math.Min(s[1], e[1]), Math.Max(s[0], e[0]), Math.Max(s[1], e[1]));
        }
    }

    // 页面资源（/Resources 可能挂在父节点上）
    static PdfDictionary GetPageResources(PdfReader reader, int pageNo)
    {
        PdfDictionary page = reader.GetPageN(pageNo);
        while (page != null)
        {
            PdfDictionary d = PdfReader.GetPdfObject(page.Get(PdfName.RESOURCES)) as PdfDictionary;
            if (d != null) return d;
            page = PdfReader.GetPdfObject(page.Get(PdfName.PARENT)) as PdfDictionary;
        }
        return null;
    }

    // 分析一页：仅当内容流里没有任何「绘制类」操作符时才算空白页并跳过；
    // 其余页面一律保留，能算出内容外接框就裁白边，算不出/异常就退回整页，保证不丢票。
    internal static SrcPage AnalyzePage(PdfReader r, int p)
    {
        SrcPage sp = new SrcPage();
        sp.Reader = r;
        sp.PageNo = p;
        try
        {
            byte[] bytes = iParsing.ContentByteUtils.GetContentBytesForPage(r, p);
            if (HasNoPaintOp(bytes)) return null;
            iText.Rectangle rect = r.GetPageSize(p);
            if (r.GetPageRotation(p) == 0)
            {
                BoxListener l = new BoxListener(rect.Width, rect.Height);
                iParsing.PdfContentStreamProcessor proc = new iParsing.PdfContentStreamProcessor(l);
                proc.ProcessContent(bytes, GetPageResources(r, p));
                if (l.Has)
                {
                    float bx0 = Math.Max(l.MinX, rect.Left);
                    float by0 = Math.Max(l.MinY, rect.Bottom);
                    float bx1 = Math.Min(l.MaxX, rect.Right);
                    float by1 = Math.Min(l.MaxY, rect.Top);
                    if (bx1 - bx0 >= 1f && by1 - by0 >= 1f)
                    {
                        sp.Crop = true;
                        sp.X0 = bx0 - rect.Left;
                        sp.Y0 = by0 - rect.Bottom;
                        sp.X1 = bx1 - rect.Left;
                        sp.Y1 = by1 - rect.Bottom;
                    }
                }
            }
        }
        catch
        {
            sp.Crop = false;
        }
        return sp;
    }

    // 内容流里是否存在绘制类操作符（填充/描边/文字/图片）；只有状态操作（q Q cm gs 颜色等）视为空白页
    static bool HasNoPaintOp(byte[] content)
    {
        if (content == null || content.Length == 0) return true;
        int i = 0, n = content.Length;
        while (i < n)
        {
            byte c = content[i];
            if (c == '%')
            {
                while (i < n && content[i] != '\n' && content[i] != '\r') i++;
                continue;
            }
            if (c == '(')
            {
                i = SkipPdfString(content, i);
                continue;
            }
            if (c == '<')
            {
                if (i + 1 < n && content[i + 1] == '<') { i += 2; continue; }
                while (i < n && content[i] != '>') i++;
                i++;
                continue;
            }
            if (c == '>' || c == '[' || c == ']' || c == '{' || c == '}')
            {
                i++;
                continue;
            }
            if (c == '/')
            {
                i++;
                while (i < n && !IsPdfDelim(content[i])) i++;
                continue;
            }
            if (IsPdfWhite(c)) { i++; continue; }
            int start = i;
            while (i < n && !IsPdfDelim(content[i])) i++;
            int len = i - start;
            if (len <= 0) { i++; continue; }
            if (IsNumberToken(content, start, len)) continue;
            string op = Encoding.ASCII.GetString(content, start, len);
            if (IsPaintOp(op)) return false;
        }
        return true;
    }

    static int SkipPdfString(byte[] d, int i)
    {
        int depth = 0, n = d.Length;
        while (i < n)
        {
            byte c = d[i];
            if (c == '\\') { i += 2; continue; }
            if (c == '(') depth++;
            else if (c == ')')
            {
                depth--;
                if (depth <= 0) return i + 1;
            }
            i++;
        }
        return n;
    }

    static bool IsPdfWhite(byte b)
    {
        return b == 0 || b == 9 || b == 10 || b == 12 || b == 13 || b == 32;
    }

    static bool IsPdfDelim(byte b)
    {
        if (IsPdfWhite(b)) return true;
        return b == '(' || b == ')' || b == '<' || b == '>' || b == '[' || b == ']'
            || b == '{' || b == '}' || b == '/' || b == '%';
    }

    static bool IsNumberToken(byte[] d, int start, int len)
    {
        byte c = d[start];
        return (c >= '0' && c <= '9') || c == '+' || c == '-' || c == '.';
    }

    static bool IsPaintOp(string op)
    {
        switch (op)
        {
            case "S": case "s": case "f": case "F": case "f*":
            case "B": case "B*": case "b": case "b*":
            case "Tj": case "TJ": case "'": case "\"":
            case "Do": case "BI": case "sh":
                return true;
        }
        return false;
    }

    // ===== 发票信息识别：类型（专票/普票）+ 价税合计金额 =====
    internal class InvInfo
    {
        public int Type;       // 0 未识别 / 1 普通发票 / 2 专用发票
        public string Amount;  // 如 "50.00"，未识别为 null
    }

    // 先读 PDF 文字层（电子发票都有），没有文字层（扫描件/图片 PDF）再走 Windows 自带 OCR
    internal static InvInfo ExtractInfo(PdfReader r, int p)
    {
        string text = null;
        try { text = iParsing.PdfTextExtractor.GetTextFromPage(r, p); }
        catch { }
        InvInfo info = ParseInvoiceText(text);
        if (info.Type == 0 && info.Amount == null)
        {
            string ocr = OcrPageText(r, p);
            if (!string.IsNullOrEmpty(ocr))
            {
                InvInfo o = ParseInvoiceText(ocr);
                info.Type = o.Type;
                info.Amount = o.Amount;
            }
        }
        return info;
    }

    internal static InvInfo ParseInvoiceText(string text)
    {
        InvInfo info = new InvInfo();
        if (string.IsNullOrEmpty(text)) return info;
        string flat = text.Replace("\r", "").Replace("\n", "").Replace(" ", "").Replace("\t", "");
        if (flat.IndexOf("专用发票", StringComparison.Ordinal) >= 0) info.Type = 2;
        else if (flat.IndexOf("普通发票", StringComparison.Ordinal) >= 0) info.Type = 1;

        // 优先取「（小写）」后面的金额；文本抽取顺序可能错位，金额必须落在合理范围，否则退回 ¥ 兜底
        Match m = Regex.Match(flat, @"小写[）\)】\]]?[¥￥]?([0-9][0-9,]{0,12}(\.[0-9]{1,2})?)");
        if (m.Success)
        {
            string v = NormalizeAmount(m.Groups[1].Value);
            if (IsSaneAmount(v)) info.Amount = v;
        }
        if (info.Amount == null)
        {
            // 退而求其次：取所有 ¥ 金额中最大的合法值（价税合计通常最大）
            decimal best = -1m;
            foreach (Match x in Regex.Matches(flat, @"[¥￥]([0-9][0-9,]{0,12}(\.[0-9]{1,2})?)"))
            {
                string v = NormalizeAmount(x.Groups[1].Value);
                if (!IsSaneAmount(v)) continue;
                decimal d = decimal.Parse(v, CultureInfo.InvariantCulture);
                if (d > best) { best = d; info.Amount = v; }
            }
        }
        return info;
    }

    // 发票金额上限 10 亿：超过的通常是发票号码/流水号被误当成金额
    static bool IsSaneAmount(string v)
    {
        if (v == null) return false;
        decimal d;
        if (!decimal.TryParse(v, NumberStyles.Number, CultureInfo.InvariantCulture, out d)) return false;
        return d >= 0m && d <= 999999999m;
    }

    static string NormalizeAmount(string s)
    {
        if (string.IsNullOrEmpty(s)) return null;
        s = s.Replace(",", "").Trim();
        decimal v;
        if (!decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out v)) return null;
        return v.ToString("0.00", CultureInfo.InvariantCulture);
    }

    // 扫描件回退：取页面里最大的图片，交给 Windows 自带 OCR 引擎（经 PowerShell 调用，零外部依赖）
    static string OcrPageText(PdfReader r, int p)
    {
        try
        {
            if (Environment.OSVersion.Platform != PlatformID.Win32NT) return null;
            PdfDictionary res = GetPageResources(r, p);
            if (res == null) return null;
            PdfDictionary xobjs = res.GetAsDict(PdfName.XOBJECT);
            if (xobjs == null) return null;
            PRStream best = null;
            int bestArea = 0;
            foreach (PdfName key in xobjs.Keys)
            {
                PRStream st = PdfReader.GetPdfObject(xobjs.Get(key)) as PRStream;
                if (st == null) continue;
                if (!PdfName.IMAGE.Equals(st.GetAsName(PdfName.SUBTYPE))) continue;
                PdfNumber wn = st.GetAsNumber(PdfName.WIDTH), hn = st.GetAsNumber(PdfName.HEIGHT);
                int area = (wn == null ? 0 : wn.IntValue) * (hn == null ? 0 : hn.IntValue);
                if (area <= bestArea) continue;
                bestArea = area;
                best = st;
            }
            if (best == null) return null;

            string tmpImg = Path.Combine(Path.GetTempPath(), "invoicemerge_ocr_" + Guid.NewGuid().ToString("N") + ".png");
            string tmpPs1 = Path.Combine(Path.GetTempPath(), "invoicemerge_ocr.ps1");
            try
            {
                using (System.Drawing.Image img = new iParsing.PdfImageObject(best).GetDrawingImage())
                {
                    if (img == null) return null;
                    img.Save(tmpImg, System.Drawing.Imaging.ImageFormat.Png);
                }
                if (!File.Exists(tmpPs1)) File.WriteAllText(tmpPs1, OcrScript, new UTF8Encoding(true));
                return RunOcrScript(tmpPs1, tmpImg);
            }
            finally { try { File.Delete(tmpImg); } catch { } }
        }
        catch { return null; }
    }

    static string RunOcrScript(string ps1, string imgPath)
    {
        try
        {
            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = "powershell.exe";
            psi.Arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File \"" + ps1 + "\" \"" + imgPath + "\"";
            psi.UseShellExecute = false;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.CreateNoWindow = true;
            psi.StandardOutputEncoding = Encoding.UTF8;
            psi.StandardErrorEncoding = Encoding.UTF8;
            using (Process p = Process.Start(psi))
            {
                if (p == null) return null;
                if (!p.WaitForExit(20000)) { try { p.Kill(); } catch { } return null; }
                if (p.ExitCode != 0) return null;
                return p.StandardOutput.ReadToEnd();
            }
        }
        catch { return null; }
    }

    // 调用 Windows.Media.Ocr（Win10/11 自带中文 OCR，需要系统装有中文 OCR 语言包）
    const string OcrScript =
        "$ErrorActionPreference = 'Stop'\r\n" +
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8\r\n" +
        "Add-Type -AssemblyName System.Runtime.WindowsRuntime\r\n" +
        "$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]\r\n" +
        "function Await($op, $type) {\r\n" +
        "  $task = $asTask.MakeGenericMethod($type).Invoke($null, @($op))\r\n" +
        "  $task.Wait(-1) | Out-Null\r\n" +
        "  $task.Result\r\n" +
        "}\r\n" +
        "[Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime] | Out-Null\r\n" +
        "[Windows.Graphics.Imaging.BitmapDecoder,Windows.Graphics.Imaging,ContentType=WindowsRuntime] | Out-Null\r\n" +
        "[Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime] | Out-Null\r\n" +
        "$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($args[0])) ([Windows.Storage.StorageFile])\r\n" +
        "$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])\r\n" +
        "$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])\r\n" +
        "$bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])\r\n" +
        "$lang = New-Object Windows.Globalization.Language 'zh-Hans-CN'\r\n" +
        "$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($lang)\r\n" +
        "if ($engine -eq $null) { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }\r\n" +
        "if ($engine -eq $null) { exit 2 }\r\n" +
        "$res = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])\r\n" +
        "Write-Output $res.Text\r\n";

    // ===== 构建：special=true 专票复制模式 / false 普票配对模式 =====
    // 自定义顺序用的引用：哪个文件的第几页
    internal class PageRef
    {
        public string Path;
        public int PageNo;
    }

    // 按文件顺序枚举全部有效页后拼版（命令行 / 默认路径）
    internal static byte[] Build(List<string> paths, bool special, ref int invoiceCount, ref int outPages)
    {
        var refs = new List<PageRef>();
        var readers = new List<PdfReader>();
        try
        {
            foreach (string file in paths)
            {
                PdfReader r = new PdfReader(file);
                readers.Add(r);
                for (int p = 1; p <= r.NumberOfPages; p++)
                {
                    if (AnalyzePage(r, p) == null) continue;
                    PageRef pr = new PageRef();
                    pr.Path = file;
                    pr.PageNo = p;
                    refs.Add(pr);
                }
            }
        }
        finally { foreach (PdfReader r in readers) { try { r.Close(); } catch { } } }
        return BuildPages(refs, special, ref invoiceCount, ref outPages);
    }

    // 按给定页顺序拼版（命令行 / 默认路径：按顺序两两配对或专票上下同票）
    internal static byte[] BuildPages(List<PageRef> order, bool special, ref int invoiceCount, ref int outPages)
    {
        List<PageRef> slots = new List<PageRef>();
        if (special)
        {
            foreach (PageRef pr in order) { slots.Add(pr); slots.Add(pr); }
        }
        else
        {
            for (int i = 0; i < order.Count; i += 2)
            {
                slots.Add(order[i]);
                slots.Add(i + 1 < order.Count ? order[i + 1] : null);
            }
        }
        return BuildLayout(slots, ref invoiceCount, ref outPages);
    }

    // 按格子拼版：slots 按「第1页上, 第1页下, 第2页上, 第2页下...」排列；元素为 null（或 Path 为空）表示该格留白
    internal static byte[] BuildLayout(List<PageRef> slots, ref int invoiceCount, ref int outPages)
    {
        float pageW = iText.PageSize.A4.Width;
        float pageH = iText.PageSize.A4.Height;
        float margin = 28f;
        float gap = 16f;
        float bandH = (pageH - 2f * margin - gap) / 2f;

        var ms = new MemoryStream();
        iText.Document doc = new iText.Document(iText.PageSize.A4, 0f, 0f, 0f, 0f);
        PdfWriter writer = PdfWriter.GetInstance(doc, ms);
        doc.Open();

        var readers = new List<PdfReader>();
        var byPath = new Dictionary<string, PdfReader>(StringComparer.OrdinalIgnoreCase);
        Exception closeErr = null;
        bool closed = false;
        try
        {
            for (int i = 0; i < slots.Count; i += 2)
            {
                SrcPage spTop = LoadPage(byPath, readers, slots[i]);
                SrcPage spBot = (i + 1 < slots.Count) ? LoadPage(byPath, readers, slots[i + 1]) : null;
                if (spTop == null && spBot == null) continue;   // 整页都留白 → 不输出这一页
                if (outPages > 0) doc.NewPage();
                PdfContentByte cb = writer.DirectContent;
                if (spTop != null)
                {
                    PlaceInBand(cb, writer, spTop, pageW, margin + bandH + gap, margin, bandH);
                    invoiceCount++;
                }
                if (spBot != null)
                {
                    PlaceInBand(cb, writer, spBot, pageW, margin, margin, bandH);
                    invoiceCount++;
                }
                DrawCutLine(cb, pageW, margin, bandH, gap);
                outPages++;
            }
            if (outPages == 0)
            {
                try { doc.Close(); } catch { }
                closed = true;
                throw new Exception("没有可输出的发票页面。");
            }
        }
        finally
        {
            if (!closed)
            {
                try { doc.Close(); }
                catch (Exception ex) { closeErr = ex; }
            }
            foreach (PdfReader r in readers) { try { r.Close(); } catch { } }
        }

        if (closeErr != null)
            throw new Exception("写入 PDF 时出错（writer 关闭阶段）：" + closeErr.Message, closeErr);
        if (outPages == 0)
            throw new Exception("没有可输出的发票页面。");

        return ms.ToArray();
    }

    static SrcPage LoadPage(Dictionary<string, PdfReader> byPath, List<PdfReader> readers, PageRef pr)
    {
        if (pr == null || string.IsNullOrEmpty(pr.Path)) return null;
        PdfReader r;
        if (!byPath.TryGetValue(pr.Path, out r))
        {
            r = new PdfReader(pr.Path);
            byPath[pr.Path] = r;
            readers.Add(r);
        }
        return AnalyzePage(r, pr.PageNo);
    }

    static void PlaceInBand(PdfContentByte cb, PdfWriter writer, SrcPage src,
        float pageW, float bandBottomY, float margin, float bandH)
    {
        PdfImportedPage page = writer.GetImportedPage(src.Reader, src.PageNo);
        float x0 = 0f, y0 = 0f, w = page.Width, h = page.Height;
        if (src.Crop)
        {
            x0 = src.X0; y0 = src.Y0;
            w = src.X1 - src.X0;
            h = src.Y1 - src.Y0;
        }
        float availW = pageW - 2f * margin;
        float scale = Math.Min(availW / w, bandH / h);
        float dw = w * scale;
        float dh = h * scale;
        float x = (pageW - dw) / 2f;
        float y = bandBottomY + (bandH - dh) / 2f;
        // 裁到目标区域，避免源页面的底图/白边溢出到相邻半页
        cb.SaveState();
        cb.Rectangle(x, y, dw, dh);
        cb.Clip();
        cb.NewPath();
        cb.AddTemplate(page, scale, 0f, 0f, scale, x - x0 * scale, y - y0 * scale);
        cb.RestoreState();
    }

    static void DrawCutLine(PdfContentByte cb, float pageW, float margin, float bandH, float gap)
    {
        cb.SaveState();
        cb.SetLineWidth(0.5f);
        cb.SetColorStroke(new iText.BaseColor(180, 180, 180));
        cb.SetLineDash(4f, 4f);
        float ly = margin + bandH + gap / 2f;
        cb.MoveTo(margin / 2f, ly);
        cb.LineTo(pageW - margin / 2f, ly);
        cb.Stroke();
        cb.RestoreState();
    }

    // ===== 输入解析：清单文件 / 直接传 PDF / 默认清单 =====
    internal static List<string> ResolveInputPaths(string[] args)
    {
        var candidates = new List<string>();

        if (args.Length == 0)
        {
            string def = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "selected_paths.txt");
            if (File.Exists(def))
            {
                var fi = new FileInfo(def);
                if ((DateTime.Now - fi.LastWriteTime).TotalMinutes <= 10)
                    candidates.Add(def);
            }
        }
        else if (args.Length == 1 && args[0].EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
        {
            candidates.Add(args[0]);
        }
        else
        {
            foreach (string a in args) candidates.Add(a);
        }

        var paths = new List<string>();
        foreach (string c in candidates)
        {
            if (c.EndsWith(".txt", StringComparison.OrdinalIgnoreCase) && File.Exists(c))
            {
                foreach (string line in ReadAllLinesSmart(c))
                {
                    string p = line.Trim().Trim('"');
                    if (p.Length > 0 && p.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                        paths.Add(p);
                }
            }
            else if (c.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) && File.Exists(c))
            {
                paths.Add(c);
            }
        }

        // 防呆：跳过本程序自己的成品文件，避免"成品再当输入"
        var final = new List<string>();
        foreach (string p in paths.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            string n = Path.GetFileName(p);
            if (n.StartsWith("专票拼版_") || n.StartsWith("普票拼版_")) continue;
            final.Add(p);
        }
        return final;
    }

    static string[] ReadAllLinesSmart(string file)
    {
        byte[] raw = File.ReadAllBytes(file);
        if (raw.Length >= 3 && raw[0] == 0xEF && raw[1] == 0xBB && raw[2] == 0xBF)
            return Encoding.UTF8.GetString(raw, 3, raw.Length - 3)
                .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
        try
        {
            string asUtf8 = Encoding.UTF8.GetString(raw);
            if (!asUtf8.Contains("\uFFFD"))
                return asUtf8.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
        }
        catch { }
        return Encoding.Default.GetString(raw)
            .Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries);
    }
}
