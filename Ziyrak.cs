// ============================================================================
//  Ziyrak-Pro — Windows uchun global matn ögiruvçi (yangi özbek lotin alifbosi)
//  .NET Framework 4.x / csc.exe uçun. Tashqi kutubxona kerak emas.
//  C# 5 sintaksisi (eski csc.exe bilan ham 0 xato, 0 ogohlantiriş).
//
//  Yig'iş:  build.ps1 faylini şu jildda işga tuşiring
//           yoki qölda: csc /target:winexe /out:Ziyrak-Pro.exe Ziyrak.cs
// ============================================================================

#pragma warning disable 0649 // P/Invoke strukturalari Marshal tomonidan töldiriladi

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;

namespace ZiyrakPro
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            NativeMethods.SetProcessDPIAware();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new ZiyrakContext());
        }
    }

    // ---------------------------------------------------------------- Win32 ---
    internal static class NativeMethods
    {
        public const int WH_MOUSE_LL = 14;
        public const int WM_LBUTTONDOWN = 0x0201;
        public const int WM_LBUTTONUP = 0x0202;

        public const uint INPUT_KEYBOARD = 1;
        public const uint KEYEVENTF_KEYUP = 0x0002;

        public const ushort VK_CONTROL = 0x11;
        public const ushort VK_C = 0x43;
        public const ushort VK_V = 0x56;

        public const int WS_EX_NOACTIVATE = 0x08000000;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_TOPMOST = 0x00000008;

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X;
            public int Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MSLLHOOKSTRUCT
        {
            public POINT pt;
            public uint mouseData;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MOUSEINPUT
        {
            public int dx;
            public int dy;
            public uint mouseData;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct KEYBDINPUT
        {
            public ushort wVk;
            public ushort wScan;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Explicit)]
        public struct INPUTUNION
        {
            [FieldOffset(0)]
            public MOUSEINPUT mi;
            [FieldOffset(0)]
            public KEYBDINPUT ki;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct INPUT
        {
            public uint type;
            public INPUTUNION u;
        }

        public delegate IntPtr LowLevelMouseProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetWindowsHookEx(int idHook, LowLevelMouseProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        public static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);

        [DllImport("user32.dll")]
        public static extern uint GetClipboardSequenceNumber();

        [DllImport("user32.dll")]
        public static extern IntPtr WindowFromPoint(POINT point);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto)]
        public static extern IntPtr GetModuleHandle(string moduleName);

        [DllImport("user32.dll")]
        public static extern bool SetProcessDPIAware();

        [DllImport("user32.dll")]
        public static extern bool DestroyIcon(IntPtr handle);

        // Ctrl+C / Ctrl+V ni tizim darajasida yuboradi (SendInput).
        public static void SendKeyCombo(ushort modifier, ushort key)
        {
            INPUT[] inputs = new INPUT[4];

            inputs[0].type = INPUT_KEYBOARD;
            inputs[0].u.ki.wVk = modifier;
            inputs[0].u.ki.dwFlags = 0;

            inputs[1].type = INPUT_KEYBOARD;
            inputs[1].u.ki.wVk = key;
            inputs[1].u.ki.dwFlags = 0;

            inputs[2].type = INPUT_KEYBOARD;
            inputs[2].u.ki.wVk = key;
            inputs[2].u.ki.dwFlags = KEYEVENTF_KEYUP;

            inputs[3].type = INPUT_KEYBOARD;
            inputs[3].u.ki.wVk = modifier;
            inputs[3].u.ki.dwFlags = KEYEVENTF_KEYUP;

            SendInput(4, inputs, Marshal.SizeOf(typeof(INPUT)));
        }
    }

    // ------------------------------------------------------------ Clipboard ---
    // Word / Excel / PowerPoint clipboard'ni keçiktirib beradi, şuning uçun
    // öqiş va yozishda qayta uriniş (retry) va kutish qöllaniladi.
    internal static class ClipboardBridge
    {
        private const int ReadAttempts = 14;
        private const int ReadDelay = 35;

        // Avvalgi clipboard ma'lumotini saqlab qöyamiz.
        public static object Snapshot()
        {
            DataObject copy = new DataObject();
            try
            {
                IDataObject source = Clipboard.GetDataObject();
                if (source == null) return null;

                string[] formats = source.GetFormats();
                for (int i = 0; i < formats.Length; i++)
                {
                    try
                    {
                        object value = source.GetData(formats[i]);
                        if (value != null) copy.SetData(formats[i], value);
                    }
                    catch (Exception)
                    {
                        // Ayrim formatlar (RTF / HTML) qulf ostida öqilmaydi — ötkazamiz.
                    }
                }
            }
            catch (Exception)
            {
                return null;
            }

            if (copy.GetFormats().Length == 0) return null;
            return copy;
        }

        public static void RestoreLater(object snapshot, int delayMs)
        {
            if (snapshot == null) return;

            ThreadPool.QueueUserWorkItem(delegate
            {
                Thread.Sleep(delayMs);
                try
                {
                    Clipboard.SetDataObject(snapshot, true, 5, 60);
                }
                catch (Exception)
                {
                    // Tiklab bölmadi — foydalanuvçi clipboard'i özgarmay qoladi.
                }
            });
        }

        // Belgilangan matnni Ctrl+C orqali oladi. Kechikkan ilovalar uçun
        // ikkinçi uriniş qilinadi.
        public static string CaptureSelection()
        {
            uint sequence = NativeMethods.GetClipboardSequenceNumber();

            NativeMethods.SendKeyCombo(NativeMethods.VK_CONTROL, NativeMethods.VK_C);
            if (!WaitForChange(sequence, 1200))
            {
                NativeMethods.SendKeyCombo(NativeMethods.VK_CONTROL, NativeMethods.VK_C);
                if (!WaitForChange(sequence, 900)) return null;
            }

            return ReadText();
        }

        private static bool WaitForChange(uint sequence, int timeoutMs)
        {
            int waited = 0;
            while (waited < timeoutMs)
            {
                Thread.Sleep(25);
                waited += 25;
                if (NativeMethods.GetClipboardSequenceNumber() != sequence) return true;
            }
            return false;
        }

        public static string ReadText()
        {
            for (int i = 0; i < ReadAttempts; i++)
            {
                try
                {
                    if (Clipboard.ContainsText()) return Clipboard.GetText();
                    return null;
                }
                catch (Exception)
                {
                    Thread.Sleep(ReadDelay);
                }
            }
            return null;
        }

        public static bool SetText(string text)
        {
            for (int i = 0; i < ReadAttempts; i++)
            {
                try
                {
                    Clipboard.SetDataObject(text, true, 5, 60);
                    return true;
                }
                catch (Exception)
                {
                    Thread.Sleep(ReadDelay);
                }
            }
            return false;
        }
    }

    // ----------------------------------------------------------- Mouse hook ---
    internal sealed class MouseHook
    {
        private readonly NativeMethods.LowLevelMouseProc callback;
        private IntPtr handle = IntPtr.Zero;

        public event Action<Point> LeftButtonDown;
        public event Action<Point> LeftButtonUp;

        public MouseHook()
        {
            callback = new NativeMethods.LowLevelMouseProc(HookCallback);
        }

        public void Install()
        {
            if (handle != IntPtr.Zero) return;
            IntPtr module = NativeMethods.GetModuleHandle(null);
            handle = NativeMethods.SetWindowsHookEx(NativeMethods.WH_MOUSE_LL, callback, module, 0);
        }

        public void Uninstall()
        {
            if (handle == IntPtr.Zero) return;
            NativeMethods.UnhookWindowsHookEx(handle);
            handle = IntPtr.Zero;
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0)
            {
                int message = wParam.ToInt32();
                if (message == NativeMethods.WM_LBUTTONDOWN || message == NativeMethods.WM_LBUTTONUP)
                {
                    try
                    {
                        NativeMethods.MSLLHOOKSTRUCT info = (NativeMethods.MSLLHOOKSTRUCT)Marshal.PtrToStructure(
                            lParam, typeof(NativeMethods.MSLLHOOKSTRUCT));
                        Point point = new Point(info.pt.X, info.pt.Y);

                        Action<Point> handler = message == NativeMethods.WM_LBUTTONDOWN ? LeftButtonDown : LeftButtonUp;
                        if (handler != null) handler(point);
                    }
                    catch (Exception)
                    {
                        // Hook içidagi xato butun tizim sichqonçasini to'xtatmasligi kerak.
                    }
                }
            }

            return NativeMethods.CallNextHookEx(handle, nCode, wParam, lParam);
        }
    }

    // ---------------------------------------------------------- Suzuvçi tugma ---
    // WS_EX_NOACTIVATE: tugma bosilganda fokus Word/Excel'dan ötib ketmaydi,
    // şuning uçun Ctrl+V aynan kerakli joyga tuşadi.
    internal sealed class ZiyrakButton : Form
    {
        private static readonly Color OrangeTop = Color.FromArgb(234, 88, 12);
        private static readonly Color OrangeBottom = Color.FromArgb(194, 65, 12);
        private static readonly Color OrangeHoverTop = Color.FromArgb(249, 115, 22);
        private static readonly Color OrangeHoverBottom = Color.FromArgb(194, 65, 12);

        private string caption = "✨ Use Ziyrak";
        private bool hovering;

        public event EventHandler Clicked;

        public ZiyrakButton()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            Font = new Font("Segoe UI", 10.5f, FontStyle.Bold, GraphicsUnit.Point);
            BackColor = OrangeTop;
            SetStyle(
                ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
            Size = new Size(184, 42);
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams parameters = base.CreateParams;
                parameters.ExStyle |= NativeMethods.WS_EX_NOACTIVATE |
                                      NativeMethods.WS_EX_TOOLWINDOW |
                                      NativeMethods.WS_EX_TOPMOST;
                return parameters;
            }
        }

        public void ShowAt(string text, Point anchor)
        {
            caption = text;

            Size measured = TextRenderer.MeasureText(caption, Font);
            Size = new Size(measured.Width + 40, 42);

            Rectangle area = Screen.FromPoint(anchor).WorkingArea;
            int x = anchor.X - (Width / 2);
            int y = anchor.Y;

            if (x < area.Left + 6) x = area.Left + 6;
            if (x + Width > area.Right - 6) x = area.Right - 6 - Width;
            if (y + Height > area.Bottom - 6) y = anchor.Y - Height - 26;
            if (y < area.Top + 6) y = area.Top + 6;

            Location = new Point(x, y);
            if (!Visible) Show();
            BringToFront();
            Invalidate();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);

            using (GraphicsPath path = CreatePath(new Rectangle(0, 0, Width, Height), Height))
            {
                Region old = Region;
                Region = new Region(path);
                if (old != null) old.Dispose();
            }
        }

        private static GraphicsPath CreatePath(Rectangle bounds, int radius)
        {
            GraphicsPath path = new GraphicsPath();
            int diameter = Math.Max(1, radius);

            Rectangle arc = new Rectangle(bounds.Location, new Size(diameter, diameter));
            path.AddArc(arc, 180, 90);
            arc.X = bounds.Right - diameter;
            path.AddArc(arc, 270, 90);
            arc.Y = bounds.Bottom - diameter;
            path.AddArc(arc, 0, 90);
            arc.X = bounds.Left;
            path.AddArc(arc, 90, 90);
            path.CloseFigure();

            return path;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;

            Rectangle bounds = new Rectangle(0, 0, Width - 1, Height - 1);
            using (GraphicsPath path = CreatePath(bounds, Height - 1))
            using (LinearGradientBrush brush = new LinearGradientBrush(
                bounds,
                hovering ? OrangeHoverTop : OrangeTop,
                hovering ? OrangeHoverBottom : OrangeBottom,
                LinearGradientMode.Vertical))
            {
                e.Graphics.FillPath(brush, path);
            }

            TextRenderer.DrawText(
                e.Graphics, caption, Font, ClientRectangle, Color.White,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            hovering = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            hovering = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (e.Button != MouseButtons.Left) return;

            EventHandler handler = Clicked;
            if (handler != null) handler(this, EventArgs.Empty);
        }
    }

    // ------------------------------------------------------------ Undo xotira ---
    internal sealed class UndoStore
    {
        private readonly int capacity;
        private readonly Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.Ordinal);
        private readonly List<string> order = new List<string>();

        public UndoStore(int capacity)
        {
            this.capacity = capacity;
        }

        public void Add(string converted, string original)
        {
            if (string.IsNullOrEmpty(converted)) return;

            lock (map)
            {
                if (map.ContainsKey(converted))
                {
                    map[converted] = original;
                    return;
                }

                map[converted] = original;
                order.Add(converted);

                while (order.Count > capacity)
                {
                    string oldest = order[0];
                    order.RemoveAt(0);
                    map.Remove(oldest);
                }
            }
        }

        public bool TryGet(string converted, out string original)
        {
            lock (map)
            {
                return map.TryGetValue(converted, out original);
            }
        }

        public void Remove(string converted)
        {
            lock (map)
            {
                if (map.Remove(converted)) order.Remove(converted);
            }
        }
    }

    // ------------------------------------------------------------ Tray ikonka ---
    internal static class TrayIconFactory
    {
        public static Icon Create()
        {
            Bitmap bitmap = new Bitmap(32, 32);

            using (Graphics graphics = Graphics.FromImage(bitmap))
            using (SolidBrush background = new SolidBrush(Color.FromArgb(234, 88, 12)))
            using (SolidBrush foreground = new SolidBrush(Color.White))
            using (Font font = new Font("Segoe UI", 17f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (StringFormat format = new StringFormat())
            {
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                graphics.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                graphics.Clear(Color.Transparent);
                graphics.FillEllipse(background, new Rectangle(1, 1, 30, 30));

                format.Alignment = StringAlignment.Center;
                format.LineAlignment = StringAlignment.Center;
                graphics.DrawString("Z", font, foreground, new RectangleF(0, 0, 32, 32), format);
            }

            IntPtr handle = bitmap.GetHicon();
            Icon icon = (Icon)Icon.FromHandle(handle).Clone();
            NativeMethods.DestroyIcon(handle);
            bitmap.Dispose();

            return icon;
        }
    }

    // ------------------------------------------------------- Asosiy boshqaruçi ---
    internal sealed class ZiyrakContext : ApplicationContext
    {
        private static readonly uint OwnProcessId = (uint)Process.GetCurrentProcess().Id;

        private readonly MouseHook hook;
        private readonly ZiyrakButton button;
        private readonly NotifyIcon tray;
        private readonly UndoStore undo;
        private readonly System.Windows.Forms.Timer hideTimer;

        private Point downPoint;
        private Point lastDownPoint;
        private DateTime downTime = DateTime.MinValue;
        private int clickStreak;
        private int busy;
        private bool undoMode;
        private string capturedText = string.Empty;
        private string undoOriginal = string.Empty;

        public ZiyrakContext()
        {
            undo = new UndoStore(120);

            button = new ZiyrakButton();
            GC.KeepAlive(button.Handle); // BeginInvoke işlaşi uçun tutamaç yaratamiz
            button.Clicked += OnButtonClicked;

            hideTimer = new System.Windows.Forms.Timer();
            hideTimer.Interval = 6500;
            hideTimer.Tick += OnHideTick;

            tray = new NotifyIcon();
            tray.Icon = TrayIconFactory.Create();
            tray.Text = "Ziyrak — matn ögiruvçi";

            ContextMenuStrip menu = new ContextMenuStrip();
            menu.Items.Add("Qanday işlaydi", null, OnMenuHelp);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Çiqish", null, OnMenuExit);
            tray.ContextMenuStrip = menu;
            tray.Visible = true;

            hook = new MouseHook();
            hook.LeftButtonDown += OnMouseDown;
            hook.LeftButtonUp += OnMouseUp;
            hook.Install();
        }

        protected override void ExitThreadCore()
        {
            hideTimer.Stop();
            hideTimer.Dispose();
            hook.Uninstall();
            tray.Visible = false;
            tray.Dispose();
            button.Dispose();
            base.ExitThreadCore();
        }

        private void OnMenuHelp(object sender, EventArgs e)
        {
            tray.ShowBalloonTip(
                3000, "Ziyrak",
                "Matnni belgilang — «✨ Use Ziyrak» tugmasi özi çiqadi. Ögirilgan matnni yana belgilasangiz «↩ Undo Ziyrak» körinadi.",
                ToolTipIcon.Info);
        }

        private void OnMenuExit(object sender, EventArgs e)
        {
            ExitThread();
        }

        // ---------------------------------------------------------- sichqonça ---
        private void OnMouseDown(Point point)
        {
            DateTime now = DateTime.UtcNow;

            if ((now - downTime).TotalMilliseconds < 420 &&
                Math.Abs(point.X - lastDownPoint.X) <= 6 &&
                Math.Abs(point.Y - lastDownPoint.Y) <= 6)
            {
                clickStreak++;
            }
            else
            {
                clickStreak = 1;
            }

            downTime = now;
            lastDownPoint = point;
            downPoint = point;

            if (button.Visible && !button.Bounds.Contains(point)) button.Hide();
        }

        private void OnMouseUp(Point point)
        {
            int deltaX = Math.Abs(point.X - downPoint.X);
            int deltaY = Math.Abs(point.Y - downPoint.Y);
            bool doubleClick = clickStreak >= 2;

            if (deltaX < 8 && deltaY < 8 && !doubleClick) return;
            if (IsOwnWindow(point)) return;

            Point anchor;
            if (doubleClick)
            {
                anchor = new Point(point.X, point.Y + 26);
            }
            else
            {
                anchor = new Point((downPoint.X + point.X) / 2, Math.Max(downPoint.Y, point.Y) + 16);
            }

            StartCapture(anchor);
        }

        private bool IsOwnWindow(Point point)
        {
            if (button.Visible && button.Bounds.Contains(point)) return true;

            NativeMethods.POINT native = new NativeMethods.POINT();
            native.X = point.X;
            native.Y = point.Y;

            IntPtr window = NativeMethods.WindowFromPoint(native);
            if (window == IntPtr.Zero) return false;

            uint processId;
            NativeMethods.GetWindowThreadProcessId(window, out processId);
            return processId == OwnProcessId;
        }

        // -------------------------------------------------------------- ögiriş ---
        private void StartCapture(Point anchor)
        {
            if (Interlocked.CompareExchange(ref busy, 1, 0) != 0) return;
            ThreadPool.QueueUserWorkItem(delegate { CaptureWorker(anchor); });
        }

        private void CaptureWorker(Point anchor)
        {
            try
            {
                string text = ClipboardBridge.CaptureSelection();
                if (text == null || text.Trim().Length == 0)
                {
                    HideButton();
                    return;
                }

                string trimmed = text.Trim();
                string original;
                bool canUndo = undo.TryGet(trimmed, out original);

                ShowButton(anchor, trimmed, canUndo ? original : string.Empty);
            }
            catch (Exception)
            {
                HideButton();
            }
            finally
            {
                Interlocked.Exchange(ref busy, 0);
            }
        }

        private void ShowButton(Point anchor, string text, string original)
        {
            if (button.InvokeRequired)
            {
                button.BeginInvoke((MethodInvoker)delegate { ShowButton(anchor, text, original); });
                return;
            }

            capturedText = text;
            undoOriginal = original;
            undoMode = original.Length > 0;

            button.ShowAt(undoMode ? "↩ Undo Ziyrak" : "✨ Use Ziyrak", anchor);

            hideTimer.Stop();
            hideTimer.Start();
        }

        private void HideButton()
        {
            if (button.InvokeRequired)
            {
                button.BeginInvoke((MethodInvoker)HideButton);
                return;
            }

            hideTimer.Stop();
            if (button.Visible) button.Hide();
        }

        private void OnHideTick(object sender, EventArgs e)
        {
            hideTimer.Stop();
            if (button.Visible) button.Hide();
        }

        private void OnButtonClicked(object sender, EventArgs e)
        {
            hideTimer.Stop();
            button.Hide();

            string text = capturedText;
            string original = undoOriginal;
            bool mode = undoMode;
            if (text.Length == 0) return;

            ThreadPool.QueueUserWorkItem(delegate { ApplyWorker(text, original, mode); });
        }

        private void ApplyWorker(string text, string original, bool mode)
        {
            object snapshot = ClipboardBridge.Snapshot();

            string result = mode ? original : ZiyrakEngine.Convert(text);
            if (string.IsNullOrEmpty(result)) return;

            if (!mode && string.Equals(result, text, StringComparison.Ordinal))
            {
                ShowToast("Bu matn allaqachon yangi alifboda.");
                return;
            }

            if (!ClipboardBridge.SetText(result)) return;

            Thread.Sleep(70); // Office clipboard'ni qabul qilişi uçun qisqa pauza
            NativeMethods.SendKeyCombo(NativeMethods.VK_CONTROL, NativeMethods.VK_V);

            if (mode) undo.Remove(result);
            else undo.Add(result, text);

            ClipboardBridge.RestoreLater(snapshot, 900);
        }

        private void ShowToast(string message)
        {
            if (button.InvokeRequired)
            {
                button.BeginInvoke((MethodInvoker)delegate { ShowToast(message); });
                return;
            }

            tray.ShowBalloonTip(2500, "Ziyrak", message, ToolTipIcon.Info);
        }
    }

    // =============================================================== Ögiruvçi ===
    // Lug'at asosidagi konvertatsiya:
    //   1) tutuq belgisi harf sifatida (o' / g') -> ö / ğ
    //   2) özak lug'ati (o/g -> ö/ğ) qöşimçalarni saqlab qolgan holda
    //   3) sh -> ş, ch -> ç
    //   4) özbekça w -> v
    //   5) oxiridagi "g" (tog, bog) -> "ğ"
    internal static class ZiyrakEngine
    {
        private static readonly Regex WordPattern = new Regex(@"[A-Za-z'‘’`ʻʼ]+", RegexOptions.Compiled);
        private static readonly Regex TokenPattern = new Regex(@"\S+", RegexOptions.Compiled);
        private static readonly Regex DigitPattern = new Regex(@"\d", RegexOptions.Compiled);
        private static readonly Regex CyrillicPattern = new Regex(@"\p{IsCyrillic}", RegexOptions.Compiled);
        private static readonly Regex DomainPattern = new Regex(@"^[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+$", RegexOptions.Compiled);

        private static readonly Dictionary<string, string> Roots = BuildRoots();
        private static readonly HashSet<string> Suffixes = BuildSuffixes();
        private static readonly HashSet<string> English = BuildEnglish();

        public static string Convert(string input)
        {
            if (string.IsNullOrEmpty(input)) return input;

            List<string> protectedTokens = new List<string>();
            string masked = Mask(input, protectedTokens);
            string converted = WordPattern.Replace(masked, ConvertMatch);

            return Unmask(converted, protectedTokens);
        }

        // ---------------------------------------------------------- himoyalar ---
        private static string Mask(string input, List<string> protectedTokens)
        {
            return TokenPattern.Replace(input, delegate(Match match)
            {
                string token = match.Value;
                if (!IsProtected(token)) return token;

                protectedTokens.Add(token);
                return "\u0001" + (protectedTokens.Count - 1).ToString(CultureInfo.InvariantCulture) + "\u0002";
            });
        }

        private static string Unmask(string input, List<string> protectedTokens)
        {
            if (protectedTokens.Count == 0) return input;

            for (int i = 0; i < protectedTokens.Count; i++)
            {
                string marker = "\u0001" + i.ToString(CultureInfo.InvariantCulture) + "\u0002";
                input = input.Replace(marker, protectedTokens[i]);
            }

            return input;
        }

        private static bool IsProtected(string token)
        {
            if (token.Length == 0) return true;

            if (token.IndexOf('@') >= 0) return true;                 // email, mention
            if (token.IndexOf('/') >= 0) return true;                 // havola
            if (token.IndexOf('\\') >= 0) return true;                // fayl yo'li
            if (token.IndexOf('_') >= 0) return true;                 // kod
            if (token.IndexOf('=') >= 0) return true;
            if (token.IndexOf('<') >= 0 || token.IndexOf('>') >= 0) return true;
            if (token.IndexOf('`') >= 0) return true;                 // kod
            if (DigitPattern.IsMatch(token)) return true;             // raqamli token
            if (CyrillicPattern.IsMatch(token)) return true;          // kirill matn
            if (token.StartsWith("http", StringComparison.OrdinalIgnoreCase)) return true;
            if (token.StartsWith("www.", StringComparison.OrdinalIgnoreCase)) return true;
            if (token.StartsWith("#", StringComparison.Ordinal)) return true;
            if (DomainPattern.IsMatch(token)) return true;            // example.com, Ziyrak-Pro.exe
            if (token.IndexOf('.') >= 0 && token[token.Length - 1] != '.' && token.Length > 3) return true;
            if (IsAbbreviation(token)) return true;                   // PDF, USB, OK

            return false;
        }

        private static bool IsAbbreviation(string token)
        {
            int letters = 0;
            for (int i = 0; i < token.Length; i++)
            {
                char symbol = token[i];
                if (!char.IsLetter(symbol)) continue;

                letters++;
                if (!char.IsUpper(symbol)) return false;
            }

            return letters >= 2 && letters <= 6;
        }

        // -------------------------------------------------------- söz ögirişi ---
        private static string ConvertMatch(Match match)
        {
            return ConvertWord(match.Value);
        }

        private static string ConvertWord(string word)
        {
            string lower = word.ToLowerInvariant();
            if (lower.Length < 2) return word;
            if (English.Contains(lower)) return word;

            string step = ReplaceLetterApostrophes(lower);
            step = ApplyRoots(step);
            step = ReplaceDigraphs(step);
            step = ApplyFinalRules(step);

            return ApplyCase(word, step);
        }

        private static string ReplaceLetterApostrophes(string word)
        {
            StringBuilder builder = new StringBuilder(word.Length);

            for (int i = 0; i < word.Length; i++)
            {
                char current = word[i];

                if ((current == 'o' || current == 'g') && i + 1 < word.Length && IsApostrophe(word[i + 1]))
                {
                    builder.Append(current == 'o' ? 'ö' : 'ğ');
                    i++;
                    continue;
                }

                builder.Append(current);
            }

            return builder.ToString();
        }

        private static bool IsApostrophe(char symbol)
        {
            return symbol == '\'' || symbol == '\u2018' || symbol == '\u2019' ||
                   symbol == '`' || symbol == '\u02BB' || symbol == '\u02BC';
        }

        private static string ApplyRoots(string word)
        {
            string bestKey = null;
            string bestValue = null;

            foreach (KeyValuePair<string, string> pair in Roots)
            {
                string key = pair.Key;
                if (word.Length < key.Length) continue;
                if (string.CompareOrdinal(word, 0, key, 0, key.Length) != 0) continue;

                string rest = word.Substring(key.Length);
                if (rest.Length > 0 && !Suffixes.Contains(rest)) continue;

                if (bestKey == null || key.Length > bestKey.Length)
                {
                    bestKey = key;
                    bestValue = pair.Value;
                }
            }

            if (bestKey == null) return word;
            return bestValue + word.Substring(bestKey.Length);
        }

        private static string ReplaceDigraphs(string word)
        {
            StringBuilder builder = new StringBuilder(word.Length);

            for (int i = 0; i < word.Length; i++)
            {
                char current = word[i];

                if (i + 1 < word.Length)
                {
                    char next = word[i + 1];
                    char lowerNext = char.ToLowerInvariant(next);

                    if (lowerNext == 'h' && (current == 's' || current == 'S'))
                    {
                        builder.Append(current == 'S' ? 'Ş' : 'ş');
                        i++;
                        continue;
                    }

                    if (lowerNext == 'h' && (current == 'c' || current == 'C'))
                    {
                        builder.Append(current == 'C' ? 'Ç' : 'ç');
                        i++;
                        continue;
                    }
                }

                builder.Append(current);
            }

            return builder.ToString();
        }

        private static string ApplyFinalRules(string word)
        {
            if (word.Length >= 3 && word[word.Length - 1] == 'g' && IsVowel(word[word.Length - 2]))
            {
                return word.Substring(0, word.Length - 1) + "ğ";
            }

            return word;
        }

        private static bool IsVowel(char symbol)
        {
            return "aeiouöü".IndexOf(symbol) >= 0;
        }

        private static string ApplyCase(string original, string converted)
        {
            if (converted.Length == 0) return converted;

            bool allUpper = true;
            for (int i = 0; i < original.Length; i++)
            {
                char symbol = original[i];
                if (!char.IsLetter(symbol)) continue;

                if (!char.IsUpper(symbol))
                {
                    allUpper = false;
                    break;
                }
            }

            if (allUpper) return converted.ToUpperInvariant();
            if (char.IsUpper(original[0])) return char.ToUpperInvariant(converted[0]) + converted.Substring(1);

            return converted;
        }

        // ------------------------------------------------------------- lug'at ---
        // Kalit — eski (tutuqsiz) yoziliş, qiymat — yangi alifbodagi özak.
        // Ro'yxatni özingiz töldirib borşingiz mumkin: qöşimçalar (lar, ning,
        // lik, iş, uvçi ...) avtomatik qöşiladi.
        private static Dictionary<string, string> BuildRoots()
        {
            Dictionary<string, string> roots = new Dictionary<string, string>(StringComparer.Ordinal);

            // --- o / O  ->  ö / Ö ---
            roots.Add("ozbek", "özbek");
            roots.Add("ozbekiston", "özbekiston");
            roots.Add("ozbekça", "özbekça");
            roots.Add("ozim", "özim");
            roots.Add("ozing", "özing");
            roots.Add("ozi", "özi");
            roots.Add("ozlik", "özlik");
            roots.Add("ozaro", "özaro");
            roots.Add("ozlashtir", "özleştir");
            roots.Add("ozgar", "özgar");
            roots.Add("ozgartir", "özgartir");
            roots.Add("ozak", "özak");
            roots.Add("oqi", "öqi");
            roots.Add("oqish", "öqiş");
            roots.Add("oqit", "öqit");
            roots.Add("oqituv", "öqituv");
            roots.Add("oqituvchi", "öqituvçi");
            roots.Add("oqim", "öqim");
            roots.Add("orgat", "örgat");
            roots.Add("orgatuvchi", "örgatuvçi");
            roots.Add("orin", "örin");
            roots.Add("orta", "örta");
            roots.Add("ortoq", "örtoq");
            roots.Add("orol", "örol");
            roots.Add("olka", "ölka");
            roots.Add("ozod", "özod");
            roots.Add("ozgaruv", "özgaruv");

            // --- g / G  ->  ğ / Ğ ---
            roots.Add("tog", "toğ");
            roots.Add("bog", "boğ");
            roots.Add("yog", "yoğ");
            roots.Add("dog", "doğ");
            roots.Add("chog", "çoğ");
            roots.Add("ogir", "oğir");
            roots.Add("ogri", "oğri");
            roots.Add("ogil", "oğil");
            roots.Add("ogiz", "oğiz");
            roots.Add("goya", "ğoya");
            roots.Add("galaba", "ğalaba");
            roots.Add("galla", "ğalla");
            roots.Add("gazab", "ğazab");
            roots.Add("gayrat", "ğayrat");
            roots.Add("gavda", "ğavda");
            roots.Add("govur", "ğovur");

            // --- w  ->  v (faqat şu sözlar; özingiz qöşib borşingiz mumkin) ---
            roots.Add("waqt", "vaqt");
            roots.Add("wada", "vada");
            roots.Add("wazir", "vazir");
            roots.Add("wazifa", "vazifa");
            roots.Add("waxs", "vaxş");
            roots.Add("watan", "vatan");
            roots.Add("wujud", "vujud");
            roots.Add("wiloyat", "viloyat");
            roots.Add("wori", "vori");

            return roots;
        }

        private static HashSet<string> BuildSuffixes()
        {
            HashSet<string> suffixes = new HashSet<string>(StringComparer.Ordinal);

            string[] list = new string[]
            {
                "", "lar", "ler", "lari", "laring", "larining", "larga", "larda", "lardan",
                "larim", "laringiz", "ning", "ni", "dan", "den", "ga", "ka", "qa", "da", "de",
                "im", "imiz", "ing", "ingiz", "i", "si", "miz", "niz", "dir", "mi", "chi",
                "lik", "li", "siz", "roq", "gina", "cha", "çalik", "chalik", "lash", "lesh",
                "ish", "uv", "uvchi", "uvçi", "moq", "di", "gan", "kan", "qan", "adi", "ydi",
                "ilar", "dagi", "dek", "day", "niki", "sizlar", "larniki"
            };

            for (int i = 0; i < list.Length; i++) suffixes.Add(list[i]);

            return suffixes;
        }

        // Inglizcha sözlar va atamalar özgarmaydi (chat -> çat bölmasligi uçun).
        private static HashSet<string> BuildEnglish()
        {
            HashSet<string> words = new HashSet<string>(StringComparer.Ordinal);

            string[] list = new string[]
            {
                "ship", "sheep", "shop", "shopping", "shift", "shield", "share", "shell",
                "school", "science", "schedule", "scheme", "chapter", "character", "chemistry",
                "chorus", "christmas", "chrome", "chat", "check", "cheese", "chess", "cherry",
                "chest", "chicken", "chocolate", "choice", "choose", "church", "child", "children",
                "challenge", "chance", "change", "charge", "cheap", "echo", "each", "much",
                "such", "reach", "lunch", "machine", "mechanic", "architect", "technic", "techno",
                "tech", "match", "catch", "teach", "teacher", "speech", "switch", "which",
                "sandwich", "search", "launch", "branch", "bench", "punch", "bunch", "inch",
                "kitchen", "sketch", "fetch", "stretch", "watch", "witch", "blog", "vlog",
                "dialog", "catalog", "program", "tag", "smog", "windows", "linux", "macos",
                "office", "microsoft", "excel", "word", "powerpoint", "telegram", "google",
                "brave", "firefox", "edge", "browser", "internet", "online", "site", "web",
                "file", "link", "click", "podcast", "service", "business", "manager", "marketing",
                "design", "email", "status", "update", "user", "forum", "app", "android",
                "iphone", "photo", "video", "shorts", "chatgpt", "openai", "whatsapp",
                "show", "shows", "new", "now", "know", "knowledge", "flow", "slow", "window",
                "windows", "power", "tower", "download", "software", "hardware", "review",
                "website", "wifi", "world", "work", "works", "workshop", "week", "weekly"
            };

            for (int i = 0; i < list.Length; i++) words.Add(list[i]);

            return words;
        }
    }
}
