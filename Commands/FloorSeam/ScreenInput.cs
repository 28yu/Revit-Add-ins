using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace Tools28.Commands.FloorSeam
{
    /// <summary>マウス・キーボードの操作と、Windows の標準コンボボックスの操作（すべて Revit 自身の画面に対してだけ行う）。</summary>
    internal static class ScreenInput
    {
        [StructLayout(LayoutKind.Sequential)] internal struct POINT { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)] private struct MOUSEINPUT { public int dx, dy; public uint mouseData, dwFlags, time; public IntPtr dwExtraInfo; }
        [StructLayout(LayoutKind.Sequential)] private struct KEYBDINPUT { public ushort wVk, wScan; public uint dwFlags, time; public IntPtr dwExtraInfo; }
        [StructLayout(LayoutKind.Explicit)] private struct INPUTUNION { [FieldOffset(0)] public MOUSEINPUT mi; [FieldOffset(0)] public KEYBDINPUT ki; }
        [StructLayout(LayoutKind.Sequential)] private struct INPUT { public uint type; public INPUTUNION u; }

        [StructLayout(LayoutKind.Sequential)] internal struct RECT { public int Left, Top, Right, Bottom; }
        [StructLayout(LayoutKind.Sequential)] private struct FLASHWINFO { public uint cbSize; public IntPtr hwnd; public uint dwFlags, uCount, dwTimeout; }

        private delegate bool EnumProc(IntPtr hwnd, IntPtr l);
        [DllImport("user32.dll")] private static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll")] private static extern bool GetCursorPos(out POINT p);
        [DllImport("user32.dll", SetLastError = true)] private static extern uint SendInput(uint n, INPUT[] inputs, int size);
        [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(POINT p);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumProc f, IntPtr l);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumProc f, IntPtr l);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hwnd, out RECT r);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr hwnd, out RECT r);
        [DllImport("user32.dll")] private static extern bool ScreenToClient(IntPtr hwnd, ref POINT p);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool FlashWindowEx(ref FLASHWINFO info);
        [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int GetDlgCtrlID(IntPtr hwnd);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hwnd, StringBuilder s, int n);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongW")] private static extern int GetWindowLong(IntPtr hwnd, int index);
        [DllImport("user32.dll", CharSet = CharSet.Unicode, EntryPoint = "SendMessageTimeoutW")]
        private static extern IntPtr SendText(IntPtr hwnd, uint msg, IntPtr w, StringBuilder l, uint flags, uint ms, out IntPtr result);
        [DllImport("user32.dll", CharSet = CharSet.Unicode, EntryPoint = "SendMessageTimeoutW")]
        private static extern IntPtr SendPlain(IntPtr hwnd, uint msg, IntPtr w, IntPtr l, uint flags, uint ms, out IntPtr result);
        [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr hwnd, uint msg, IntPtr w, IntPtr l);
        [DllImport("user32.dll", CharSet = CharSet.Unicode, EntryPoint = "MessageBoxW")]
        private static extern int MessageBox(IntPtr hwnd, string text, string caption, uint type);

        private const uint AbortIfHung = 2, SendTimeoutMs = 2000;

        public static POINT Cursor { get { GetCursorPos(out POINT p); return p; } }
        public static void MoveTo(POINT p) => SetCursorPos(p.X, p.Y);
        /// <summary>Revit が前面にあるときに Esc が押されているか（ほかのアプリでの Esc は数えない）。</summary>
        public static bool EscapePressed => (GetAsyncKeyState(0x1B) & 0x8000) != 0 && IsOurs(GetForegroundWindow());
        public static bool IsMinimized(IntPtr hwnd) => IsIconic(hwnd);
        /// <summary>止まっている Revit のメッセージ処理を1回動かし、Idling イベントが来るようにする。</summary>
        public static void Wake(IntPtr hwnd) => PostMessage(hwnd, 0, IntPtr.Zero, IntPtr.Zero);

        private static bool IsOurs(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return false;
            GetWindowThreadProcessId(hwnd, out uint pid);
            return pid == MyPid;
        }

        private static readonly uint MyPid = GetMyPid();
        private static uint GetMyPid() { using (Process me = Process.GetCurrentProcess()) return (uint)me.Id; }

        // ---- 裏側での操作（カーソルを動かさず、Revit の画面へ直接知らせる。Revit が前面に無くてもよい） ----

        /// <summary>ビューの描画領域にあたるウィンドウを探す。見つからなければ Zero。</summary>
        public static IntPtr FindViewWindow(IntPtr main, RECT view)
        {
            // Revit がその位置に見えていれば、マウスの操作を実際に受け取るウィンドウがそのまま分かる
            IntPtr top = WindowFromPoint(new POINT { X = (view.Left + view.Right) / 2, Y = (view.Top + view.Bottom) / 2 });
            if (IsOurs(top) && Difference(top, view) <= 60) return top;

            // 別のアプリに隠れているときは、位置と大きさがいちばん近いものを選ぶ（同じなら内側のもの）
            IntPtr best = IntPtr.Zero;
            int least = 200;
            EnumProc check = (h, l) =>
            {
                if (!IsWindowVisible(h)) return true;
                int d = Difference(h, view);
                if (d <= least) { least = d; best = h; }
                return true;
            };
            EnumChildWindows(main, check, IntPtr.Zero);
            // 別ウィンドウに切り離したビュー
            EnumWindows((h, l) =>
            {
                if (h != main && IsOurs(h) && IsWindowVisible(h)) { check(h, l); EnumChildWindows(h, check, IntPtr.Zero); }
                return true;
            }, IntPtr.Zero);
            return best;
        }

        private static int Difference(IntPtr h, RECT v) => GetWindowRect(h, out RECT r)
            ? Math.Abs(r.Left - v.Left) + Math.Abs(r.Top - v.Top) + Math.Abs(r.Right - v.Right) + Math.Abs(r.Bottom - v.Bottom)
            : int.MaxValue;

        public static string Describe(IntPtr h) =>
            h == IntPtr.Zero ? "なし" : GetWindowRect(h, out RECT r) ? $"{ClassName(h)} {r.Left},{r.Top}-{r.Right},{r.Bottom}" : ClassName(h);

        public static (int W, int H) ClientSize(IntPtr h) { GetClientRect(h, out RECT r); return (r.Right, r.Bottom); }

        public static POINT ToClient(IntPtr h, POINT p) { ScreenToClient(h, ref p); return p; }

        /// <param name="p">h の中での位置</param>
        public static void PostClick(IntPtr h, POINT p, int hoverMs)
        {
            PostMessage(h, 0x0200, IntPtr.Zero, Pack(p.X + 3, p.Y + 3));   // WM_MOUSEMOVE
            PostMessage(h, 0x0200, IntPtr.Zero, Pack(p.X, p.Y));
            Thread.Sleep(hoverMs);
            // 実際のカーソルは別の場所にあるので、クリックの直前にもう一度位置を知らせる
            PostMessage(h, 0x0200, IntPtr.Zero, Pack(p.X, p.Y));
            PostMessage(h, 0x0201, (IntPtr)1, Pack(p.X, p.Y));             // WM_LBUTTONDOWN
            PostMessage(h, 0x0202, IntPtr.Zero, Pack(p.X, p.Y));           // WM_LBUTTONUP
        }

        private static IntPtr Pack(int x, int y) => (IntPtr)(((y & 0xFFFF) << 16) | (x & 0xFFFF));

        /// <summary>Esc を送る。</summary>
        public static void PostEscape(IntPtr h)
        {
            PostMessage(h, 0x0100, (IntPtr)0x1B, (IntPtr)0x00010001);
            PostMessage(h, 0x0101, (IntPtr)0x1B, unchecked((IntPtr)(int)0xC0010001));
        }

        /// <summary>Revit が再計算などで固まっている間、手が空くまで待つ（最長 ms）。</summary>
        public static void WaitResponsive(IntPtr h, uint ms) => SendPlain(h, 0, IntPtr.Zero, IntPtr.Zero, 0, ms, out _);

        /// <summary>終わったことを知らせるため、Revit が後ろにあるときはタスクバーのボタンを点滅させる。</summary>
        public static void Flash(IntPtr h)
        {
            if (IsOurs(GetForegroundWindow())) return;
            var info = new FLASHWINFO { hwnd = h, dwFlags = 3 | 12 };       // FLASHW_ALL | FLASHW_TIMERNOFG
            info.cbSize = (uint)Marshal.SizeOf(typeof(FLASHWINFO));
            FlashWindowEx(ref info);
        }

        // ---- 実際のマウスでの操作（裏側での操作が効かないときの予備） ----

        /// <summary>その位置に見えているのが Revit の画面で、Revit が前面にあるか（別のアプリをクリックしないため）。</summary>
        public static bool IsRevitAt(POINT p) => IsOurs(WindowFromPoint(p)) && IsOurs(GetForegroundWindow());

        public static void Activate(IntPtr hwnd)
        {
            if (!IsOurs(GetForegroundWindow())) SetForegroundWindow(hwnd);
        }

        public static void Click(POINT p)
        {
            // 少しずらしてから合わせると、Revit がエッジを強調表示してくれる
            SetCursorPos(p.X + 3, p.Y + 3); Thread.Sleep(80);
            SetCursorPos(p.X, p.Y); Thread.Sleep(200);
            Send(new INPUT { type = 0, u = new INPUTUNION { mi = new MOUSEINPUT { dwFlags = 0x0002 } } });
            Thread.Sleep(40);
            Send(new INPUT { type = 0, u = new INPUTUNION { mi = new MOUSEINPUT { dwFlags = 0x0004 } } });
        }

        public static void PressEscape()
        {
            if (!IsOurs(GetForegroundWindow())) return;
            Send(new INPUT { type = 1, u = new INPUTUNION { ki = new KEYBDINPUT { wVk = 0x1B } } });
            Thread.Sleep(30);
            Send(new INPUT { type = 1, u = new INPUTUNION { ki = new KEYBDINPUT { wVk = 0x1B, dwFlags = 2 } } });
        }

        private static void Send(INPUT i) => SendInput(1, new[] { i }, Marshal.SizeOf(typeof(INPUT)));

        /// <summary>Revit を操作できる状態のまま前面に出す確認画面。OK なら true。</summary>
        public static bool Ask(string text, string caption) =>
            MessageBox(IntPtr.Zero, text, caption, 0x1 | 0x40 | 0x10000 | 0x40000) == 1;   // OKCANCEL | 情報 | 前面へ | 最前面

        // ---- Windows の標準コンボボックス ----

        /// <summary>候補の名前を持つコンボボックスを探して選ぶ。選べたら true。seen には見つけた一覧（調査用）が入る。</summary>
        public static bool SelectInWin32Combo(IntPtr root, Func<string, bool> match, List<string> seen)
        {
            var combos = new List<IntPtr>();
            EnumChildWindows(root, (h, l) =>
            {
                if (IsWindowVisible(h) && ClassName(h).IndexOf("ComboBox", StringComparison.OrdinalIgnoreCase) >= 0) combos.Add(h);
                return true;
            }, IntPtr.Zero);

            foreach (IntPtr h in combos)
            {
                List<string> items = Items(h);
                if (items == null) { seen.Add($"Win32 {ClassName(h)} id={GetDlgCtrlID(h)}: 文字を持たない"); continue; }
                seen.Add($"Win32 {ClassName(h)} id={GetDlgCtrlID(h)}: {items.Count}件 [{string.Join(" | ", items.GetRange(0, Math.Min(8, items.Count)))}]");
                int index = items.FindIndex(s => match(s));
                if (index < 0) continue;

                SendPlain(h, 0x0147, IntPtr.Zero, IntPtr.Zero, AbortIfHung, SendTimeoutMs, out IntPtr current);
                if ((int)(long)current == index) return true;   // すでに選ばれている
                SendPlain(h, 0x014E, (IntPtr)index, IntPtr.Zero, AbortIfHung, SendTimeoutMs, out _);         // CB_SETCURSEL
                int id = GetDlgCtrlID(h) & 0xFFFF;
                foreach (int code in new[] { 9, 1, 8 })                                                       // SELENDOK, SELCHANGE, CLOSEUP
                    SendPlain(GetParent(h), 0x0111, (IntPtr)(id | (code << 16)), h, AbortIfHung, SendTimeoutMs, out _);
                SendPlain(h, 0x0147, IntPtr.Zero, IntPtr.Zero, AbortIfHung, SendTimeoutMs, out IntPtr now);   // CB_GETCURSEL
                if ((int)(long)now == index) return true;
            }
            return false;
        }

        /// <summary>リボン（WPF の画面）にあたる、ビューより上にあるウィンドウ。</summary>
        public static List<IntPtr> FindRibbonWindows(IntPtr main, int bottom)
        {
            var list = new List<IntPtr>();
            EnumChildWindows(main, (h, l) =>
            {
                if (IsWindowVisible(h) && GetWindowRect(h, out RECT r) && r.Bottom > r.Top && r.Bottom <= bottom + 5
                    && ClassName(h).StartsWith("HwndWrapper", StringComparison.Ordinal)) list.Add(h);
                return true;
            }, IntPtr.Zero);
            return list;
        }

        private static string ClassName(IntPtr h)
        {
            var s = new StringBuilder(256);
            GetClassName(h, s, s.Capacity);
            return s.ToString();
        }

        private static List<string> Items(IntPtr h)
        {
            int style = GetWindowLong(h, -16);
            bool ownerDraw = (style & 0x30) != 0, hasStrings = (style & 0x200) != 0;
            if (ownerDraw && !hasStrings) return null;

            var list = new List<string>();
            SendPlain(h, 0x0146, IntPtr.Zero, IntPtr.Zero, AbortIfHung, SendTimeoutMs, out IntPtr n);         // CB_GETCOUNT
            for (int i = 0; i < Math.Min(500, (int)(long)n); i++)
            {
                SendPlain(h, 0x0149, (IntPtr)i, IntPtr.Zero, AbortIfHung, SendTimeoutMs, out IntPtr len);     // CB_GETLBTEXTLEN
                if ((long)len < 0 || (long)len > 1000) { list.Add(""); continue; }
                var s = new StringBuilder((int)(long)len + 1);
                SendText(h, 0x0148, (IntPtr)i, s, AbortIfHung, SendTimeoutMs, out _);                          // CB_GETLBTEXT
                list.Add(s.ToString());
            }
            return list;
        }
    }
}
