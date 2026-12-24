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
        public static bool EscapePressed => (GetAsyncKeyState(0x1B) & 0x8000) != 0;
        /// <summary>止まっている Revit のメッセージ処理を1回動かし、Idling イベントが来るようにする。</summary>
        public static void Wake(IntPtr hwnd) => PostMessage(hwnd, 0, IntPtr.Zero, IntPtr.Zero);

        private static bool IsOurs(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return false;
            GetWindowThreadProcessId(hwnd, out uint pid);
            using (Process me = Process.GetCurrentProcess()) return pid == me.Id;
        }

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
            SetCursorPos(p.X, p.Y); Thread.Sleep(350);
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

                SendPlain(h, 0x014E, (IntPtr)index, IntPtr.Zero, AbortIfHung, SendTimeoutMs, out _);         // CB_SETCURSEL
                int id = GetDlgCtrlID(h) & 0xFFFF;
                foreach (int code in new[] { 9, 1, 8 })                                                       // SELENDOK, SELCHANGE, CLOSEUP
                    SendPlain(GetParent(h), 0x0111, (IntPtr)(id | (code << 16)), h, AbortIfHung, SendTimeoutMs, out _);
                SendPlain(h, 0x0147, IntPtr.Zero, IntPtr.Zero, AbortIfHung, SendTimeoutMs, out IntPtr now);   // CB_GETCURSEL
                if ((int)(long)now == index) return true;
            }
            return false;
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
