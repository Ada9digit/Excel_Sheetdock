using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;

namespace StatDock
{
    internal static class Native
    {
        public const int GA_ROOT = 2;
        public const int GA_ROOTOWNER = 3;

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X, Y;
            public POINT(int x, int y) { X = x; Y = y; }
        }

        [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr hWnd, int flags);
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(POINT pt);

        [DllImport("user32.dll")] private static extern bool GetCursorPos(out POINT pt);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);
        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int vKey);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr hWnd, out RECT rect);
        [DllImport("user32.dll")] private static extern bool ClientToScreen(IntPtr hWnd, ref POINT pt);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hWnd);   // Win10 1607+
        private delegate bool EnumChildProc(IntPtr hWnd, IntPtr lParam);
        [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr parent, EnumChildProc cb, IntPtr lParam);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hWnd, StringBuilder sb, int max);
        [DllImport("dwmapi.dll")] private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);

        /// <summary>True while the left / right mouse button is held down (e.g. while drag-selecting cells).</summary>
        public static bool MouseButtonDown()
        {
            return (GetAsyncKeyState(0x01) & 0x8000) != 0 || (GetAsyncKeyState(0x02) & 0x8000) != 0;
        }

        /// <summary>True if the mouse cursor is inside that window.</summary>
        public static bool CursorInWindow(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return false;

            POINT p;
            RECT r;
            if (!GetCursorPos(out p) || !GetWindowRect(hwnd, out r)) return false;

            return p.X >= r.Left && p.X < r.Right && p.Y >= r.Top && p.Y < r.Bottom;
        }

        /// <summary>Window DPI (96 = 100%). Falls back to 96 on older Windows.</summary>
        public static int DpiOf(IntPtr hwnd)
        {
            try
            {
                uint d = GetDpiForWindow(hwnd);
                if (d > 0) return (int)d;
            }
            catch { }
            return 96;
        }

        /// <summary>A window's client area in screen coordinates.</summary>
        public static bool GetClientScreenRect(IntPtr hwnd, out Rectangle rect)
        {
            rect = Rectangle.Empty;

            RECT rc;
            if (!GetClientRect(hwnd, out rc)) return false;

            var pt = new POINT(0, 0);
            if (!ClientToScreen(hwnd, ref pt)) return false;

            rect = new Rectangle(pt.X, pt.Y, rc.Right - rc.Left, rc.Bottom - rc.Top);
            return rect.Width > 0 && rect.Height > 0;
        }

        /// <summary>True if the pixel at that screen point belongs to an Excel window (not another application drawn on top).</summary>
        public static bool IsInsideRoot(Point screenPt, IntPtr root)
        {
            IntPtr h = WindowFromPoint(new POINT(screenPt.X, screenPt.Y));
            return h != IntPtr.Zero && GetAncestor(h, GA_ROOT) == root;
        }

        /// <summary>Windows 11: disable rounded corners and the thin border so the strip blends into the status bar.</summary>
        public static void SquareOff(IntPtr hwnd)
        {
            try
            {
                int doNotRound = 1;                 // DWMWCP_DONOTROUND
                DwmSetWindowAttribute(hwnd, 33, ref doNotRound, sizeof(int));   // DWMWA_WINDOW_CORNER_PREFERENCE

                int none = unchecked((int)0xFFFFFFFE);                            // DWMWA_COLOR_NONE
                DwmSetWindowAttribute(hwnd, 34, ref none, sizeof(int));         // DWMWA_BORDER_COLOR
            }
            catch { }
        }

        /// <summary>
        /// True while something covers the worksheet area, so the status-bar strip must not be drawn on top:
        /// the File menu / Backstage view (File > Print with its print preview), or a dialog owned by Excel
        /// (Page Setup, Print...). Only a positive match returns true; if anything fails the strip stays as before.
        /// </summary>
        public static bool IsWorkAreaCovered(IntPtr root, IntPtr self)
        {
            try
            {
                // A dialog owned by Excel is in front.
                IntPtr fg = GetForegroundWindow();
                if (fg != IntPtr.Zero && fg != root && fg != self && GetAncestor(fg, GA_ROOTOWNER) == root)
                    return true;

                // Backstage: a large visible NetUIHWND child spanning most of the window.
                // (The ribbon is a short NetUIHWND and task panes are narrow, so neither matches.)
                Rectangle client;
                if (!GetClientScreenRect(root, out client)) return false;

                bool covered = false;
                var sb = new StringBuilder(64);
                EnumChildProc cb = delegate (IntPtr h, IntPtr lp)
                {
                    if (!IsWindowVisible(h)) return true;
                    sb.Length = 0;
                    if (GetClassName(h, sb, sb.Capacity) == 0) return true;
                    if (sb.ToString() != "NetUIHWND") return true;

                    RECT rc;
                    if (!GetWindowRect(h, out rc)) return true;
                    int w = rc.Right - rc.Left, ht = rc.Bottom - rc.Top;
                    if (w >= client.Width * 0.6 && ht >= client.Height * 0.6)
                    {
                        covered = true;
                        return false;   // stop enumerating
                    }
                    return true;
                };
                EnumChildWindows(root, cb, IntPtr.Zero);
                GC.KeepAlive(cb);
                return covered;
            }
            catch
            {
                return false;
            }
        }
    }
}
