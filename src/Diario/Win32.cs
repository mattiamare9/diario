using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace Diario;

/// <summary>Finestra in primo piano e secondi senza mouse e tastiera (StlWin2 dello script).</summary>
static class Win32
{
    [StructLayout(LayoutKind.Sequential)]
    struct LASTINPUTINFO { public uint cbSize; public uint dwTime; }
    [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern int GetWindowTextLength(IntPtr h);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")] static extern bool GetLastInputInfo(ref LASTINPUTINFO l);

    public static IntPtr FinestraAttiva() => GetForegroundWindow();

    public static double IdleSec()
    {
        var l = new LASTINPUTINFO { cbSize = (uint)Marshal.SizeOf<LASTINPUTINFO>() };
        if (!GetLastInputInfo(ref l)) return 0;
        return unchecked((uint)Environment.TickCount - l.dwTime) / 1000.0;
    }

    public static (string Titolo, string App, long Hwnd) PrimoPiano()
    {
        var h = GetForegroundWindow();
        if (h == IntPtr.Zero) return ("", "", 0);
        GetWindowThreadProcessId(h, out var pid);
        var sb = new StringBuilder(GetWindowTextLength(h) + 2);
        GetWindowText(h, sb, sb.Capacity);
        return (sb.ToString(), NomeProcesso(pid), h.ToInt64());
    }

    static readonly Dictionary<uint, string> processi = [];
    static string NomeProcesso(uint pid)
    {
        if (pid == 0) return "";
        if (processi.TryGetValue(pid, out var n)) return n;
        try { using var p = Process.GetProcessById((int)pid); n = p.ProcessName; } catch { n = ""; }
        if (processi.Count > 500) processi.Clear();
        return processi[pid] = n;
    }
}
