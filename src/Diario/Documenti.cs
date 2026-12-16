using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using Diario.Core;

namespace Diario;

/// <summary>
/// Percorso del documento in primo piano e cliente letto dalla sua intestazione (Resolve-Documento).
/// Solo lettura, solo sul PC: Word/Excel/PowerPoint aperti, finestre di Esplora risorse, Recenti di Windows.
/// </summary>
static class Documenti
{
    [DllImport("ole32.dll")] static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);
    [DllImport("oleaut32.dll")] static extern int GetActiveObject(ref Guid clsid, IntPtr riservato, [MarshalAs(UnmanagedType.IUnknown)] out object? obj);

    static object? Attivo(string progId)
    {
        if (CLSIDFromProgID(progId, out var id) != 0) return null;
        return GetActiveObject(ref id, IntPtr.Zero, out var o) == 0 ? o : null;
    }

    static void Rilascia(List<object?> l)
    {
        foreach (var o in l) try { if (o is not null && Marshal.IsComObject(o)) Marshal.ReleaseComObject(o); } catch { }
    }

    static bool Locale(string p) => Regex.IsMatch(p ?? "", @"^[A-Za-z]:\\|^\\\\");

    public static (string Percorso, string Cliente) Risolvi(string app, string titolo, long hwnd)
    {
        string p = "", cli = "";
        if (Ps.In(app, "WINWORD", "EXCEL", "POWERPNT"))
        {
            var (perc, testo) = Office(app);
            p = perc;
            cli = Interprete.RagioneSocialeDaTesto(testo);
        }
        else if (Ps.Eq(app, "explorer")) p = Esplora(hwnd);
        if (p == "") p = Recenti(Interprete.NomeDocumento(app, titolo, ""));
        return (p, cli);
    }

    static (string, string) Office(string app)
    {
        string perc = "";
        var t = new StringBuilder();
        var o = new List<object?>();
        try
        {
            switch (app.ToUpperInvariant())
            {
                case "WINWORD":
                {
                    dynamic? a = Attivo("Word.Application"); o.Add(a); if (a is null) break;
                    dynamic d = a.ActiveDocument; o.Add(d);
                    perc = (string)d.FullName;
                    try
                    {
                        dynamic secs = d.Sections; o.Add(secs); dynamic sec = secs.Item(1); o.Add(sec); dynamic hs = sec.Headers; o.Add(hs);
                        for (int k = 1; k <= 3; k++)
                            try { dynamic h = hs.Item(k); o.Add(h); dynamic hr = h.Range; o.Add(hr); t.AppendLine((string)hr.Text); } catch { }
                    }
                    catch { }
                    try { dynamic c = d.Content; o.Add(c); int fine = Math.Min(2500, (int)c.End); dynamic r = d.Range(0, fine); o.Add(r); t.AppendLine((string)r.Text); } catch { }
                    break;
                }
                case "EXCEL":
                {
                    dynamic? a = Attivo("Excel.Application"); o.Add(a); if (a is null) break;
                    dynamic w = a.ActiveWorkbook; o.Add(w); perc = (string)w.FullName;
                    dynamic ws = a.ActiveSheet; o.Add(ws);
                    try
                    {
                        dynamic ps = ws.PageSetup; o.Add(ps);
                        foreach (var x in new[] { (string?)ps.LeftHeader, (string?)ps.CenterHeader, (string?)ps.RightHeader })
                            t.AppendLine(Regex.Replace(x ?? "", "&[A-Za-z]|&\"[^\"]*\"|&\\d+", " "));
                    }
                    catch { }
                    try
                    {
                        dynamic rg = ws.Range("A1:L20"); o.Add(rg);
                        if (rg.Value2 is Array v) foreach (var x in v) if (x is string s) t.AppendLine(s);
                    }
                    catch { }
                    break;
                }
                case "POWERPNT":
                {
                    dynamic? a = Attivo("PowerPoint.Application"); o.Add(a); if (a is null) break;
                    dynamic p = a.ActivePresentation; o.Add(p); perc = (string)p.FullName;
                    break;
                }
            }
        }
        catch { }
        finally { Rilascia(o); }
        if (!Locale(perc)) perc = "";
        var testo = t.ToString();
        return (perc, testo.Length > 6000 ? testo[..6000] : testo);
    }

    static string Esplora(long hwnd)
    {
        var o = new List<object?>();
        try
        {
            var tipo = Type.GetTypeFromProgID("Shell.Application");
            if (tipo is null) return "";
            dynamic sh = Activator.CreateInstance(tipo)!; o.Add(sh);
            dynamic wins = sh.Windows(); o.Add(wins);
            foreach (dynamic w in wins)
            {
                o.Add(w);
                try
                {
                    if ((long)w.HWND == hwnd)
                    {
                        string p = w.Document.Folder.Self.Path;
                        return Locale(p) ? p : "";
                    }
                }
                catch { }
            }
        }
        catch { }
        finally { Rilascia(o); }
        return "";
    }

    static string Recenti(string nome)
    {
        if (!Regex.IsMatch(nome ?? "", @"\.[A-Za-z0-9]{2,5}$")) return "";
        var lnk = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Recent), nome + ".lnk");
        if (!File.Exists(lnk)) return "";
        var o = new List<object?>();
        try
        {
            var tipo = Type.GetTypeFromProgID("WScript.Shell");
            if (tipo is null) return "";
            dynamic ws = Activator.CreateInstance(tipo)!; o.Add(ws);
            dynamic sc = ws.CreateShortcut(lnk); o.Add(sc);
            string p = sc.TargetPath;
            if (!string.IsNullOrEmpty(p) && (File.Exists(p) || Directory.Exists(p))) return p;
        }
        catch { }
        finally { Rilascia(o); }
        return "";
    }
}
