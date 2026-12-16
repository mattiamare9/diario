using System.Management;
using Microsoft.Win32;

namespace Diario;

/// <summary>
/// Passaggio dal vecchio script: si chiude la copia ancora aperta, si tolgono le vecchie voci di avvio e la vecchia icona
/// del desktop se puntano allo script. Non si cancella nient'altro: i dati restano dove sono.
/// </summary>
static class Migrazione
{
    static readonly string[] Comandi = ["SAFETIA Diario del giorno rev.", "SAFETIA Assistente attivita del giorno rev.", "SAFETIA TempiLavoro rev."];
    static string Desktop => Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);

    /// <summary>Prima di prendere la copia unica: chiude lo script (PowerShell o il suo .exe in un'altra cartella).</summary>
    public static void ChiudiVecchio()
    {
        var mio = Path.GetFullPath(Environment.ProcessPath ?? "");
        try
        {
            using var q = new ManagementObjectSearcher("SELECT ProcessId, CommandLine, ExecutablePath, Name FROM Win32_Process WHERE Name='powershell.exe' OR Name='SAFETIA Diario del giorno.exe' OR Name='SAFETIA Assistente attivita del giorno.exe'");
            foreach (ManagementObject p in q.Get())
            {
                using (p)
                {
                    var cmd = p["CommandLine"] as string ?? "";
                    var exe = p["ExecutablePath"] as string ?? "";
                    var nome = p["Name"] as string ?? "";
                    var vecchio = nome == "powershell.exe" ? Comandi.Any(c => cmd.Contains(c, StringComparison.OrdinalIgnoreCase))
                        : exe != "" && !string.Equals(Path.GetDirectoryName(Path.GetFullPath(exe)), Path.GetDirectoryName(mio), StringComparison.OrdinalIgnoreCase) && !exe.Contains(@"\SafetiaDiario\", StringComparison.OrdinalIgnoreCase);
                    if (!vecchio) continue;
                    var pid = Convert.ToInt32(p["ProcessId"]);
                    try
                    {
                        using var pr = System.Diagnostics.Process.GetProcessById(pid);
                        pr.Kill(); pr.WaitForExit(3000);
                        App.Log("Chiusa la vecchia copia dello script (processo " + pid + ")");
                    }
                    catch (Exception e) { App.Log("Vecchia copia non chiusa (" + pid + "): " + e.Message); }
                }
            }
        }
        catch (Exception e) { App.Log("Ricerca del vecchio script: " + e.Message); }
    }

    /// <summary>Voci di avvio e icone del vecchio programma; cartella sul desktop "Assistente attività" → "Diario del giorno".</summary>
    public static void Pulisci(Diario.Core.Impostazioni imp)
    {
        try
        {
            using var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Run", true);
            foreach (var n in new[] { "SAFETIA Assistente attivita del giorno", "SAFETIA TempiLavoro" })
                if (k?.GetValue(n) is not null) { k.DeleteValue(n, false); App.Log("Tolta la vecchia voce di avvio " + n); }
        }
        catch (Exception e) { App.Log("Vecchie voci di avvio: " + e.Message); }
        foreach (var nl in new[] { "Diario del giorno.lnk", "Assistente attività del giorno.lnk", "SAFETIA TempiLavoro.lnk" })
        {
            var p = Path.Combine(Desktop, nl);
            try { if (File.Exists(p) && PuntaAlloScript(p)) { File.Delete(p); App.Log("Tolta la vecchia icona del desktop " + nl); } }
            catch (Exception e) { App.Log("Vecchia icona " + nl + ": " + e.Message); }
        }
        var nuova = Path.Combine(Desktop, "Diario del giorno");
        var vecchia = Path.Combine(Desktop, "Assistente attività");
        try { if (Directory.Exists(vecchia) && !Directory.Exists(nuova)) { Directory.Move(vecchia, nuova); App.Log("Cartella sul desktop rinominata in \"Diario del giorno\""); } } catch { }
        if (imp.CartellaExport == vecchia) imp.CartellaExport = nuova;
        try { Directory.CreateDirectory(nuova); } catch (Exception e) { App.Log("Cartella sul desktop non creata: " + e.Message); }
        if (imp.CartellaExport == "" || imp.CartellaExport.EndsWith(@"\Risultati", StringComparison.OrdinalIgnoreCase) || !Directory.Exists(imp.CartellaExport)) imp.CartellaExport = nuova;
    }

    static bool PuntaAlloScript(string lnk)
    {
        dynamic? sh = null, l = null;
        try
        {
            var t = Type.GetTypeFromProgID("WScript.Shell");
            if (t is null) return false;
            sh = Activator.CreateInstance(t)!;
            l = sh.CreateShortcut(lnk);
            string target = l.TargetPath, args = l.Arguments;
            var mio = Environment.ProcessPath ?? "";
            if (string.Equals(target, mio, StringComparison.OrdinalIgnoreCase) || target.Contains(@"\SafetiaDiario\", StringComparison.OrdinalIgnoreCase)) return false;
            return target.EndsWith(".exe", StringComparison.OrdinalIgnoreCase) && Path.GetFileName(target).StartsWith("SAFETIA", StringComparison.OrdinalIgnoreCase)
                || args.Contains(".bat", StringComparison.OrdinalIgnoreCase) || args.Contains(".ps1", StringComparison.OrdinalIgnoreCase);
        }
        catch { return false; }
        finally
        {
            if (l is not null) System.Runtime.InteropServices.Marshal.ReleaseComObject(l);
            if (sh is not null) System.Runtime.InteropServices.Marshal.ReleaseComObject(sh);
        }
    }

    /// <summary>Set-CollegamentoDesktop: icona "SAFETIA Diario del giorno" sul desktop verso questo programma.</summary>
    public static void CollegamentoDesktop()
    {
        dynamic? sh = null, l = null;
        try
        {
            sh = Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell")!)!;
            l = sh.CreateShortcut(Path.Combine(Desktop, "SAFETIA Diario del giorno.lnk"));
            var exe = Environment.ProcessPath!; // Velopack installa sempre in ...\SafetiaDiario\current
            l.TargetPath = exe;
            l.WorkingDirectory = Path.GetDirectoryName(exe);
            l.IconLocation = exe + ",0";
            l.Description = "SAFETIA - Diario del giorno";
            l.Save();
        }
        finally
        {
            if (l is not null) System.Runtime.InteropServices.Marshal.ReleaseComObject(l);
            if (sh is not null) System.Runtime.InteropServices.Marshal.ReleaseComObject(sh);
        }
    }
}
