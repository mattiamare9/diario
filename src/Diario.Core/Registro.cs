using System.Globalization;
using System.Text;

namespace Diario.Core;

/// <summary>Log su file, una riga per evento, come Write-Log dello script.</summary>
public static class Registro
{
    static readonly Encoding Utf8Bom = new UTF8Encoding(true);
    static readonly object Blocco = new();

    public static string Riga(DateTime quando, string versione, string msg) =>
        quando.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture) + " v" + versione + " " + msg;

    public static void Scrivi(string file, string versione, string msg)
    {
        try
        {
            lock (Blocco)
            {
                Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(file))!);
                File.AppendAllText(file, Riga(DateTime.Now, versione, msg) + Environment.NewLine, Utf8Bom);
            }
        }
        catch { } // il log non deve mai fermare il programma
    }
}
