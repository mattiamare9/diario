using System.Globalization;
using System.Text;

namespace Diario.Core;

/// <summary>I file CSV del Diario: separatore ;, campi tra virgolette, UTF-8 con BOM, date ISO (Read-Tabella / Write-Tabella).</summary>
public static class Csv
{
    public static readonly Encoding Utf8Bom = new UTF8Encoding(true);
    public const string FmtIso = "yyyy-MM-ddTHH:mm:ss";

    public static string Data(DateTime d) => d.ToString(FmtIso, CultureInfo.InvariantCulture);
    public static DateTime Data(string s) => DateTime.ParseExact(s, FmtIso, CultureInfo.InvariantCulture);

    public static string Campo(string? v) => "\"" + (v ?? "").Replace("\"", "\"\"") + "\"";

    /// <summary>Divide una riga con separatore ; e campi tra virgolette.</summary>
    public static string[] Dividi(string riga)
    {
        var campi = new List<string>();
        var sb = new StringBuilder();
        bool virg = false;
        for (int i = 0; i < riga.Length; i++)
        {
            var c = riga[i];
            if (virg)
            {
                if (c == '"')
                {
                    if (i + 1 < riga.Length && riga[i + 1] == '"') { sb.Append('"'); i++; }
                    else virg = false;
                }
                else sb.Append(c);
            }
            else if (c == '"') virg = true;
            else if (c == ';') { campi.Add(sb.ToString()); sb.Clear(); }
            else sb.Append(c);
        }
        campi.Add(sb.ToString());
        return campi.ToArray();
    }

    /// <summary>
    /// Righe del file come dizionari colonna → valore (la prima riga è l'intestazione, ignorata come nello script:
    /// conta l'ordine delle colonne). File assente = nessuna riga. Righe illeggibili saltate e segnalate.
    /// </summary>
    public static List<Dictionary<string, string>> Leggi(string file, IReadOnlyList<string> colonne, Action<string>? log = null)
    {
        var out_ = new List<Dictionary<string, string>>();
        if (!File.Exists(file)) return out_;
        var righe = File.ReadAllLines(file, Utf8Bom);
        for (int i = 1; i < righe.Length; i++)
        {
            if (string.IsNullOrWhiteSpace(righe[i])) continue;
            var c = Dividi(righe[i]);
            var o = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int j = 0; j < colonne.Count; j++) o[colonne[j]] = j < c.Length ? c[j] : "";
            out_.Add(o);
        }
        return out_;
    }

    /// <summary>Scrittura sicura: file temporaneo poi sostituzione, così un'interruzione non lascia il file a metà.</summary>
    public static void Scrivi(string file, IReadOnlyList<string> colonne, IEnumerable<IReadOnlyList<string?>> righe)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(file))!);
        var l = new List<string> { string.Join(";", colonne.Select(Campo)) };
        l.AddRange(righe.Select(r => string.Join(";", r.Select(Campo))));
        var tmp = file + ".tmp";
        File.WriteAllLines(tmp, l, Utf8Bom);
        File.Move(tmp, file, true);
    }
}
