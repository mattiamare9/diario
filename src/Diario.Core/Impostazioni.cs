using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Diario.Core;

/// <summary>impostazioni.json, con le stesse chiavi dello script (Get-Impostazioni). Lettura tollerante: chiavi
/// mancanti = predefinito, tipi convertiti (PowerShell scrive "" per i numeri non impostati).</summary>
public sealed class Impostazioni
{
    public string NomeOperatore { get; set; } = "";
    public string CartellaExport { get; set; } = "";
    public double SogliaMin { get; set; } = 5;
    public string OraPromemoria { get; set; } = "18:00";
    public string UltimoPromemoria { get; set; } = "";
    public string ModoExport { get; set; } = "file";
    public string Destinatario { get; set; } = "";
    public string TestoMail { get; set; } = "Buonasera,\r\ndi seguito il report delle attività svolte il {Data}.\r\n{Tabella}";
    public bool AllegaExcel { get; set; } = true;
    public bool AvvioWindows { get; set; } = true;
    public bool PrimoAvvioFatto { get; set; }
    public string UltimoExport { get; set; } = "";
    public string RadiciClienti { get; set; } = "";
    public int VersioneRegole { get; set; }
    public bool Pianificazione { get; set; } = true;
    public string CasellaMail { get; set; } = "";
    public string DestSegnalazioni { get; set; } = "";
    public double SogliaRossa { get; set; } = 65;
    public double SogliaVerde { get; set; } = 75;
    public bool LeggiSchermo { get; set; } = true;
    public string UltimoAvvisoEplan { get; set; } = "";
    public int? PaletteX { get; set; }
    public int? PaletteY { get; set; }
    public string UltimoInvio { get; set; } = "";
    public string UltimoInvioGiorno { get; set; } = "";
    public int MaxRighe { get; set; } = 20;

    static readonly PropertyInfo[] Proprieta = typeof(Impostazioni).GetProperties();

    public static Impostazioni Leggi(string file, Action<string>? log = null)
    {
        var imp = new Impostazioni();
        if (!File.Exists(file)) return imp;
        JsonObject j;
        try { j = JsonNode.Parse(File.ReadAllText(file, Csv.Utf8Bom))!.AsObject(); }
        catch (Exception e) { log?.Invoke("Impostazioni illeggibili, uso i predefiniti: " + e.Message); return imp; }
        var valori = new Dictionary<string, JsonNode?>(j, StringComparer.OrdinalIgnoreCase);
        foreach (var p in Proprieta)
        {
            if (!valori.TryGetValue(p.Name, out var v) || v is null) continue;
            try { if (Converti(v.AsValue(), p.PropertyType) is var (ok, x) && ok) p.SetValue(imp, x); }
            catch (Exception e) { log?.Invoke($"Impostazione {p.Name} non valida: {e.Message}"); }
        }
        return imp;
    }

    static (bool, object?) Converti(JsonValue v, Type t)
    {
        var s = v.GetValueKind() == JsonValueKind.String ? v.GetValue<string>() : v.ToJsonString();
        var inv = CultureInfo.InvariantCulture;
        if (t == typeof(string)) return (true, s);
        if (t == typeof(bool)) return bool.TryParse(s, out var b) ? (true, b) : (false, null);
        if (t == typeof(int?)) return (true, int.TryParse(s, NumberStyles.Integer, inv, out var n) ? n : null);
        if (t == typeof(int)) return int.TryParse(s, NumberStyles.Integer, inv, out var i) ? (true, i) : (false, null);
        if (t == typeof(double)) return double.TryParse(s, NumberStyles.Float, inv, out var d) ? (true, d) : (false, null);
        return (false, null);
    }

    public void Salva(string file)
    {
        var j = new JsonObject();
        foreach (var p in Proprieta)
            j[p.Name] = p.GetValue(this) switch { null => "", var x => JsonValue.Create(x) };
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(file))!);
        var tmp = file + ".tmp";
        File.WriteAllText(tmp, j.ToJsonString(new JsonSerializerOptions { TypeInfoResolver = new System.Text.Json.Serialization.Metadata.DefaultJsonTypeInfoResolver(), WriteIndented = true, Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }), new UTF8Encoding(true));
        File.Move(tmp, file, true);
    }
}
