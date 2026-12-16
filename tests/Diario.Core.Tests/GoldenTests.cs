using System.Collections;
using System.Globalization;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Nodes;
using Diario.Core;

namespace Diario.Core.Tests;

/// <summary>
/// Confronto con lo script originale: tests/golden/attesi.json è calcolato dalle funzioni della rev.31
/// (tests/golden/genera.ps1) sugli input di tests/golden/casi.json.
/// </summary>
public class GoldenTests
{
    static readonly string Cartella = Path.Combine(Radice(), "tests", "golden");
    static string Radice()
    {
        var d = new DirectoryInfo(AppContext.BaseDirectory);
        while (d is not null && !File.Exists(Path.Combine(d.FullName, "Diario.sln"))) d = d.Parent;
        return d!.FullName;
    }

    public static IEnumerable<object[]> Casi()
    {
        var casi = JsonNode.Parse(File.ReadAllText(Path.Combine(Cartella, "casi.json")))!.AsArray();
        var attesi = JsonNode.Parse(File.ReadAllText(Path.Combine(Cartella, "attesi.json")))!.AsArray();
        for (int i = 0; i < casi.Count; i++)
            yield return [i, (string)casi[i]!["fn"]!];
    }

    static readonly Lazy<(JsonArray casi, JsonArray attesi)> Dati = new(() => (
        JsonNode.Parse(File.ReadAllText(Path.Combine(Cartella, "casi.json")))!.AsArray(),
        JsonNode.Parse(File.ReadAllText(Path.Combine(Cartella, "attesi.json")))!.AsArray()));

    static readonly IReadOnlyList<Regola> RegoleRS = [new("vigne", "SOCIETA AGRICOLA LE VIGNE")];
    static readonly IReadOnlyList<Regola> Apprese = [new(@"D:\Lavori\Bianchi S.p.A.", "Bianchi SpA")];
    static readonly IReadOnlyList<string> Radici = [@"D:\T1 Dropbox\DOC-SA\CLIENTI"];

    [Theory]
    [MemberData(nameof(Casi))]
    public void Come_lo_script_originale(int i, string fn)
    {
        var x = Dati.Value.casi[i]!["args"]!.AsArray();
        var atteso = Dati.Value.attesi[i]!["atteso"];
        object? r = fn switch
        {
            "NumeroIt" => Testo.NumeroIt(S(x[0])),
            "Filtro" => Filtro(x),
            "SplitCsv" => new { Campi = Csv.Dividi(S(x[0])) },
            "Durata3" => Testo.Durata3((double)x[0]!),
            "OraTesto" => Testo.OraTesto(S(x[0]))?.ToString(),
            "Minuti" => Testo.Minuti(S(x[0])),
            "Priorita" => new { P = Testo.Priorita(S(x[0])), Rango = Testo.Rango(S(x[0])) },
            "StessoCliente" => Testo.StessoCliente(S(x[0]), S(x[1])),
            "Interpretazione" => Interprete.Interpreta(S(x[0]), S(x[1]), S(x[2]), Interprete.RegoleAttivitaPredefinite, RegoleRS, Apprese, Radici, S(x[3])),
            "RSDaTesto" => Interprete.RagioneSocialeDaTesto(S(x[0])),
            "NonPertinente" => Controlli.TestoNonPertinente(S(x[0])),
            "Step" => Step(x),
            "Giornata" => Giornata(x[0]!),
            "Legenda" => Legenda.Tasti(),
            "Destinatari" => Esportazione.ControllaDestinatari(S(x[0])),
            "Registro" => new { R = Esportazione.AggiornaRegistro(Mappe(x[0]), S(x[1]), Mappe(x[2]).Select(m => new Dictionary<string, string>(m)), S(x[3])) },
            "Uscite" => Uscite(x),
            _ => throw new InvalidOperationException(fn),
        };
        var ottenuto = Norm(r);
        Assert.True(Uguali(atteso, ottenuto), $"caso {i} {fn}: prima differenza in {Differenza(atteso, ottenuto, "")}");
    }

    static string S(JsonNode? n) => n is null ? "" : (string)n!;
    static DateTime D(JsonNode? n) => DateTime.ParseExact((string)n!, "yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);

    static object Filtro(JsonArray x)
    {
        var c = Core.Filtro.Condizione(x[0] is null ? null : S(x[0]));
        return new { Cond = c, Ok = Core.Filtro.Prova(S(x[1]), x[2] is null ? null : (double)x[2]!, c) };
    }

    static object Step(JsonArray x)
    {
        Blocco? cor = x[0] is null ? null : new Blocco(D(x[0]!["Inizio"]), D(x[0]!["Fine"]), S(x[0]!["App"]), S(x[0]!["Titolo"]), S(x[0]!["Pratica"]));
        var c = x[1]!;
        var cam = new Campione(D(c["Ora"]), S(c["App"]), S(c["Titolo"]), S(c["Pratica"]), (double)c["InattivoSec"]!);
        return Rilevazione.Passo(cor, cam, (double)x[2]!);
    }

    static List<Dictionary<string, string>> Mappe(JsonNode? a) =>
        a is null ? [] : a.AsArray().Select(o => o!.AsObject().ToDictionary(k => k.Key, k => S(k.Value))).ToList();

    static (ReportGiorno Rep, List<Piano> Piani, DateTime Giorno) Giorno(JsonNode g)
    {
        var seg = g["Segmenti"]!.AsArray().Select(s => new Segmento
        {
            Inizio = D(s!["Inizio"]), Fine = D(s["Fine"]), App = S(s["App"]), Titolo = S(s["Titolo"]), Percorso = S(s["Percorso"]), Cliente = S(s["Cliente"]),
        }).ToList();
        var man = g["Manuali"]!.AsArray().Select(m => new Riga
        {
            Id = S(m!["Id"]), Inizio = D(m["Inizio"]), Fine = D(m["Fine"]), RS = S(m["RS"]), Attivita = S(m["Attivita"]), Documenti = S(m["Documenti"]),
            Tipo = S(m["Tipo"]), Percorsi = S(m["Percorsi"]), Capo = S(m["Capo"]), Priorita = S(m["Priorita"]), Piano = S(m["Piano"]),
            Approvata = S(m["Approvata"]), Luogo = S(m["Luogo"]),
        }).ToList();
        var esc = g["Esclusioni"]!.AsArray().Select(e => new Intervallo(D(e!["Inizio"]), D(e["Fine"]))).ToList();
        var piani = g["Piani"]!.AsArray().Select(p => new Piano
        {
            Id = S(p!["Id"]), Priorita = S(p["Priorita"]), RS = S(p["RS"]), Attivita = S(p["Attivita"]), Presunto = S(p["Presunto"]), Stato = S(p["Stato"]), Tipo = S(p["Tipo"]),
        }).ToList();
        var interp = new Interprete(Interprete.RegoleAttivitaPredefinite, RegoleRS, Apprese, Radici);
        var rep = Report.Giorno(Report.UnisciSegmenti(seg.Select(interp.Segmento).ToList()), man, esc, null);
        rep.Righe = Report.Compatta(rep.Righe, (int)g["Max"]!);
        return (rep, piani, D(g["Giorno"]));
    }

    static object Uscite(JsonArray x)
    {
        var (rep, piani, giorno) = Giorno(x[0]!);
        var nome = S(x[2]);
        var eff = x[3]!.AsObject().ToDictionary(k => k.Key, k => (double)k.Value!);
        var prev = x[4]!.AsObject().ToDictionary(k => k.Key, k => (double)k.Value!);
        var log = Mappe(x[5]);
        var pc = Report.PianiCalcolati(piani, rep.Righe);
        var intest = new Intestazione("31", "2026-11-14T12:22", S(x[1]), 65, 75, "Copyright © SAFETIA SRL.");
        var rp = Esportazione.CalcolaRiepiloghi(rep.Righe, eff, prev);
        string corpo;
        try { corpo = Esportazione.CorpoMail(rep.Righe, rep, giorno, nome, rp, pc, intest); }
        catch (InvalidOperationException e) { corpo = "ERRORE: " + e.Message; }
        return new
        {
            Corpo = corpo,
            Riepiloghi = rp,
            Scelte = Esportazione.TabellaAttivita(rep.Righe),
            Fogli = Esportazione.FogliReport(rep.Righe, rep, rp, giorno, nome, "2026-11-02T18:00", @"C:\Users\x\Desktop\Diario del giorno", pc, intest,
                "2026-11-02 Diario del giorno - Rossi Mario", log),
        };
    }

    static object Giornata(JsonNode g)
    {
        var seg = g["Segmenti"]!.AsArray().Select(s => new Segmento
        {
            Inizio = D(s!["Inizio"]), Fine = D(s["Fine"]), App = S(s["App"]), Titolo = S(s["Titolo"]), Percorso = S(s["Percorso"]), Cliente = S(s["Cliente"]),
        }).ToList();
        var man = g["Manuali"]!.AsArray().Select(m => new Riga
        {
            Id = S(m!["Id"]), Inizio = D(m["Inizio"]), Fine = D(m["Fine"]), RS = S(m["RS"]), Attivita = S(m["Attivita"]), Documenti = S(m["Documenti"]),
            Tipo = S(m["Tipo"]), Percorsi = S(m["Percorsi"]), Capo = S(m["Capo"]), Priorita = S(m["Priorita"]), Piano = S(m["Piano"]),
            Approvata = S(m["Approvata"]), Luogo = S(m["Luogo"]),
        }).ToList();
        var esc = g["Esclusioni"]!.AsArray().Select(e => new Intervallo(D(e!["Inizio"]), D(e["Fine"]))).ToList();
        var piani = g["Piani"]!.AsArray().Select(p => new Piano
        {
            Id = S(p!["Id"]), Priorita = S(p["Priorita"]), RS = S(p["RS"]), Attivita = S(p["Attivita"]), Presunto = S(p["Presunto"]), Stato = S(p["Stato"]), Tipo = S(p["Tipo"]),
        }).ToList();
        var giorno = D(g["Giorno"]);

        var interp = new Interprete(Interprete.RegoleAttivitaPredefinite, RegoleRS, Apprese, Radici);
        var auto = Report.UnisciSegmenti(seg.Select(interp.Segmento).ToList());
        var rep = Report.Giorno(auto, man, esc, null);
        rep.Righe = Report.Compatta(rep.Righe, (int)g["Max"]!);
        var calcolati = Report.PianiCalcolati(piani, rep.Righe);
        var rip = Report.Ripartizione(rep.Righe);
        return new
        {
            Auto = auto.Count,
            Report = rep,
            Piani = calcolati,
            Ordine = Report.RigheOrdinate(rep.Righe, calcolati).Select(o => o.Tipo + ":" + o.Id).ToList(),
            Ripartizione = rip,
            Soglia = Report.Soglia(rip.PercCliente),
            Verificare = Controlli.DaVerificare(rep.Righe),
            Appuntamenti = Report.Appuntamenti(rep.Righe, giorno),
            PerRS = Report.RiepilogoPer(rep.Righe, r => r.RS, ""),
            PerTipo = Report.RiepilogoPer(rep.Righe, r => r.Tipo),
            Sovrapposte = man.Count > 0 ? Report.TogliSovrapposizione(man, man[0].Inizio, man[0].Inizio.AddMinutes(20)) : [],
            Intervallo = man.Count > 0 ? Report.ControllaIntervallo(man[0].Inizio, man[0].Fine, man, "nessuno", rep.Inizio, rep.Fine) : "",
        };
    }

    // ---- forma neutra, uguale a F di genera.ps1 ----
    static JsonNode? Norm(object? v)
    {
        switch (v)
        {
            case null: return null;
            case DateTime d: return d.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
            case double or float or decimal: return Math.Round(Convert.ToDouble(v), 3);
            case string or bool or int or long: return JsonValue.Create(v);
            case IDictionary dict:
                var o = new JsonObject();
                foreach (var k in dict.Keys.Cast<object>().Select(k => k.ToString()!).OrderBy(k => k, StringComparer.Ordinal)) o[k] = Norm(dict[k]);
                return o;
            case IEnumerable e: return new JsonArray(e.Cast<object?>().Select(Norm).ToArray());
        }
        var obj = new JsonObject();
        foreach (var p in v.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance).OrderBy(p => p.Name, StringComparer.Ordinal))
            obj[p.Name] = Norm(p.GetValue(v));
        return obj;
    }

    // chiavi mancanti valgono come null/"" (gli oggetti di PowerShell non hanno sempre le stesse proprietà)
    static bool Uguali(JsonNode? a, JsonNode? b)
    {
        if (Vuoto(a) && Vuoto(b)) return true;
        if (a is null || b is null) return false;
        if (a is JsonObject oa && b is JsonObject ob)
            return oa.Select(p => p.Key).Union(ob.Select(p => p.Key)).All(k => SenzaOrdine.Contains(k) ? UgualiSenzaOrdine(oa[k], ob[k]) : Uguali(oa[k], ob[k]));
        if (a is JsonArray aa && b is JsonArray ab)
            return aa.Count == ab.Count && aa.Zip(ab).All(p => Uguali(p.First, p.Second));
        var va = a.AsValue(); var vb = b.AsValue();
        if (va.GetValueKind() == JsonValueKind.Number && vb.GetValueKind() == JsonValueKind.Number)
            return Math.Abs(double.Parse(a.ToJsonString(), CultureInfo.InvariantCulture) - double.Parse(b.ToJsonString(), CultureInfo.InvariantCulture)) < 0.001;
        return a.ToJsonString() == b.ToJsonString();
    }

    // riepiloghi per cliente e tipo: a parità di secondi lo script li ordina come capita (hashtable)
    static readonly HashSet<string> SenzaOrdine = ["PerRS", "PerTipo"];
    static bool UgualiSenzaOrdine(JsonNode? a, JsonNode? b)
    {
        if (a is not JsonArray aa || b is not JsonArray ab) return Uguali(a, b);
        var x = aa.Select(n => n!.ToJsonString().Replace(".0}", "}")).OrderBy(t => t, StringComparer.Ordinal);
        var y = ab.Select(n => n!.ToJsonString().Replace(".0}", "}")).OrderBy(t => t, StringComparer.Ordinal);
        return x.SequenceEqual(y);
    }

    static string Differenza(JsonNode? a, JsonNode? b, string dove)
    {
        if (a is JsonObject oa && b is JsonObject ob)
            foreach (var k in oa.Select(p => p.Key).Union(ob.Select(p => p.Key)))
                if (!Uguali(oa[k], ob[k])) return Differenza(oa[k], ob[k], dove + "." + k);
        if (a is JsonArray aa && b is JsonArray ab)
        {
            for (int i = 0; i < Math.Min(aa.Count, ab.Count); i++)
                if (!Uguali(aa[i], ab[i])) return Differenza(aa[i], ab[i], dove + "[" + i + "]");
            if (aa.Count != ab.Count) return dove + $" (lunghezza {aa.Count} attesa, {ab.Count} ottenuta)";
        }
        return dove + "\natteso:   " + a?.ToJsonString() + "\nottenuto: " + b?.ToJsonString();
    }

    // PowerShell perde le liste vuote (diventano null) e gli oggetti non hanno sempre tutte le proprietà
    static bool Vuoto(JsonNode? n) => n is null || n is JsonArray { Count: 0 }
        || (n is JsonValue v && v.GetValueKind() == JsonValueKind.String && v.GetValue<string>() == "");
}
