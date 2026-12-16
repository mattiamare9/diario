using System.Globalization;

namespace Diario.Core;

/// <summary>I dati di un giorno: segmenti rilevati, righe dell'operatore, tempi tolti, attività pianificate.</summary>
public sealed class DatiGiorno(DateTime data, List<Segmento> segmenti, List<Riga> manuali, List<Intervallo> esclusioni, List<Piano> piani)
{
    public DateTime Data { get; } = data;
    public List<Segmento> Segmenti { get; set; } = segmenti;
    public List<Riga> Manuali { get; set; } = manuali;
    public List<Intervallo> Esclusioni { get; } = esclusioni;
    public List<Piano> Piani { get; } = piani;
}

/// <summary>Regole caricate dalla cartella dati.</summary>
public sealed record Regole(List<Regola> Attivita, List<Regola> RagioniSociali, List<Regola> Apprese, List<string> Radici);

public sealed record AziendaScritta(string Nome, string Ultimo);

/// <summary>
/// La cartella dati (%LOCALAPPDATA%\SAFETIA\AssistenteAttivita), con gli stessi file dello script:
/// giorni\yyyy-MM-dd\segmenti.csv, righe_operatore.csv, tempi_tolti.csv, attivita_pianificate.csv, riepilogo_ragioni_sociali.csv.
/// </summary>
public sealed class Archivio(string dataDir, Action<string>? log = null)
{
    public static readonly string[] ColSeg = ["Inizio", "Fine", "App", "Titolo", "Percorso", "Cliente"];
    public static readonly string[] ColMan = ["Id", "Inizio", "Fine", "RS", "Attivita", "Documenti", "Tipo", "Percorsi", "Capo", "Priorita", "Piano", "Approvata", "Luogo"];
    public static readonly string[] ColPiano = ["Id", "Priorita", "RS", "Attivita", "Presunto", "Stato", "Tipo"];
    public static readonly string[] ColEsc = ["Inizio", "Fine"];
    static readonly string[] ColRegola = ["Parola", "Valore"];
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    public string DataDir { get; } = dataDir;
    public string GiorniDir => Path.Combine(DataDir, "giorni");
    public string FileImpostazioni => Path.Combine(DataDir, "impostazioni.json");
    string F(string nome) => Path.Combine(DataDir, nome);
    /// <summary>File della cartella dati (log_invii.csv, conferme_lettura.csv, registro_esportazioni.csv...).</summary>
    public string Percorso(string nome) => F(nome);
    public List<Dictionary<string, string>> Tabella(string nome, string[] col) => Csv.Leggi(F(nome), col, log);
    public void SalvaTabella(string nome, string[] col, IEnumerable<IReadOnlyDictionary<string, string>> righe) =>
        Csv.Scrivi(F(nome), col, righe.Select(r => col.Select(c => r.TryGetValue(c, out var v) ? v : "").ToArray()));
    public List<Regola> TabellaRegole(string nome) => LeggiRegole(nome);
    public void SalvaRegole(string nome, IEnumerable<Regola> l) => ScriviRegole(nome, l);

    public string CartellaGiorno(DateTime d) => Path.Combine(GiorniDir, d.ToString("yyyy-MM-dd", Inv));
    string FG(DateTime d, string nome) => Path.Combine(CartellaGiorno(d), nome);

    // ---- lettura tipizzata: una riga illeggibile viene saltata (come Read-Tabella) ----
    List<T> Leggi<T>(string file, string[] col, Func<Dictionary<string, string>, T> crea)
    {
        var out_ = new List<T>();
        var righe = Csv.Leggi(file, col);
        for (int i = 0; i < righe.Count; i++)
        {
            try { out_.Add(crea(righe[i])); }
            catch (FormatException) { log?.Invoke($"Riga non leggibile in {file} (riga {i + 2})"); }
        }
        return out_;
    }

    public List<Segmento> LeggiSegmenti(DateTime d) => Leggi(FG(d, "segmenti.csv"), ColSeg, r => new Segmento
    {
        Inizio = Csv.Data(r["Inizio"]), Fine = Csv.Data(r["Fine"]), App = r["App"], Titolo = r["Titolo"], Percorso = r["Percorso"], Cliente = r["Cliente"],
    });

    public void SalvaSegmenti(DateTime d, IEnumerable<Segmento> s) =>
        Csv.Scrivi(FG(d, "segmenti.csv"), ColSeg, s.Select(x => new[] { Csv.Data(x.Inizio), Csv.Data(x.Fine), x.App, x.Titolo, x.Percorso, x.Cliente }));

    /// <summary>Per oggi si passa l'elenco vivo dei segmenti (non riletto dal disco), come Get-DatiGiorno.</summary>
    public DatiGiorno Leggi(DateTime d, List<Segmento>? segmentiVivi = null) => new(d.Date,
        segmentiVivi ?? LeggiSegmenti(d),
        Leggi(FG(d, "righe_operatore.csv"), ColMan, r => new Riga
        {
            Id = r["Id"], Inizio = Csv.Data(r["Inizio"]), Fine = Csv.Data(r["Fine"]), RS = r["RS"], Attivita = r["Attivita"], Documenti = r["Documenti"],
            Tipo = r["Tipo"], Percorsi = r["Percorsi"], Capo = r["Capo"], Priorita = r["Priorita"], Piano = r["Piano"], Approvata = r["Approvata"], Luogo = r["Luogo"],
        }),
        Leggi(FG(d, "tempi_tolti.csv"), ColEsc, r => new Intervallo(Csv.Data(r["Inizio"]), Csv.Data(r["Fine"]))),
        Leggi(FG(d, "attivita_pianificate.csv"), ColPiano, r => new Piano
        {
            Id = r["Id"], Priorita = r["Priorita"], RS = r["RS"], Attivita = r["Attivita"], Presunto = r["Presunto"], Stato = r["Stato"], Tipo = r["Tipo"],
        }));

    public void SalvaOperatore(DatiGiorno d)
    {
        Csv.Scrivi(FG(d.Data, "righe_operatore.csv"), ColMan, d.Manuali.Select(m => new[]
            { m.Id, Csv.Data(m.Inizio), Csv.Data(m.Fine), m.RS, m.Attivita, m.Documenti, m.Tipo, m.Percorsi, m.Capo, m.Priorita, m.Piano, m.Approvata, m.Luogo }));
        Csv.Scrivi(FG(d.Data, "tempi_tolti.csv"), ColEsc, d.Esclusioni.Select(e => new[] { Csv.Data(e.Inizio), Csv.Data(e.Fine) }));
        Csv.Scrivi(FG(d.Data, "attivita_pianificate.csv"), ColPiano, d.Piani.Select(p => new[] { p.Id, p.Priorita, p.RS, p.Attivita, p.Presunto, p.Stato, p.Tipo }));
    }

    /// <summary>Ore per ragione sociale del giorno, conservate per le ore effettuate nel tempo.</summary>
    public void SalvaRiepilogoRS(DateTime d, ReportGiorno rep) =>
        Csv.Scrivi(FG(d, "riepilogo_ragioni_sociali.csv"), ["RS", "Secondi"],
            Report.RiepilogoPer(rep.Righe, r => r.RS, "").Where(r => Ps.Si(r.Chiave))
                  .Select(r => new[] { r.Chiave, ((int)Math.Round(r.Secondi)).ToString(Inv) }));

    /// <summary>Secondi per ragione sociale (chiave in minuscolo) di tutti i giorni fino a finoA compreso, archivi inclusi.
    /// calcola: report di un giorno, usato solo se il riepilogo manca.</summary>
    public Dictionary<string, double> OreEffettuate(DateTime finoA, Func<DateTime, ReportGiorno> calcola)
    {
        var h = new Dictionary<string, double>();
        if (!Directory.Exists(GiorniDir)) return h;
        foreach (var d in new DirectoryInfo(GiorniDir).GetDirectories())
        {
            if (!DateTime.TryParseExact(d.Name, "yyyy-MM-dd", Inv, DateTimeStyles.None, out var g) || g > finoA.Date) continue;
            var f = Path.Combine(d.FullName, "riepilogo_ragioni_sociali.csv");
            if (!File.Exists(f) && File.Exists(Path.Combine(d.FullName, "segmenti.csv")))
            {
                try { SalvaRiepilogoRS(g, calcola(g)); } catch (Exception e) { log?.Invoke("Riepilogo " + d.Name + ": " + e.Message); }
            }
            var files = d.GetDirectories("archiviato_*").Select(x => Path.Combine(x.FullName, "riepilogo_ragioni_sociali.csv")).Prepend(f);
            foreach (var ff in files.Where(File.Exists))
                foreach (var r in Csv.Leggi(ff, ["RS", "Secondi"]))
                {
                    var k = r["RS"].ToLower();
                    h[k] = h.GetValueOrDefault(k) + (double.TryParse(r["Secondi"], NumberStyles.Float, Inv, out var s) ? s : 0);
                }
        }
        return h;
    }

    /// <summary>"" per la prima giornata di lavoro della data, poi "1", "2"... dopo ogni "nuovo giorno di lavoro".</summary>
    public string Sessione(DateTime d)
    {
        var c = CartellaGiorno(d);
        if (!Directory.Exists(c)) return "";
        var n = Directory.GetDirectories(c, "archiviato_*").Length;
        return n > 0 ? n.ToString(Inv) : "";
    }

    public bool DatiPresenti(DateTime d, DateTime oggi, int segmentiVivi)
    {
        if (d.Date == oggi.Date && segmentiVivi > 0) return true;
        return new[] { "segmenti.csv", "righe_operatore.csv" }.Select(n => FG(d, n)).Any(p => File.Exists(p) && new FileInfo(p).Length > 120);
    }

    /// <summary>Ultimo giorno con attività ancora nel report: oggi se ne ha, altrimenti il precedente più recente.</summary>
    public DateTime? GiornoDaChiudere(DateTime oggi, int segmentiVivi)
    {
        if (DatiPresenti(oggi, oggi, segmentiVivi)) return oggi.Date;
        if (!Directory.Exists(GiorniDir)) return null;
        foreach (var d in new DirectoryInfo(GiorniDir).GetDirectories().OrderByDescending(x => x.Name, StringComparer.Ordinal))
        {
            if (!DateTime.TryParseExact(d.Name, "yyyy-MM-dd", Inv, DateTimeStyles.None, out var g) || g >= oggi.Date) continue;
            return DatiPresenti(g, oggi, 0) ? g : null;
        }
        return null;
    }

    static readonly string[] FileArchiviati = ["segmenti.csv", "righe_operatore.csv", "tempi_tolti.csv", "riepilogo_ragioni_sociali.csv"];

    /// <summary>"Nuovo giorno di lavoro": le attività già inviate escono dal report e restano in archiviato_HH-mm-ss.</summary>
    public string Archivia(DateTime d, DateTime ora) => Sposta(d, "archiviato_" + ora.ToString("HH-mm-ss", Inv), FileArchiviati);

    /// <summary>Reset: i file del giorno escono dal programma (copia in eliminato_..., non conteggiata).</summary>
    public string Reset(DateTime d, DateTime ora) =>
        Sposta(d, "eliminato_" + ora.ToString("yyyy-MM-dd_HH-mm-ss", Inv), [.. FileArchiviati, "attivita_pianificate.csv"]);

    string Sposta(DateTime d, string sotto, string[] nomi)
    {
        var dest = Path.Combine(CartellaGiorno(d), sotto);
        Directory.CreateDirectory(dest);
        foreach (var n in nomi)
            if (File.Exists(FG(d, n))) File.Move(FG(d, n), Path.Combine(dest, n));
        return dest;
    }

    // ---- aziende scritte dall'operatore (suggerimenti) ----
    List<AziendaScritta>? aziende;
    public List<AziendaScritta> Aziende() => aziende ??= Leggi(F("aziende_scritte.csv"), ["Nome", "Ultimo"], r => new AziendaScritta(r["Nome"], r["Ultimo"]));

    public void AggiungiAzienda(string nome, DateTime oggi)
    {
        var n = (nome ?? "").Trim();
        if (n.Length < 2 || Ps.Match(n, "^(?i)safetia$")) return;
        var l = Aziende();
        var i = l.FindIndex(x => Ps.Eq(x.Nome, n));
        var giorno = oggi.ToString("yyyy-MM-dd", Inv);
        if (i >= 0) l[i] = l[i] with { Ultimo = giorno }; else l.Add(new AziendaScritta(n, giorno));
        Csv.Scrivi(F("aziende_scritte.csv"), ["Nome", "Ultimo"], l.Select(x => new[] { x.Nome, x.Ultimo }));
    }

    // ---- regole ----
    List<Regola> LeggiRegole(string nome) => Leggi(F(nome), ColRegola, r => new Regola(r["Parola"], r["Valore"]));
    void ScriviRegole(string nome, IEnumerable<Regola> l) => Csv.Scrivi(F(nome), ColRegola, l.Select(r => new[] { r.Parola, r.Valore }));

    /// <summary>Import-Regole: crea le regole predefinite al primo avvio; con VersioneRegole &lt; 5 aggiunge le nuove senza toccare quelle dell'operatore.</summary>
    public Regole CaricaRegole(Impostazioni imp)
    {
        if (!File.Exists(F("regole_attivita.csv"))) ScriviRegole("regole_attivita.csv", Interprete.RegoleAttivitaPredefinite);
        var att = LeggiRegole("regole_attivita.csv");
        if (imp.VersioneRegole < 5)
        {
            foreach (var d in Interprete.RegoleAttivitaPredefinite)
                if (!att.Any(r => string.Equals(r.Parola, d.Parola, StringComparison.OrdinalIgnoreCase))) att.Add(d);
            ScriviRegole("regole_attivita.csv", att);
            imp.VersioneRegole = 5;
            imp.Salva(FileImpostazioni);
        }
        var radici = imp.RadiciClienti.Split(';').Select(x => x.Trim()).Where(x => x != "").ToList();
        return new Regole(att, LeggiRegole("regole_ragioni_sociali.csv"), LeggiRegole("ragioni_sociali_apprese.csv"), radici);
    }

    /// <summary>Impara: cartella del documento → ragione sociale scritta dall'operatore.</summary>
    public void AggiungiAppresa(Regole r, string percorsi, string rs)
    {
        if (!Ps.Si(percorsi) || !Ps.Si(rs)) return;
        var cambiato = false;
        foreach (var p in percorsi.Split('|'))
        {
            if (p == "") continue;
            var cart = p[..Math.Max(0, p.LastIndexOf('\\'))];
            if (cart == "") continue;
            var i = r.Apprese.FindIndex(a => a.Parola == cart);
            if (i >= 0) r.Apprese[i] = r.Apprese[i] with { Valore = rs }; else r.Apprese.Add(new Regola(cart, rs));
            cambiato = true;
        }
        if (cambiato) ScriviRegole("ragioni_sociali_apprese.csv", r.Apprese);
    }

    /// <summary>Ore da preventivo per ragione sociale (chiave in minuscolo).</summary>
    public Dictionary<string, double> OrePreventivo()
    {
        var h = new Dictionary<string, double>();
        foreach (var r in LeggiRegole("ore_da_preventivo.csv"))
            if (Testo.NumeroIt(r.Valore) is double n) h[r.Parola.Trim().ToLower()] = n;
        return h;
    }
}
