using Diario.Core;

namespace Diario;

/// <summary>Il Diario che lavora in sottofondo: rilevazione ogni 10 secondi, salvataggio ogni minuto, assenze in coda.</summary>
sealed class Motore : IDisposable
{
    public Archivio Archivio { get; }
    public Impostazioni Imp { get; }
    public Regole Regole { get; private set; }
    public Campionatore C { get; }
    /// <summary>Assenze da chiedere all'operatore (Add-PausaInCoda).</summary>
    public CodaAssenze Assenze { get; } = new();
    public event Action? Cambiato;
    /// <summary>Righe dell'operatore salvate per un giorno (il report aperto su quel giorno si ridisegna).</summary>
    public event Action<DateTime>? RigheCambiate;
    /// <summary>Report aperto: il giorno e i dati in vista (per non rileggere e per i suggerimenti).</summary>
    public Vista? VistaAperta { get; set; }

    readonly LetturaSchermo schermo = new();
    readonly System.Windows.Forms.Timer tCampione = new() { Interval = 10_000 }, tSalva = new() { Interval = 60_000 };
    int errori;

    public Motore()
    {
        Directory.CreateDirectory(App.DataDir);
        Archivio = new Archivio(App.DataDir, App.Log);
        Imp = Impostazioni.Leggi(Archivio.FileImpostazioni, App.Log);
        Regole = Archivio.CaricaRegole(Imp);
        var oggi = DateTime.Today;
        C = new Campionatore(oggi, Archivio.LeggiSegmenti(oggi)) { SogliaSec = Imp.SogliaMin * 60 };
        C.Risolvi = Documenti.Risolvi;
        C.ChiediOcr = (k, h) => { if (Imp.LeggiSchermo) schermo.Chiedi(k, h, C.ClienteLetto); };
        C.Pausa = (a, b) => { if (Assenze.Aggiungi(a, b) && Assenze.InCorso is { } p) PannelliAttivita.AggiornaTestoPausa(p); };
        C.NuovoGiorno = (vecchio, nuovo) =>
        {
            try { Archivio.SalvaSegmenti(vecchio, C.Segmenti); } catch (Exception e) { App.Log("Chiusura giorno: " + e.Message); }
            return Archivio.LeggiSegmenti(nuovo);
        };
        tCampione.Tick += (_, _) => Campione();
        tSalva.Tick += (_, _) => Salva();
        tCampione.Start(); tSalva.Start();
    }

    void Campione()
    {
        try
        {
            var (titolo, app, hwnd) = Win32.PrimoPiano();
            C.Campione(DateTime.Now, Win32.IdleSec(), app, titolo, hwnd);
            errori = 0;
            Cambiato?.Invoke();
        }
        catch (Exception e) { if (++errori <= 3) App.Log("Rilevazione: " + e.Message); }
    }

    public void Salva()
    {
        try { Archivio.SalvaSegmenti(C.Giorno, C.Segmenti); } catch (Exception e) { App.Log("Salvataggio automatico: " + e.Message); }
    }

    Interprete? interp;
    readonly Dictionary<string, (DateTime? Data, DateTime Letto)> modifiche = [];

    /// <summary>Import-Regole: dopo l'editor delle regole o le cartelle clienti.</summary>
    public void RicaricaRegole() { Regole = Archivio.CaricaRegole(Imp); interp = null; }
    public void AzzeraInterpretazioni() => interp = null;

    /// <summary>Dati di un giorno: per oggi i segmenti sono quelli vivi della rilevazione.</summary>
    public DatiGiorno Dati(DateTime d) => Archivio.Leggi(d.Date, d.Date == C.Giorno ? C.Segmenti : null);

    /// <summary>Get-ReportDaDati.</summary>
    public ReportGiorno CalcolaReport(DatiGiorno d)
    {
        interp ??= new Interprete(Regole.Attivita, Regole.RagioniSociali, Regole.Apprese, Regole.Radici);
        interp.ClientiSchermo = C.ClientiSchermo;
        var auto = Report.UnisciSegmenti(d.Segmenti.Select(interp.Segmento).ToList());
        var rep = Report.Giorno(auto, d.Manuali, d.Esclusioni, LeggiModifica);
        var max = Imp.MaxRighe < 5 ? 20 : Imp.MaxRighe;
        rep.Righe = Report.Compatta(rep.Righe, max);
        return rep;
    }

    // data di modifica del file riletta al massimo ogni 60 secondi (i file in Dropbox sono lenti)
    DateTime? LeggiModifica(string p)
    {
        if (modifiche.TryGetValue(p, out var c) && (DateTime.Now - c.Letto).TotalSeconds < 60) return c.Data;
        DateTime? v = null;
        try { if (File.Exists(p)) v = File.GetLastWriteTime(p); } catch { }
        modifiche[p] = (v, DateTime.Now);
        return v;
    }

    public string NomeOperatore => Imp.NomeOperatore != "" ? Imp.NomeOperatore : Environment.UserName;

    /// <summary>Remove-DatiGiorno: i file del giorno escono dal programma (copia in "eliminato_...").</summary>
    public void Reset(DateTime d)
    {
        if (d.Date == C.Giorno) C.Ricomincia(C.Giorno, []);
        Archivio.Reset(d.Date, DateTime.Now);
        interp = null;
    }

    /// <summary>Move-GiornoInviato: le attività di oggi già inviate passano in archivio e si riparte da tabella vuota.</summary>
    public void NuovoGiornoDiLavoro(ReportGiorno? rep)
    {
        var d = C.Giorno;
        C.Interrompi(); Salva();
        if (rep is not null) try { Archivio.SalvaRiepilogoRS(d, rep); } catch { }
        var arch = Archivio.Archivia(d, DateTime.Now);
        C.Ricomincia(d, []);
        interp = null;
        App.Log("Nuovo giorno di lavoro: attività precedenti archiviate in " + arch);
    }

    public void SalvaImpostazioni()
    {
        try { Imp.Salva(Archivio.FileImpostazioni); } catch (Exception e) { App.Log("Impostazioni non salvate: " + e.Message); }
    }

    /// <summary>Get-AziendeSuggerite: aziende scritte, regole, apprese e ragioni sociali del report aperto.</summary>
    public List<string> AziendeSuggerite()
    {
        var h = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var a in Archivio.Aziende()) h.Add(a.Nome);
        foreach (var r in Regole.RagioniSociali) h.Add(r.Valore);
        foreach (var r in Regole.Apprese) h.Add(r.Valore);
        if (VistaAperta is { } v) foreach (var r in v.Report.Righe) if (Ps.Si(r.RS) && !Ps.Match(r.RS, "^(?i)safetia$")) h.Add(r.RS);
        h.Remove("");
        return [.. h];
    }

    /// <summary>Add-RigaOperatoreGiorno: riga dalla palette o da una scheda.</summary>
    public void Registra(Riga riga)
    {
        var d = riga.Inizio.Date;
        var dati = VistaAperta is { } v && v.Dati.Data == d ? v.Dati : Archivio.Leggi(d);
        var err = Vista.Registra(dati, riga);
        if (err != "") { Sicuro.Info(err, MessageBoxIcon.Warning); return; }
        Archivio.SalvaOperatore(dati);
        App.Log("Registrata: " + riga.Tipo + " " + riga.Inizio.ToString("HH:mm") + "-" + riga.Fine.ToString("HH:mm"));
        RigheCambiate?.Invoke(d);
    }

    public void Sospendi(bool attivo)
    {
        C.Sospendi(attivo);
        if (!attivo) Salva();
        App.Log("Diario " + (attivo ? "avviato" : "sospeso"));
        Cambiato?.Invoke();
    }

    public void Dispose()
    {
        tCampione.Stop(); tSalva.Stop();
        C.Interrompi();
        Salva();
    }
}
