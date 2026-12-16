namespace Diario.Core;

/// <summary>
/// Invoke-Campione: a ogni lettura (ogni 10 secondi) allunga o apre i segmenti del giorno e trova le assenze.
/// Le parti di Windows (documento aperto, lettura dello schermo, scheda della pausa) arrivano come funzioni.
/// </summary>
public sealed class Campionatore(DateTime giorno, List<Segmento> segmenti)
{
    public const string NomeProprio = "SAFETIA Diario del giorno";
    static readonly string[] SenzaOcr = ["Assistente", "LockApp", "LogonUI", "explorer", "WINWORD", "EXCEL", "POWERPNT", ""];

    public DateTime Giorno { get; private set; } = giorno.Date;
    public List<Segmento> Segmenti { get; private set; } = segmenti;
    public Segmento? Corrente { get; private set; }
    public bool Attivo => Corrente is not null;
    public bool Monitoraggio { get; set; } = true;
    /// <summary>Scheda "cosa hai fatto?" aperta sopra l'orologio: intanto non si contano assenze.</summary>
    public bool SchedaPausaAperta { get; set; }
    public double SogliaSec { get; set; } = 300;

    public Func<string, string, long, (string Percorso, string Cliente)> Risolvi { get; set; } = (_, _, _) => ("", "");
    public Action<string, long> ChiediOcr { get; set; } = (_, _) => { };
    public Action<DateTime, DateTime> Pausa { get; set; } = (_, _) => { };
    /// <summary>Mezzanotte: riceve il giorno chiuso (i suoi segmenti sono ancora in Segmenti) e il nuovo; rende i segmenti del nuovo.</summary>
    public Func<DateTime, DateTime, List<Segmento>> NuovoGiorno { get; set; } = (_, _) => [];

    DateTime? inattivoDa, ultimoCampione, ultimoOcr;
    readonly Dictionary<string, string> docLetti = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, string> clientiSchermo = new(StringComparer.OrdinalIgnoreCase);
    public IReadOnlyDictionary<string, string> ClientiSchermo => clientiSchermo;
    readonly HashSet<string> ocrChieste = new(StringComparer.OrdinalIgnoreCase);

    public void Sospendi(bool attivo)
    {
        Monitoraggio = attivo;
        inattivoDa = null;
        if (!attivo) Corrente = null;
    }

    /// <summary>Chiude il segmento in corso (chiusura del programma, nuovo giorno di lavoro, reset).</summary>
    public void Interrompi() => Corrente = null;

    public void Ricomincia(DateTime giorno, List<Segmento> segmenti)
    {
        Giorno = giorno.Date; Segmenti = segmenti; Corrente = null; inattivoDa = null; ultimoCampione = null;
    }

    public void Campione(DateTime ora, double idleSec, string app, string titolo, long hwnd)
    {
        ora = ora.AddMilliseconds(-ora.Millisecond);
        if (ora.Date != Giorno)
        {
            Corrente = null;
            var vecchio = Giorno;
            Giorno = ora.Date;
            Segmenti = NuovoGiorno(vecchio, Giorno);
            inattivoDa = null;
        }
        // salto tra due campioni (PC sospeso o in ibernazione): il tempo mancante è assenza
        if (ultimoCampione is DateTime u && (ora - u).TotalSeconds > 60)
        {
            Corrente = null;
            inattivoDa ??= u;
        }
        ultimoCampione = ora;
        if (!Monitoraggio) return;

        if (titolo.Length > 250) titolo = titolo[..250];
        if (string.Equals(app, NomeProprio, StringComparison.OrdinalIgnoreCase)) app = "Assistente";
        var bloccato = Ps.In(app, "LockApp", "LogonUI");

        if (SchedaPausaAperta) inattivoDa = null;
        else if (idleSec >= SogliaSec || bloccato) inattivoDa ??= ora.AddSeconds(-idleSec);
        else if (inattivoDa is DateTime da)
        {
            var fineP = ora.AddSeconds(-idleSec);
            var durP = (fineP - da).TotalSeconds;
            if (durP >= SogliaSec && durP <= 4 * 3600 && da.Date == ora.Date) Pausa(da, fineP);
            inattivoDa = null;
        }

        var sc = Corrente;
        var cor = sc is null ? null : new Blocco(sc.Inizio, sc.Fine, sc.App, sc.Titolo, "");
        var es = Rilevazione.Passo(cor, new Campione(ora, app, titolo, "", bloccato ? SogliaSec : idleSec), SogliaSec);
        switch (es.Azione)
        {
            case "estendi":
                sc!.Fine = es.Fine!.Value;
                if (!Ps.Si(sc.Cliente) && (sc.Fine - sc.Inizio).TotalSeconds >= 15 && Ps.Si(sc.Titolo) && !Ps.In(sc.App, SenzaOcr))
                {
                    var ch = sc.App + "|" + sc.Titolo;
                    if (clientiSchermo.TryGetValue(ch, out var cl)) sc.Cliente = cl;
                    else if ((ultimoOcr is null || (ora - ultimoOcr.Value).TotalSeconds >= 60) && ocrChieste.Add(ch))
                    {
                        ChiediOcr(ch, hwnd);
                        ultimoOcr = ora;
                    }
                }
                break;
            case "chiudi":
                sc!.Fine = es.Fine!.Value;
                Corrente = null;
                break;
            case "nuovo":
                var chiave = app + "|" + titolo;
                string perc, cli = "";
                // documento letto una sola volta per finestra (le letture da Word/Excel sono lente)
                if (!docLetti.TryGetValue(chiave, out perc!))
                {
                    try { (perc, cli) = Risolvi(app, titolo, hwnd); } catch { perc = ""; }
                    if (docLetti.Count >= 2000) docLetti.Clear();
                    docLetti[chiave] = perc;
                }
                if (Ps.Si(cli)) clientiSchermo[chiave] = cli;
                else if (clientiSchermo.TryGetValue(chiave, out var c2)) cli = c2;
                var n = new Segmento { Inizio = es.Inizio!.Value, Fine = es.Fine!.Value, App = app, Titolo = titolo, Percorso = perc, Cliente = cli };
                Segmenti.Add(n);
                Corrente = n;
                break;
        }
    }

    /// <summary>Receive-OcrRisultati: cliente letto dallo schermo per la finestra (chiave "App|Titolo").</summary>
    public void ClienteLetto(string chiave, string cliente)
    {
        if (!Ps.Si(cliente)) return;
        clientiSchermo[chiave] = cliente;
        foreach (var s in Segmenti)
            if (!Ps.Si(s.Cliente) && string.Equals(s.App + "|" + s.Titolo, chiave, StringComparison.OrdinalIgnoreCase)) s.Cliente = cliente;
    }
}
