using Diario.Core;

namespace Diario;

/// <summary>Il Diario che lavora in sottofondo: rilevazione ogni 10 secondi, salvataggio ogni minuto, assenze in coda.</summary>
sealed class Motore : IDisposable
{
    public Archivio Archivio { get; }
    public Impostazioni Imp { get; }
    public Regole Regole { get; }
    public Campionatore C { get; }
    /// <summary>Assenze da chiedere all'operatore (Add-PausaInCoda); la scheda arriva con le finestre.</summary>
    public Queue<Intervallo> CodaPause { get; } = new();
    public event Action? Cambiato;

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
        C.Pausa = (a, b) => CodaPause.Enqueue(new Intervallo(a, b));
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
