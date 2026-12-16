namespace Diario.Core;

/// <summary>Il tratto di lavoro in corso: stesso programma, titolo e documento.</summary>
public sealed record Blocco(DateTime Inizio, DateTime Fine, string App, string Titolo, string Pratica);

/// <summary>Una lettura (ogni 5 secondi): programma, titolo, documento e secondi senza mouse e tastiera.</summary>
public sealed record Campione(DateTime Ora, string App, string Titolo, string Pratica, double InattivoSec);

/// <summary>Cosa fare del campione: "nulla", "chiudi" il blocco (alla Fine), "estendi" fino a Fine, "nuovo" blocco.</summary>
public sealed record Esito(string Azione, DateTime? Inizio = null, DateTime? Fine = null);

public static class Rilevazione
{
    static readonly string[] Ignora = ["LockApp", "LogonUI", "ScreenSaver"];

    /// <summary>Step-Rilevazione: decide cosa fare del campione rispetto al blocco in corso.</summary>
    public static Esito Passo(Blocco? corrente, Campione c, double sogliaSec, double tolleranzaSec = 30)
    {
        var fermo = c.InattivoSec >= sogliaSec || string.IsNullOrEmpty(c.App) || Ps.In(c.App, Ignora);
        if (fermo)
        {
            if (corrente is null) return new Esito("nulla");
            var fine = c.Ora.AddSeconds(-c.InattivoSec);
            if (fine > corrente.Fine) fine = corrente.Fine;
            if (fine < corrente.Inizio) fine = corrente.Inizio;
            return new Esito("chiudi", Fine: fine);
        }
        if (corrente is not null)
        {
            var gap = (c.Ora - corrente.Fine).TotalSeconds;
            var stessoGiorno = c.Ora.Date == corrente.Inizio.Date;
            if (gap <= tolleranzaSec && stessoGiorno && Ps.Eq(corrente.App, c.App) && Ps.Eq(corrente.Titolo, c.Titolo) && Ps.Eq(corrente.Pratica, c.Pratica))
                return new Esito("estendi", Fine: c.Ora);
            var inizio = c.Ora;
            if (gap <= tolleranzaSec && gap >= 0 && corrente.Fine.Date == c.Ora.Date) inizio = corrente.Fine;
            return new Esito("nuovo", inizio, c.Ora);
        }
        return new Esito("nuovo", c.Ora, c.Ora);
    }
}
