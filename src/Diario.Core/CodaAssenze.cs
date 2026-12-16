namespace Diario.Core;

/// <summary>Add-PausaInCoda / Get-PausaDaCoda: una sola domanda per assenza (pezzi a meno di 5 minuti uniti).</summary>
public sealed class CodaAssenze
{
    readonly Queue<Intervallo> q = new();
    /// <summary>Assenza mostrata nella scheda aperta (null se nessuna scheda).</summary>
    public Intervallo? InCorso { get; set; }
    public Intervallo? UltimaChiesta { get; set; }
    public int Count => q.Count;

    /// <summary>true se ha allungato l'assenza della scheda aperta.</summary>
    public bool Aggiungi(DateTime inizio, DateTime fine)
    {
        if (UltimaChiesta is { } u && inizio >= u.Inizio && fine <= u.Fine) return false;
        if (InCorso is { } c && (inizio - c.Fine).TotalMinutes <= 5)
        {
            InCorso = new Intervallo(inizio < c.Inizio ? inizio : c.Inizio, fine > c.Fine ? fine : c.Fine);
            return true;
        }
        q.Enqueue(new Intervallo(inizio, fine));
        return false;
    }

    public Intervallo Prendi()
    {
        var p = q.Dequeue();
        while (q.Count > 0 && (q.Peek().Inizio - p.Fine).TotalMinutes <= 5)
        {
            var x = q.Dequeue();
            p = new Intervallo(x.Inizio < p.Inizio ? x.Inizio : p.Inizio, x.Fine > p.Fine ? x.Fine : p.Fine);
        }
        return p;
    }
}
