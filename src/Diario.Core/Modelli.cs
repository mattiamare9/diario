namespace Diario.Core;

/// <summary>Coppia parola → valore delle regole (regole_attivita.csv, regole_ragioni_sociali.csv, apprese, ore da preventivo).</summary>
public sealed record Regola(string Parola, string Valore);

/// <summary>Intervallo di tempo (tempi tolti dall'operatore).</summary>
public sealed record Intervallo(DateTime Inizio, DateTime Fine);

/// <summary>Un tratto rilevato al PC (segmenti.csv).</summary>
public sealed class Segmento
{
    public DateTime Inizio { get; set; }
    public DateTime Fine { get; set; }
    public string App { get; set; } = "";
    public string Titolo { get; set; } = "";
    public string Percorso { get; set; } = "";
    public string Cliente { get; set; } = "";
}

/// <summary>Una riga del report; le righe dell'operatore (righe_operatore.csv) hanno la stessa forma.</summary>
public sealed class Riga
{
    public string Id { get; set; } = "";
    public DateTime Inizio { get; set; }
    public DateTime Fine { get; set; }
    public string RS { get; set; } = "";
    public string Attivita { get; set; } = "";
    public string Documenti { get; set; } = "";
    public string Tipo { get; set; } = "";
    public string Modificato { get; set; } = "";
    public string Percorsi { get; set; } = "";
    public string Rilevato { get; set; } = "";
    public string Capo { get; set; } = "";
    public string Priorita { get; set; } = "";
    public string Piano { get; set; } = "";
    public string Approvata { get; set; } = "";
    public string Luogo { get; set; } = "";

    public double Secondi() => (Fine - Inizio).TotalSeconds;
    public Riga Copia() => (Riga)MemberwiseClone();
}

/// <summary>Attività pianificata (attivita_pianificate.csv).</summary>
public sealed class Piano
{
    public string Id { get; set; } = "";
    public string Priorita { get; set; } = "";
    public string RS { get; set; } = "";
    public string Attivita { get; set; } = "";
    public string Presunto { get; set; } = "";
    public string Stato { get; set; } = "";
    public string Tipo { get; set; } = "";
}

/// <summary>Attività pianificata con consuntivo e orari calcolati dalle righe collegate.</summary>
public sealed record PianoCalcolato(string Id, string Priorita, string RS, string Attivita, string Tipo, int Presunto,
    double Consuntivo, DateTime? Inizio, DateTime? Fine, int Righe, string Stato);

/// <summary>Esito dell'interpretazione di finestra e documento.</summary>
public sealed record Interpretato(string RS, string Etichetta, string Documento, string Attivita, string Chiave, string Categoria);

/// <summary>Segmento interpretato, pronto per l'unione in attività.</summary>
public sealed record SegmentoInterpretato(DateTime Inizio, DateTime Fine, string RS, string Attivita, string Chiave,
    string Percorso, string Rilevato, string Categoria);

/// <summary>Attività automatica: segmenti vicini uniti (Merge-Segmenti).</summary>
public sealed class Attivita
{
    public DateTime Inizio { get; set; }
    public DateTime Fine { get; set; }
    public string RS { get; init; } = "";
    public string Nome { get; init; } = "";
    public string Chiave { get; init; } = "";
    public string Categoria { get; init; } = "";
    /// <summary>Percorsi dei documenti, in ordine di comparsa, senza doppioni (maiuscole ignorate).</summary>
    public List<string> Percorsi { get; } = [];
    public List<string> Rilevati { get; } = [];

    public void AggiungiPercorso(string p)
    {
        if (!Percorsi.Contains(p, StringComparer.OrdinalIgnoreCase)) Percorsi.Add(p);
    }
}

/// <summary>Report del giorno con i totali (secondi).</summary>
public sealed class ReportGiorno
{
    public List<Riga> Righe { get; set; } = [];
    public DateTime? Inizio { get; init; }
    public DateTime? Fine { get; init; }
    public double Totale { get; init; }
    public double Lavoro { get; init; }
    public double Pausa { get; init; }
    public double Telefonate { get; init; }
    public int NTelefonate { get; init; }
}

public sealed record Riepilogo(string Chiave, double Secondi);

public sealed record Ripartizione(double Lavoro, double Cliente, double Safetia, double PercCliente, double PercSafetia);

public sealed record DaVerificare(string Id, string Motivo, DateTime Inizio, DateTime Fine, string Attivita);

public sealed record Appuntamento(DateTime Inizio, DateTime Fine, string Oggetto, string Corpo);

public sealed record VoceOrdinata(string Tipo, string Id, object Oggetto);
