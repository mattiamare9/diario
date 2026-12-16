namespace Diario.Core;

public sealed record Categoria(string Gruppo, string Icona, string Nome);

/// <summary>Tipi di attività (tasti con icona), modulo DR-GC15 rev.04.</summary>
public static class Catalogo
{
    static string E(int c) => char.ConvertFromUtf32(c);

    public static readonly IReadOnlyList<Categoria> Categorie = new (string, int, string)[]
    {
        ("Tecnico e commesse", 0x1F6A8, "Verifica attività urgenti"), ("Tecnico e commesse", 0x1F50D, "Sopralluogo dal cliente"),
        ("Tecnico e commesse", 0x1F4DD, "Stesura documenti e invio per e-mail"), ("Tecnico e commesse", 0x1F4D1, "Analisi documenti e schemi del cliente"),
        ("Tecnico e commesse", 0x1F4E6, "Consegna dal cliente"), ("Tecnico e commesse", 0x1F91D, "Ricevimento clienti"),
        ("Tecnico e commesse", 0x1F4DA, "Ricerca e studio della normativa"), ("Tecnico e commesse", 0x1F4CA, "Creazione slide"),
        ("Tecnico e commesse", 0x1F4B6, "Preventivi e offerte"), ("Tecnico e commesse", 0x1F4CB, "Gestione commesse e pianificazione"),
        ("Tecnico e commesse", 0x1F525, "Prova di emergenza"), ("Tecnico e commesse", 0x1F697, "Trasferta"), ("Tecnico e commesse", 0x26A0, "Emergenze / problemi / imprevisti"),
        ("Formazione", 0x1F464, "Ricerca docente"), ("Formazione", 0x1F4C5, "Organizzazione pre-corso"), ("Formazione", 0x1F393, "Docenza"),
        ("Formazione", 0x1F465, "Tutoraggio"), ("Formazione", 0x2705, "Organizzazione post-corso"), ("Formazione", 0x1F5A8, "Attestati e scansioni"),
        ("Formazione", 0x1F5C2, "Gestionale e anagrafiche"), ("Formazione", 0x1F4E3, "Marketing - social - vendite"),
        ("Formazione", 0x1F4D6, "Formazione e aggiornamento personale"),
        ("Comunicazione", 0x1F4AC, "Gestione e-mail / WhatsApp / Teams"), ("Comunicazione", 0x1F4DE, "Telefonata fatta"),
        ("Comunicazione", 0x1F4F2, "Telefonata ricevuta"), ("Comunicazione", 0x1F4F9, "Riunione / call"),
        ("Comunicazione", 0x1F4E5, "Mail ricevute (lettura)"), ("Comunicazione", 0x1F4E4, "Mail inviate"), ("Comunicazione", 0x1F5E3, "Coordinamento interno"),
        ("Altro", 0x1F3DB, "Pratiche amministrative e bandi"), ("Altro", 0x1F4BB, "Sviluppo strumenti interni"),
        ("Altro", 0x1F5D3, "Pianificazione di domani"), ("Altro", 0x23F8, "Interrotto"), ("Altro", 0x2615, "Pausa"), ("Altro", 0x1F3D6, "Assenza / permesso"), ("Altro", 0x1F4CC, "Varie"),
    }.Select(c => new Categoria(c.Item1, E(c.Item2), c.Item3)).ToList();

    public static string IconaTipo(string nome) =>
        Categorie.FirstOrDefault(c => Ps.Eq(c.Nome, nome))?.Icona ?? E(0x1F9E9);

    /// <summary>Pausa e assenza non sono tempo di lavoro.</summary>
    public static bool NonLavoro(string? tipo) => Ps.In(tipo, "Pausa", "Assenza / permesso");
}
