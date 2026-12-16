using System.Text.RegularExpressions;

namespace Diario.Core;

/// <summary>Controllo prima dell'invio: righe che probabilmente non sono lavoro per SAFETIA (restano dell'operatore).</summary>
public static class Controlli
{
    static readonly (string Re, string Motivo)[] Regole =
    [
        (@"(?i)\b(gmail|hotmail|libero\.it|libero mail|virgilio|yahoo|icloud|tiscali|alice\.it|tim\.it|email\.it|outlook\.com|live\.it|live\.com)\b", "Posta personale"),
        (@"(?i)\b(facebook|instagram|tiktok|twitter|threads|snapchat|pinterest|reddit|twitch)\b", "Social network (verificare se per lavoro)"),
        (@"(?i)\b(youtube|netflix|prime video|primevideo|disney\+|disneyplus|raiplay|mediaset infinity|spotify|dazn|now tv)\b", "Video, musica o streaming"),
        (@"(?i)\b(amazon|ebay|zalando|aliexpress|temu|shein|subito\.it|vinted|idealo|trovaprezzi)\b", "Acquisti online"),
        (@"(?i)(gazzetta dello sport|gazzetta\.it|corriere dello sport|tuttosport|calciomercato|sky sport|sportmediaset|fantacalcio)", "Sport e svago"),
        (@"(?i)\b(snai|sisal|lottomatica|bet365|eurobet|goldbet|scommess\w*|poker|casin[oò]|slot|gratta e vinci)\b", "Giochi e scommesse"),
        (@"(?i)\b(booking\.com|airbnb|tripadvisor|expedia|edreams|volagratis|skyscanner)\b", "Viaggi e vacanze"),
        (@"(?i)(home banking|intesa ?sanpaolo|unicredit|bancoposta|poste\.it|fineco|n26|hype|satispay|paypal|banca (mps|bper)|credem|isybank)", "Banca o pagamenti personali"),
        (@"(?i)(certificat\w* medic\w*|fascicolo sanitario|prenotazion\w* (visita|esame|cup)|\bcup\b.{0,20}prenot|referto|ricetta (medica|elettronica)|esenzion\w* ticket|malattia inps)", "Pratica personale di salute"),
        (@"(?i)(\b730\b|modello redditi|cedolino|busta paga|\bspid\b|\bcie\b.{0,10}(id|identit)|carta d.identit|passaporto|patente di guida|bollo auto|multa|pagopa)", "Pratica personale (documenti, tasse, stipendio)"),
        (@"(?i)\b(porn\w*|xxx|onlyfans|tinder|meetic|badoo|incontri)\b", "Contenuti non consoni"),
        (@"(?i)\b(immobiliare\.it|idealista|casa\.it|autoscout|automobile\.it|ricette|giallozafferano|meteo\.it|ilmeteo|oroscopo)\b", "Navigazione personale"),
    ];

    static readonly Dictionary<string, string> Cache = [];

    public static string TestoNonPertinente(string testo)
    {
        foreach (var (re, motivo) in Regole) if (Ps.Match(testo, re)) return motivo;
        // indirizzi di posta non aziendali nel titolo (es. webmail personale)
        foreach (Match m in Regex.Matches(testo, @"[\w.+-]+@([\w-]+\.)+[A-Za-z]{2,}"))
            if (!Ps.Match(m.Value, "(?i)safetia")) return "Posta con indirizzo non aziendale";
        return "";
    }

    /// <summary>Il motivo se la riga sembra estranea al lavoro per SAFETIA, altrimenti "".</summary>
    public static string NonPertinente(Riga? r)
    {
        if (r is null || Catalogo.NonLavoro(r.Tipo) || Ps.Eq(r.Approvata, "SI")) return "";
        var testo = string.Join(" | ", r.Attivita, r.RS, r.Documenti, Ps.Eq(r.Modificato, "SI") ? "" : r.Rilevato);
        lock (Cache)
        {
            if (Cache.TryGetValue(testo, out var c)) return c;
            var m = TestoNonPertinente(testo);
            if (Cache.Count > 5000) Cache.Clear();
            return Cache[testo] = m;
        }
    }

    public static List<DaVerificare> DaVerificare(IEnumerable<Riga> righe) =>
        righe.Select(r => (r, m: NonPertinente(r))).Where(x => x.m != "")
             .Select(x => new DaVerificare(x.r.Id, x.m, x.r.Inizio, x.r.Fine, x.r.Attivita)).ToList();
}
