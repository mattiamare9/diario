using System.Text.RegularExpressions;

namespace Diario.Core;

/// <summary>Interpretazione locale di programma, titolo e percorso: cliente, tipo di attività, documento. Solo regole, nessun servizio esterno.</summary>
public sealed class Interprete
{
    public static readonly IReadOnlyDictionary<string, string> CategorieApp = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
    {
        ["WINWORD"] = "Redazione documento Word", ["EXCEL"] = "Elaborazione foglio Excel", ["POWERPNT"] = "Preparazione presentazione",
        ["OUTLOOK"] = "Gestione e-mail", ["olk"] = "Gestione e-mail", ["Thunderbird"] = "Gestione e-mail",
        ["chrome"] = "Consultazione web", ["msedge"] = "Consultazione web", ["firefox"] = "Consultazione web", ["opera"] = "Consultazione web", ["brave"] = "Consultazione web",
        ["AcroRd32"] = "Lettura/revisione PDF", ["Acrobat"] = "Lettura/revisione PDF", ["FoxitPDFReader"] = "Lettura/revisione PDF", ["FoxitPDFEditor"] = "Lettura/revisione PDF", ["SumatraPDF"] = "Lettura/revisione PDF", ["PDFXEdit"] = "Lettura/revisione PDF",
        ["explorer"] = "Gestione file e cartelle", ["Dropbox"] = "Gestione file e cartelle",
        ["Teams"] = "Teams (chat o riunione)", ["ms-teams"] = "Teams (chat o riunione)", ["Zoom"] = "Riunione/corso online", ["g2mui"] = "Riunione/corso online", ["GoTo"] = "Riunione/corso online", ["GoToMeeting"] = "Riunione/corso online",
        ["acad"] = "Disegno CAD", ["DraftSight"] = "Disegno CAD", ["notepad"] = "Appunti", ["WhatsApp"] = "Gestione WhatsApp", ["Telegram"] = "Gestione messaggi",
        ["Assistente"] = "Assistente attività (report)",
    };

    public static readonly IReadOnlyList<Regola> RegoleAttivitaPredefinite = new (string, string)[]
    {
        ("DVR", "Redazione DVR"), ("POS", "Redazione POS"), ("PSC", "Redazione PSC"), ("DUVRI", "Redazione DUVRI"),
        ("PiMUS", "Redazione PiMUS"), ("fascicolo", "Fascicolo tecnico/dell'opera"), ("verbale", "Verbale"), ("sopralluog", "Sopralluogo e verbale"),
        ("offert", "Preparazione offerta"), ("preventiv", "Preparazione offerta"), ("fattur", "Amministrazione e fatture"),
        ("attestat", "Attestati di formazione"), ("registro", "Registro presenze"), ("corso", "Formazione/corsi"), ("dispens", "Materiale didattico"),
        ("slide", "Materiale didattico"), ("emergenz", "Piano di emergenza"), ("evacuazion", "Piano di emergenza"), ("rumore", "Valutazione rumore"),
        ("vibrazion", "Valutazione vibrazioni"), ("chimic", "Valutazione rischio chimico"), ("MMC", "Valutazione MMC"), ("movimentazion", "Valutazione MMC"),
        ("stress", "Valutazione stress lavoro-correlato"), ("incendi", "Prevenzione incendi"), ("antincendi", "Prevenzione incendi"), ("ATEX", "Valutazione ATEX"),
        ("HACCP", "Piano HACCP"), ("marcatura", "Sicurezza macchine e marcatura CE"), ("macchin", "Sicurezza macchine e marcatura CE"),
        ("nomin", "Nomine e deleghe"), ("procedur", "Procedura"), ("relazion", "Relazione tecnica"), ("ISO 45001", "Sistema di gestione"),
        ("eduplan", "Gestionale Eduplanweb"), ("eplanweb", "Gestionale Eduplanweb"), ("odoo", "Gestionale ODOO"),
        ("voucher", "Pratiche bandi e voucher"), ("MIMIT", "Pratiche bandi e voucher"), ("invitalia", "Pratiche bandi e voucher"), ("bando", "Pratiche bandi e voucher"),
        ("accreditament", "Pratiche di accreditamento"), ("anagrafic", "Gestione anagrafiche"), ("edizion", "Organizzazione corsi"), ("fabbisogno", "Analisi fabbisogno formativo"),
        ("planimetri", "Planimetrie di evacuazione"), ("prova di emergenza", "Prova di emergenza"), ("RLS", "Elezione e supporto RLS"), ("docent", "Gestione docenti"),
        ("scansion", "Attestati e scansioni"), ("webinar", "Corso in videoconferenza"), ("social", "Marketing - social"), ("facebook", "Marketing - social"),
        ("instagram", "Marketing - social"), ("linkedin", "Marketing - social"), ("sofia", "Portale S.O.F.I.A. formazione docenti"), ("videosorveglianz", "Istanza videosorveglianza"),
        ("INL", "Pratica Ispettorato del Lavoro"), ("ISO 42001", "Sistema di gestione"), ("CIVA", "Pratiche CIVA INAIL"), ("commess", "Gestione commesse"),
        ("DI.CO", "Dichiarazione di conformità impianti"), ("dichiarazione di conformit", "Dichiarazione di conformità impianti"), ("schem", "Analisi schemi impianti"),
        ("appunti", "Preparazione appunti"), ("template", "Modelli e strumenti interni"), ("riunion", "Riunione"), ("stima", "Stima tempi e costi"),
        ("scadut", "Comunicazione documenti scaduti"), ("consuntiv", "Consuntivo ore"), ("ricostruzione ore", "Consuntivo ore"), ("data certa", "Data certa documenti"),
        ("coordinament", "Coordinamento interno"), ("punto della situazione", "Coordinamento interno"), ("quesit", "Quesiti tecnici"), ("rifiut", "Gestione rifiuti"),
        ("SPISAL", "Rapporti con SPISAL"), ("ordine degli ingegneri", "Ordine degli Ingegneri"), ("ordine ingegneri", "Ordine degli Ingegneri"), ("CSE", "Coordinamento sicurezza (CSE)"),
    }.Select(r => new Regola(r.Item1, r.Item2)).ToList();

    const string Suff = @"(?:S\.?R\.?L\.?S?|S\.?P\.?A\.?|S\.?N\.?C\.?|S\.?A\.?S\.?|S\.?S\.?|SOC\.?\s*COOP\.?(?:\s*A\s*R\.?L\.?)?|COOPERATIVA|ONLUS|SOCIET[AÀ]\s+AGRICOLA|AZ(?:IENDA|\.)\s+AGRICOLA)";

    readonly IReadOnlyList<Regola> regoleAtt, regoleRS, apprese;
    readonly IReadOnlyList<string> radici;
    readonly Dictionary<string, Interpretato> cache = [];

    public Interprete(IReadOnlyList<Regola> regoleAtt, IReadOnlyList<Regola> regoleRS, IReadOnlyList<Regola> apprese, IReadOnlyList<string> radici)
    {
        this.regoleAtt = regoleAtt; this.regoleRS = regoleRS; this.apprese = apprese; this.radici = radici;
    }

    /// <summary>Clienti letti dallo schermo per "App|Titolo" (OCR), usati se il segmento non ne ha uno.</summary>
    public IReadOnlyDictionary<string, string>? ClientiSchermo { get; set; }

    /// <summary>Segmento rilevato → segmento interpretato (con cache, come Get-ReportDaDati).</summary>
    public SegmentoInterpretato Segmento(Segmento s)
    {
        var cli = s.Cliente;
        if (!Ps.Si(cli) && ClientiSchermo is not null) ClientiSchermo.TryGetValue(s.App + "|" + s.Titolo, out cli);
        cli ??= "";
        var k = s.App + '\u001f' + s.Titolo + '\u001f' + s.Percorso + '\u001f' + cli;
        if (!cache.TryGetValue(k, out var i)) cache[k] = i = Interpreta(s.App, s.Titolo, s.Percorso, regoleAtt, regoleRS, apprese, radici, cli);
        var ril = s.App + ": " + s.Titolo;
        if (ril.Length > 120) ril = ril[..120] + "...";
        return new SegmentoInterpretato(s.Inizio, s.Fine, i.RS, i.Attivita, i.Chiave, s.Percorso, ril, i.Categoria);
    }

    public static Interpretato Interpreta(string app, string titolo, string percorso, IReadOnlyList<Regola> regoleAtt,
        IReadOnlyList<Regola> regoleRS, IReadOnlyList<Regola> apprese, IReadOnlyList<string> radici, string cliente = "")
    {
        var doc = NomeDocumento(app, titolo, percorso);
        var rs = RagioneSociale(titolo, percorso, regoleRS, apprese, radici);
        if (Ps.Match(rs, "(?i)safetia") || NomeGenerico(rs)) rs = "";
        if (!Ps.Si(rs) && Ps.Si(cliente)) rs = cliente;
        if (!Ps.Si(rs)) rs = "SAFETIA";
        var testo = percorso + " | " + titolo;
        string? etich = regoleAtt.FirstOrDefault(r => ParolaChiave(testo, r.Parola))?.Valore;
        var cat = Ps.Si(app) && CategorieApp.TryGetValue(app, out var c) ? c : Ps.Si(app) ? "Uso di " + app : "Attività al PC";
        if (!Ps.Si(etich)) etich = cat;
        var att = etich!;
        Match m;
        if (Ps.Si(doc)) att = etich + " - " + Testo.SenzaEstensione(doc);
        else if (Ps.Eq(cat, "Consultazione web") && Ps.Si(titolo)) att = etich + " - " + TitoloPulito(titolo);
        else if (Ps.Eq(cat, "Gestione e-mail") && (m = Ps.M(titolo, @"^(.+?)\s+-\s+Messaggio")).Success) att = "Gestione e-mail - " + m.Groups[1].Value.Trim();
        return new Interpretato(rs, etich!, doc, att, rs + "|" + att, CategoriaAuto(app, cat, etich!, titolo));
    }

    static readonly (string Re, string Tipo)[] Mappa =
    [
        ("(?i)preventiv|offert|stima tempi", "Preventivi e offerte"), ("(?i)eduplan|eplanweb|odoo|anagrafic|gestionale", "Gestionale e anagrafiche"),
        ("(?i)attestat|scansion", "Attestati e scansioni"), (@"(?i)voucher|mimit|invitalia|bando|accreditament|spisal|ispettorato|\bINL\b|civa|pratica", "Pratiche amministrative e bandi"),
        ("(?i)social|facebook|instagram|linkedin|marketing", "Marketing - social - vendite"), ("(?i)coordinament|punto della situazione", "Coordinamento interno"),
        ("(?i)consuntiv|ricostruzione ore|commess", "Gestione commesse e pianificazione"), ("(?i)schem|analisi document|documenti ricevut", "Analisi documenti e schemi del cliente"),
        (@"(?i)riunion|\bcall\b", "Riunione / call"), ("(?i)template|modelli e strumenti", "Sviluppo strumenti interni"),
        ("(?i)prova di emergenza", "Prova di emergenza"), ("(?i)sopralluog", "Sopralluogo dal cliente"),
        ("(?i)gestione docenti|ricerca docent", "Ricerca docente"), ("(?i)registro presenze|organizzazione corsi|fabbisogno|edizion|iscrizion|convocazion", "Organizzazione pre-corso"),
        ("(?i)corso in videoconferenza|webinar|tutoraggio", "Tutoraggio"), ("(?i)materiale didattico|dispens|slide", "Creazione slide"),
        ("(?i)quesiti|normativ|interpell|circolar", "Ricerca e studio della normativa"),
        ("(?i)redazione|verbale|relazione|procedura|fascicolo|piano|valutazione|nomine|dichiarazione|planimetri|appunti|DVR|POS|PSC|DUVRI|HACCP|ATEX", "Stesura documenti e invio per e-mail"),
    ];

    /// <summary>Tipo di attività (uno dei nomi dei tasti) da etichetta, programma e titolo (Get-CategoriaAuto).</summary>
    public static string CategoriaAuto(string app, string cat, string etich, string titolo)
    {
        var t = etich + " " + titolo;
        var documento = Ps.In(cat, "Redazione documento Word", "Elaborazione foglio Excel", "Lettura/revisione PDF", "Disegno CAD", "Preparazione presentazione");
        foreach (var (re, tipo) in Mappa)
        {
            if (documento && tipo == "Riunione / call") continue;
            if (Ps.Match(t, re)) return tipo;
        }
        if (Ps.Eq(cat, "Gestione e-mail"))
            return Ps.Match(titolo, @"^(?i)(RE|R|FW|FWD|I|INOLTRO|RIF)\s*:|^(?i)Senza titolo|Non titolato|Untitled") ? "Mail inviate" : "Mail ricevute (lettura)";
        if (Ps.In(cat, "Gestione WhatsApp", "Gestione messaggi")) return "Gestione e-mail / WhatsApp / Teams";
        if (Ps.Eq(cat, "Teams (chat o riunione)"))
            return Ps.Match(titolo, "(?i)riunione|meeting|call|chiamata") ? "Riunione / call" : "Gestione e-mail / WhatsApp / Teams";
        if (Ps.Eq(cat, "Riunione/corso online")) return "Riunione / call";
        if (Ps.Eq(cat, "Preparazione presentazione")) return "Creazione slide";
        if (Ps.Eq(cat, "Consultazione web"))
        {
            if (Ps.Match(titolo, @"(?i)normattiva|gazzetta|eur-lex|inail|vigilfuoco|lavoro\.gov|ispettorato|uni\.com|ceinorme|interpell|circolar|safetynet|puntosicuro|insic")) return "Ricerca e studio della normativa";
            if (Ps.Match(titolo, "(?i)gmail|outlook|posta")) return "Mail ricevute (lettura)";
            if (Ps.Match(titolo, "(?i)zoom|meet|teams|gotomeeting|webex")) return "Riunione / call";
            return "Varie";
        }
        if (Ps.In(cat, "Redazione documento Word", "Elaborazione foglio Excel", "Lettura/revisione PDF", "Disegno CAD", "Appunti", "Gestione file e cartelle"))
            return "Stesura documenti e invio per e-mail";
        return "Varie";
    }

    const string PrefissiTesto = "^(?:(?:offerta|preventivo|dvr|pos|psc|duvri|verbale|relazione|corso|re|r|fw|fwd|i|rif\\.?|richiesta|per|di|a|cliente|ditta|spett\\.?le|committente|azienda|datore di lavoro|ragione sociale|ordine|contratto|fattura|nomina|attestat[oi])[\\s:_-]+)+";
    const string PrefissiNome = "^(?:(?:offerta|preventivo|dvr|pos|psc|duvri|verbale|relazione|corso|re|r|fw|fwd|i|rif\\.?|richiesta|per|di|a|cliente|ditta|spett\\.?le|ordine|contratto|fattura|nomina|attestat[oi])[\\s:_-]+)+";

    /// <summary>Nome del cliente letto da intestazione di un documento o dallo schermo (SAFETIA esclusa).</summary>
    public static string RagioneSocialeDaTesto(string testo)
    {
        if (string.IsNullOrWhiteSpace(testo)) return "";
        foreach (var riga in Ps.Split(testo, @"[\r\n\t\a\v|]+"))
        {
            var r = riga.Trim();
            if (r.Length < 4) continue;
            foreach (Match m in Regex.Matches(r, $@"((?:[\p{{L}}\p{{N}}&'.\-]+\s+){{0,4}}?{Suff}(?:\s+[\p{{L}}\p{{N}}&'.]+){{0,3}})(?![\p{{L}}])", RegexOptions.IgnoreCase))
            {
                var v = m.Groups[1].Value.Trim(' ', '-', '_', ',', ';', ':');
                if (!SuffissoValido(v)) continue;
                v = Ps.Replace(v, PrefissiTesto, "").Trim();
                if (Ps.Match(v, "(?i)safetia")) continue;
                if (v.Length >= 5 && Ps.Match(v, @"\p{L}{2}")) return v;
            }
        }
        return "";
    }

    public static string RagioneSociale(string titolo, string percorso, IReadOnlyList<Regola> regoleRS, IReadOnlyList<Regola> apprese, IReadOnlyList<string> radici)
    {
        var testo = percorso + " | " + titolo;
        foreach (var r in regoleRS) if (ParolaChiave(testo, r.Parola)) return r.Valore;
        if (Ps.Si(percorso))
        {
            string? migliore = null; int lung = -1;
            foreach (var a in apprese)
            {
                var c = a.Parola.TrimEnd('\\');
                if (Ps.Si(c) && percorso.StartsWith(c, StringComparison.OrdinalIgnoreCase) && c.Length > lung) { migliore = a.Valore; lung = c.Length; }
            }
            if (Ps.Si(migliore)) return migliore!;
            foreach (var rad in radici)
            {
                var rr = rad.TrimEnd('\\') + "\\";
                if (rr.Length > 1 && percorso.StartsWith(rr, StringComparison.OrdinalIgnoreCase))
                {
                    var resto = percorso[rr.Length..];
                    var seg = resto.Split('\\')[0];
                    if (Ps.Si(seg) && resto.Contains('\\')) return seg.Trim();
                }
            }
        }
        var parti = new List<string>();
        if (Ps.Si(percorso)) parti.AddRange(percorso.Split('\\').Where(p => p != ""));
        if (Ps.Si(titolo)) parti.Add(titolo);
        foreach (var p in parti)
        {
            var m = Ps.M(p, $@"((?:[\p{{L}}\p{{N}}&'.]+\s+){{0,4}}?{Suff}(?:\s+[\p{{L}}\p{{N}}&'.]+){{0,3}})(?![\p{{L}}])");
            if (!m.Success) continue;
            var v = m.Groups[1].Value;
            if (!SuffissoValido(v)) continue;
            v = Ps.Replace(v, @"\.(docx?|xlsx?|xlsm|pptx?|pdf|dwg)$", "");
            v = Ps.Split(v, @"\s+-\s+")[0].Trim(' ', '-', '_');
            if (Ps.Match(v, "(?i)safetia")) continue;
            v = Ps.Replace(v, PrefissiNome, "").Trim(' ', '-', '_');
            if (v.Length >= 4 && !NomeGenerico(v)) return v;
        }
        return "";
    }

    /// <summary>"ss", "sas", "spa", "snc" in minuscolo senza punti sono parole qualsiasi, non forme societarie.</summary>
    static bool SuffissoValido(string v) =>
        !Ps.Split(v.Trim(), @"\s+").Any(w => Regex.IsMatch(w.Trim('.', ',', ';', ':', ')', '('), "^(ss|sas|spa|snc|SS)$"));

    /// <summary>Nomi che non sono clienti (cartelle o finestre comuni).</summary>
    public static bool NomeGenerico(string v) =>
        Ps.Match(v.Trim(), @"^(?i)(errore|error|personale|nuovo|nuova cartella|documenti|download|downloads|desktop|immagini|screenshot\w*|temp|varie|archivio|cartella)$");

    /// <summary>Corrispondenza a inizio parola; parole fino a 3 lettere solo come parola intera.</summary>
    public static bool ParolaChiave(string testo, string parola)
    {
        if (string.IsNullOrWhiteSpace(testo) || string.IsNullOrWhiteSpace(parola)) return false;
        var p = Regex.Escape(parola.Trim());
        var re = parola.Trim().Length <= 3 ? @"(?<![\p{L}\p{N}])" + p + @"(?![\p{L}\p{N}])" : @"(?<![\p{L}\p{N}])" + p;
        return Regex.IsMatch(testo, re, RegexOptions.IgnoreCase);
    }

    /// <summary>Nome del documento: dal percorso se noto, altrimenti dal titolo della finestra.</summary>
    public static string NomeDocumento(string app, string titolo, string percorso)
    {
        if (Ps.Si(percorso))
        {
            var foglia = Testo.NomeFile(percorso);
            if (Ps.Si(foglia)) return foglia;
        }
        if (!Ps.Si(titolo)) return "";
        var m = Ps.M(titolo, @"([^\\/:*?""<>|]+?\.(?:docx?|docm|xlsx?|xlsm|xlsb|pptx?|pdf|dwg|dxf|txt|csv|msg|odt|ods|rtf|jpe?g|png|zip))\b");
        if (m.Success) return m.Groups[1].Value.Trim(' ', '*', '-');
        if (Ps.In(app, "WINWORD", "EXCEL", "POWERPNT"))
        {
            var t = Ps.Replace(titolo, @"\s+-\s+(Word|Excel|PowerPoint)$", "");
            t = Ps.Split(t, @"\s+-\s+")[0];
            t = Ps.Replace(t, @"\[[^\]]*\]", "").Trim(' ', '*');
            if (Ps.Si(t) && !Ps.Match(t, @"^(Documento|Document|Cartel+a|Book|Presentazione|Presentation)\d*$")) return t;
        }
        return "";
    }

    public static string TitoloPulito(string titolo)
    {
        var t = Ps.Replace(titolo, @"\s+[-—]\s+(Google Chrome|Microsoft[\s​]*Edge|Mozilla Firefox|Opera|Brave)$", "");
        t = Ps.Replace(t, @"\s+e altre \d+ pagine?.*$", "");
        t = Ps.Replace(t, @"\s+-\s+(Profilo|Personale|Lavoro)\s*\d*$", "");
        if (t.Length > 90) t = t[..90] + "...";
        return t.Trim();
    }
}
