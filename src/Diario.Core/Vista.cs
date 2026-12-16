using System.Globalization;

namespace Diario.Core;

/// <summary>Esito di una modifica: avviso da mostrare (Avvertenza = icona gialla) e cosa ricordare.</summary>
public sealed record EsitoModifica(string? Avviso = null, bool Avvertenza = false, bool Cambiato = false, string? AppresaPercorsi = null, string? Azienda = null)
{
    public static readonly EsitoModifica Nulla = new();
}

/// <summary>
/// Il giorno aperto nel report (DatiVista + ReportVista dello script) e le modifiche dell'operatore:
/// Apply-Modifica, elimina, aggiungi, pianifica, collega, priorità, approva. Il salvataggio lo fa chi chiama.
/// </summary>
public sealed class Vista
{
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    readonly Func<DatiGiorno, ReportGiorno> calcola;

    public DatiGiorno Dati { get; }
    public ReportGiorno Report { get; private set; } = new();
    public List<PianoCalcolato> Piani { get; private set; } = [];
    public Dictionary<string, string> AutoCollegate { get; private set; } = [];
    public static Func<string, string> NuovoId { get; set; } = p => p + Guid.NewGuid().ToString("N")[..8];

    public Vista(DatiGiorno dati, Func<DatiGiorno, ReportGiorno> calcola)
    {
        Dati = dati; this.calcola = calcola;
        Aggiorna();
    }

    public void Aggiorna()
    {
        Report = calcola(Dati);
        Piani = Core.Report.PianiCalcolati(Dati.Piani, Report.Righe);
        AutoCollegate = Core.Report.CollegamentiAutomatici(Dati.Piani, Report.Righe);
    }

    public Riga? Riga(string id) => Report.Righe.FirstOrDefault(r => Ps.Eq(r.Id, id));
    public Piano? Piano(string id) => Dati.Piani.FirstOrDefault(p => Ps.Eq(p.Id, id));
    static bool IdPiano(string id) => id.StartsWith('Q') || id.StartsWith('q');
    /// <summary>Riga di pausa ricavata dal programma (non scritta dall'operatore).</summary>
    public static bool Ricavata(Riga r) => !Ps.Eq(r.Modificato, "SI") && (r.Id.StartsWith('P') || r.Id.StartsWith('p'));

    void SincronizzaPriorita(Piano p)
    {
        foreach (var m in Dati.Manuali) if (Ps.Eq(m.Piano, p.Id)) m.Priorita = p.Priorita;
    }

    /// <summary>Apply-Modifica: correzione di una cella della tabella.</summary>
    public EsitoModifica Modifica(string id, string col, string valore)
    {
        if (IdPiano(id)) return ModificaPiano(id, col, valore);
        var riga = Riga(id);
        if (riga is null) return EsitoModifica.Nulla;
        string? attuale = col switch
        {
            "Ora inizio" => riga.Inizio.ToString("HH:mm", Inv), "Ora fine" => riga.Fine.ToString("HH:mm", Inv), "Ragione sociale" => riga.RS,
            "Attività svolta" => riga.Attivita, "Miei appunti" => riga.Documenti, "Tipo" => riga.Tipo,
            "In capo a Safetia" => riga.Capo, "Priorità" => riga.Priorita, "Piano" => riga.Piano, "Approvata" => riga.Approvata, _ => null,
        };
        if (col == "Priorità")
        {
            var pv = Testo.Priorita(valore);
            if (pv is null) return new("Priorità: scrivere A, B, C, D oppure E.", true);
            valore = pv;
        }
        if (col == "In capo a Safetia") valore = Ps.Match(valore.Trim(), "^(?i)(s|si|sì|x|1|y|yes)$") ? "SI" : "NO";
        if (attuale is not null && attuale == valore) return EsitoModifica.Nulla;
        var ricavata = Ricavata(riga);
        if (ricavata && col is "Priorità" or "Piano") return new("Le pause non hanno priorità: scrivere prima l'attività svolta in quella riga.");
        if (ricavata && col is "Ora inizio" or "Ora fine")
            return new("Gli orari della pausa derivano dalle altre righe. Per usare questo tempo scrivere l'attività nella riga di pausa oppure usare \"Aggiungi riga\".", true);
        var m = Dati.Manuali.LastOrDefault(x => Ps.Eq(x.Id, id));
        var nuovo = false;
        if (m is null)
        {
            m = new Riga
            {
                Id = NuovoId("M"), Inizio = riga.Inizio, Fine = riga.Fine, RS = riga.RS, Attivita = riga.Attivita, Documenti = riga.Documenti,
                Tipo = ricavata ? "Varie" : riga.Tipo, Percorsi = riga.Percorsi, Capo = riga.Capo, Priorita = riga.Priorita, Piano = riga.Piano, Approvata = riga.Approvata,
            };
            if (ricavata && col != "Attività svolta") m.Attivita = col == "Tipo" ? valore : "(da descrivere)";
            nuovo = true;
        }
        DateTime vI = m.Inizio, vF = m.Fine;
        switch (col)
        {
            case "Ora inizio" or "Ora fine":
                var ts = Testo.OraTesto(valore);
                if (ts is null) return new("Ora non valida: scrivere HH:MM:SS (es. 09:30:00).", true);
                if (col == "Ora inizio") m.Inizio = Dati.Data.Add(ts.Value); else m.Fine = Dati.Data.Add(ts.Value);
                break;
            case "Ragione sociale": m.RS = valore.Trim(); break;
            case "Attività svolta": m.Attivita = valore.Trim(); if (m.Attivita == "") m.Attivita = "(da descrivere)"; break;
            case "Miei appunti": m.Documenti = valore.Trim(); break;
            case "Tipo": m.Tipo = valore; break;
            case "In capo a Safetia": m.Capo = valore; break;
            case "Priorità": m.Priorita = valore; break;
            case "Approvata": m.Approvata = valore; break;
            case "Piano":
                m.Piano = valore;
                if (Piano(valore) is { } pp && Ps.Si(pp.Priorita)) m.Priorita = pp.Priorita;
                break;
            default: return EsitoModifica.Nulla;
        }
        var err = Core.Report.ControllaIntervallo(m.Inizio, m.Fine, Dati.Manuali, m.Id, null, null);
        if (err != "")
        {
            if (!nuovo) { m.Inizio = vI; m.Fine = vF; }
            return new(err, true);
        }
        if (nuovo)
        {
            Dati.Manuali.Add(m);
            if (!ricavata) Dati.Esclusioni.Add(new Intervallo(riga.Inizio, riga.Fine));
        }
        else if (m.Inizio != vI || m.Fine != vF) Dati.Esclusioni.Add(new Intervallo(vI, vF));
        var rsImparata = col == "Ragione sociale" && Ps.Si(m.RS);
        return new(Cambiato: true, AppresaPercorsi: rsImparata ? m.Percorsi : null, Azienda: rsImparata ? m.RS : null);
    }

    /// <summary>Apply-ModificaPiano: sempre salvato e ridisegnato, anche dopo un avviso.</summary>
    EsitoModifica ModificaPiano(string id, string col, string valore)
    {
        var p = Piano(id);
        if (p is null) return EsitoModifica.Nulla;
        switch (col)
        {
            case "Priorità":
                var v = Testo.Priorita(valore);
                if (v is null) return new("Priorità: scrivere A, B, C, D oppure E.", true, true);
                p.Priorita = v; SincronizzaPriorita(p);
                break;
            case "Tempo presunto":
                var min = Testo.Minuti(valore);
                if (min is null) return new("Tempo presunto: scrivere HH:MM oppure minuti (es. 01:30 o 90).", true, true);
                p.Presunto = min.Value.ToString(Inv);
                break;
            case "Ragione sociale": p.RS = valore.Trim(); return new(Cambiato: true, Azienda: p.RS);
            case "Tipo": p.Tipo = valore; break;
            case "Attività svolta": p.Attivita = valore.Trim(); break;
            default: return new("Per le attività pianificate gli orari e il tempo impiegato si ricavano dalle righe collegate (tasto Collega a pianificata).", false, true);
        }
        return new(Cambiato: true);
    }

    /// <summary>Le stesse modifiche su più righe (tasti Tipo, Priorità, Approva, Collega...): ritorna gli avvisi.</summary>
    List<string> SuRighe(IEnumerable<Riga> righe, string col, string valore)
    {
        var avvisi = new List<string>();
        foreach (var r in righe.ToList())
            if (Modifica(r.Id, col, valore) is { Avviso: { } a }) avvisi.Add(a);
        return avvisi;
    }

    IEnumerable<Riga> RigheDa(IEnumerable<string> ids) => ids.Where(i => !IdPiano(i)).Select(Riga).OfType<Riga>();

    public List<string> ImpostaTipo(IReadOnlyList<string> ids, string tipo)
    {
        foreach (var id in ids.Where(IdPiano)) if (Piano(id) is { } p) p.Tipo = tipo;
        return SuRighe(RigheDa(ids), "Tipo", tipo);
    }

    public List<string> ImpostaPriorita(IReadOnlyList<string> ids, string lettera)
    {
        foreach (var id in ids.Where(IdPiano)) if (Piano(id) is { } p) { p.Priorita = lettera; SincronizzaPriorita(p); }
        return SuRighe(RigheDa(ids).Where(r => !Ricavata(r)), "Priorità", lettera);
    }

    /// <summary>Righe di lavoro tra quelle selezionate (le pause e le assenze non si approvano né vanno "in capo").</summary>
    public List<Riga> RigheLavoro(IReadOnlyList<string> ids) => RigheDa(ids).Where(r => !Catalogo.NonLavoro(r.Tipo)).ToList();

    public List<string> Approva(IReadOnlyList<Riga> righe) => SuRighe(righe, "Approvata", "SI");

    public List<string> CambiaCapo(IReadOnlyList<Riga> righe) =>
        SuRighe(righe, "In capo a Safetia", righe.All(r => Ps.Eq(r.Capo, "SI")) ? "NO" : "SI");

    /// <summary>Righe svolte (con orario, non pause ricavate) tra quelle selezionate.</summary>
    public List<Riga> RigheSvolte(IReadOnlyList<string> ids) => RigheDa(ids).Where(r => !Ricavata(r)).ToList();

    public List<string> Collega(IReadOnlyList<Riga> righe, string idPiano) => SuRighe(righe, "Piano", idPiano);

    public void CambiaStatoPiani(IEnumerable<string> ids)
    {
        foreach (var id in ids.Where(IdPiano)) if (Piano(id) is { } p) p.Stato = Ps.Eq(p.Stato, "Fatta") ? "" : "Fatta";
    }

    /// <summary>Riporta al giorno dopo le pianificate non fatte: qui "Rimandata", là una copia da fare.</summary>
    public int RiportaADomani(IEnumerable<string> ids, DatiGiorno domani)
    {
        int n = 0;
        foreach (var id in ids.Where(IdPiano))
        {
            var p = Piano(id);
            if (p is null || Ps.Eq(p.Stato, "Fatta")) continue;
            p.Stato = "Rimandata";
            domani.Piani.Add(new Piano { Id = NuovoId("Q"), Priorita = p.Priorita, RS = p.RS, Attivita = p.Attivita, Presunto = p.Presunto, Stato = "", Tipo = p.Tipo });
            n++;
        }
        return n;
    }

    /// <summary>Pianificate eliminate: restano visibili come "Eliminata" (priorità E se non ne avevano).</summary>
    public void EliminaPiani(IEnumerable<string> ids)
    {
        foreach (var id in ids.Where(IdPiano))
            if (Piano(id) is { } p) { p.Stato = "Eliminata"; if (!Ps.Si(p.Priorita)) p.Priorita = "E"; }
    }

    /// <summary>Righe eliminabili tra le selezionate (le pause ricavate no).</summary>
    public List<Riga> RigheEliminabili(IEnumerable<string> ids) => RigheDa(ids).Where(r => !Ricavata(r)).ToList();

    /// <summary>Il tempo delle righe eliminate diventa pausa.</summary>
    public void Elimina(IEnumerable<Riga> righe)
    {
        foreach (var r in righe.ToList())
        {
            Dati.Manuali.RemoveAll(x => Ps.Eq(x.Id, r.Id));
            Dati.Esclusioni.Add(new Intervallo(r.Inizio, r.Fine));
        }
    }

    public Piano Pianifica(string priorita, string rs, string attivita, int minuti, string tipo)
    {
        var p = new Piano { Id = NuovoId("Q"), Priorita = priorita, RS = rs, Attivita = attivita, Presunto = minuti.ToString(Inv), Stato = "", Tipo = tipo };
        Dati.Piani.Add(p);
        return p;
    }

    public List<Riga> Sovrapposte(DateTime inizio, DateTime fine) => Dati.Manuali.Where(m => inizio < m.Fine && fine > m.Inizio).ToList();

    /// <summary>Attività svolta aggiunta a mano (anche a PC spento): con togli=true prevale sulle righe già scritte.</summary>
    public Riga Aggiungi(DateTime inizio, DateTime fine, string rs, string attivita, string documenti, string tipo, string priorita, string luogo, bool togli)
    {
        if (togli) Dati.Manuali = Core.Report.TogliSovrapposizione(Dati.Manuali, inizio, fine);
        if (!Ps.Si(rs)) rs = "SAFETIA";
        var m = new Riga
        {
            Id = NuovoId("M"), Inizio = inizio, Fine = fine, RS = rs, Attivita = attivita, Documenti = documenti, Tipo = tipo, Percorsi = "",
            Capo = Ps.Match(rs, "^(?i)safetia") ? "SI" : "NO", Priorita = priorita, Piano = "", Approvata = "SI", Luogo = luogo,
        };
        Dati.Manuali.Add(m);
        return m;
    }

    /// <summary>Add-RigaOperatoreGiorno: riga registrata da palette o pannelli; "" se registrata, altrimenti il motivo.</summary>
    public static string Registra(DatiGiorno dati, Riga riga)
    {
        var err = Core.Report.ControllaIntervallo(riga.Inizio, riga.Fine, dati.Manuali, "", null, null);
        if (err != "") return "Riga non registrata: " + err;
        dati.Manuali.Add(riga);
        return "";
    }
}
