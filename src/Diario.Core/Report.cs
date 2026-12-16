namespace Diario.Core;

/// <summary>Costruzione del report del giorno (Merge-Segmenti, Get-ReportGiorno, Compress-Righe, pianificate...).</summary>
public static class Report
{
    /// <summary>
    /// Segmenti interpretati → attività automatiche. Segmenti brevi (&lt; assorbiSec) e pause brevi (&lt; gapSec)
    /// restano nell'attività in corso.
    /// </summary>
    public static List<Attivita> UnisciSegmenti(IEnumerable<SegmentoInterpretato> segmenti, double assorbiSec = 20, double gapSec = 60)
    {
        var out_ = new List<Attivita>();
        Attivita? cur = null;
        foreach (var s in segmenti.OrderBy(s => s.Inizio))
        {
            var dur = (s.Fine - s.Inizio).TotalSeconds;
            var gap = cur is null ? double.MaxValue : (s.Inizio - cur.Fine).TotalSeconds;
            if (cur is not null && gap <= gapSec && (Ps.Eq(s.Chiave, cur.Chiave) || dur < assorbiSec))
            {
                if (s.Fine > cur.Fine) cur.Fine = s.Fine;
                if (Ps.Eq(s.Chiave, cur.Chiave) && Ps.Si(s.Percorso)) cur.AggiungiPercorso(s.Percorso);
                if (Ps.Si(s.Rilevato) && cur.Rilevati.Count < 4 && !cur.Rilevati.Contains(s.Rilevato)) cur.Rilevati.Add(s.Rilevato);
                continue;
            }
            var inizio = s.Inizio;
            if (cur is not null && gap <= gapSec && gap > 0) inizio = cur.Fine;
            cur = new Attivita { Inizio = inizio, Fine = s.Fine, RS = s.RS, Nome = s.Attivita, Chiave = s.Chiave, Categoria = s.Categoria };
            if (Ps.Si(s.Percorso)) cur.AggiungiPercorso(s.Percorso);
            if (Ps.Si(s.Rilevato)) cur.Rilevati.Add(s.Rilevato);
            out_.Add(cur);
        }
        // attività rimaste più brevi della soglia: unite alla precedente se contigua
        var fin = new List<Attivita>();
        foreach (var a in out_)
        {
            var prev = fin.Count > 0 ? fin[^1] : null;
            if (prev is not null && (a.Fine - a.Inizio).TotalSeconds < assorbiSec && (a.Inizio - prev.Fine).TotalSeconds <= gapSec)
            {
                if (a.Fine > prev.Fine) prev.Fine = a.Fine;
                continue;
            }
            if (prev is not null && Ps.Eq(prev.Chiave, a.Chiave) && (a.Inizio - prev.Fine).TotalSeconds <= gapSec)
            {
                prev.Fine = a.Fine;
                foreach (var k in a.Percorsi) prev.AggiungiPercorso(k);
                foreach (var x in a.Rilevati) if (prev.Rilevati.Count < 4 && !prev.Rilevati.Contains(x)) prev.Rilevati.Add(x);
                continue;
            }
            fin.Add(a);
        }
        return fin;
    }

    /// <summary>Toglie da [inizio, fine] gli intervalli dati; restituisce i pezzi rimasti.</summary>
    public static List<(DateTime A, DateTime Z)> TogliIntervalli(DateTime inizio, DateTime fine, IEnumerable<(DateTime Inizio, DateTime Fine)> buchi)
    {
        var pezzi = new List<(DateTime A, DateTime Z)> { (inizio, fine) };
        foreach (var b in buchi)
        {
            var nuovi = new List<(DateTime, DateTime)>();
            foreach (var (a, z) in pezzi)
            {
                if (b.Fine <= a || b.Inizio >= z) { nuovi.Add((a, z)); continue; }
                if (b.Inizio > a) nuovi.Add((a, b.Inizio));
                if (b.Fine < z) nuovi.Add((b.Fine, z));
            }
            pezzi = nuovi;
        }
        return pezzi;
    }

    static Riga Pausa(DateTime da, DateTime a) => new()
    {
        Id = "P" + da.ToString("HHmmss"), Inizio = da, Fine = a, Attivita = "Pausa", Tipo = "Pausa", Modificato = "NO",
        Rilevato = "Nessun uso di mouse e tastiera", Capo = "NO",
    };

    /// <summary>
    /// Report del giorno: attività automatiche meno i tratti coperti da righe dell'operatore e tempi tolti, più le righe
    /// dell'operatore, con le pause nei buchi. leggiModifica: data di modifica di un file (per "Miei appunti"), o null.
    /// </summary>
    public static ReportGiorno Giorno(IReadOnlyList<Attivita> auto, IReadOnlyList<Riga> manuali, IReadOnlyList<Intervallo> esclusioni, Func<string, DateTime?>? leggiModifica)
    {
        var righe = new List<Riga>();
        var coperti = manuali.Select(m => (m.Inizio, m.Fine)).Concat(esclusioni.Select(e => (e.Inizio, e.Fine))).ToList();
        DateTime? inizioG = null, fineG = null;
        void Estremi(DateTime a, DateTime z)
        {
            if (inizioG is null || a < inizioG) inizioG = a;
            if (fineG is null || z > fineG) fineG = z;
        }
        foreach (var a in auto)
        {
            Estremi(a.Inizio, a.Fine);
            foreach (var (p0, p1) in TogliIntervalli(a.Inizio, a.Fine, coperti))
            {
                if ((p1 - p0).TotalSeconds < 1) continue;
                var finiti = new List<string>();
                foreach (var pp in a.Percorsi)
                {
                    var mod = leggiModifica?.Invoke(pp);
                    if (mod is not null && mod >= p0.AddSeconds(-5) && mod <= p1.AddSeconds(60))
                    {
                        var n = Testo.NomeFile(pp);
                        if (Ps.Si(n) && !finiti.Contains(n)) finiti.Add(n);
                    }
                }
                righe.Add(new Riga
                {
                    Id = "A" + p0.ToString("HHmmss"), Inizio = p0, Fine = p1, RS = a.RS, Attivita = a.Nome, Documenti = string.Join("; ", finiti),
                    Tipo = Ps.Si(a.Categoria) ? a.Categoria : "Varie", Modificato = "NO", Percorsi = string.Join("|", a.Percorsi),
                    Rilevato = string.Join(" / ", a.Rilevati), Capo = Ps.Match(a.RS, "^(?i)safetia") ? "SI" : "NO",
                });
            }
        }
        foreach (var m in manuali)
        {
            Estremi(m.Inizio, m.Fine);
            righe.Add(new Riga
            {
                Id = m.Id, Inizio = m.Inizio, Fine = m.Fine, RS = m.RS, Attivita = m.Attivita, Documenti = m.Documenti, Tipo = m.Tipo,
                Modificato = "SI", Percorsi = m.Percorsi, Rilevato = "Inserito o corretto dall'operatore", Capo = Ps.Eq(m.Capo, "SI") ? "SI" : "NO",
                Priorita = m.Priorita, Piano = m.Piano, Approvata = m.Approvata,
            });
        }
        foreach (var e in esclusioni) Estremi(e.Inizio, e.Fine);

        var finale = new List<Riga>();
        var t = inizioG;
        foreach (var r in righe.OrderBy(r => r.Inizio))
        {
            if (t is not null && (r.Inizio - t.Value).TotalSeconds >= 1) finale.Add(Pausa(t.Value, r.Inizio));
            finale.Add(r);
            if (t is null || r.Fine > t) t = r.Fine;
        }
        if (t is not null && fineG is not null && (fineG.Value - t.Value).TotalSeconds >= 1) finale.Add(Pausa(t.Value, fineG.Value));

        double lav = 0, tel = 0; int nTel = 0;
        foreach (var r in finale)
        {
            if (!Catalogo.NonLavoro(r.Tipo)) lav += r.Secondi();
            if (r.Tipo.StartsWith("Telefonata", StringComparison.OrdinalIgnoreCase)) { tel += r.Secondi(); nTel++; }
        }
        var tot = inizioG is null ? 0 : (fineG!.Value - inizioG.Value).TotalSeconds;
        return new ReportGiorno
        {
            Righe = finale, Inizio = inizioG, Fine = fineG, Totale = tot, Lavoro = lav, Pausa = Math.Max(0, tot - lav), Telefonate = tel, NTelefonate = nTel,
        };
    }

    /// <summary>Verifica di una riga manuale: "" se va bene, altrimenti il motivo.</summary>
    public static string ControllaIntervallo(DateTime inizio, DateTime fine, IEnumerable<Riga> manuali, string idEscluso, DateTime? inizioG, DateTime? fineG)
    {
        if (fine <= inizio) return "L'ora di fine deve essere successiva all'ora di inizio.";
        if (inizioG is not null && inizio < inizioG) return "Inizio prima dell'inizio della giornata (" + inizioG.Value.ToString("HH:mm:ss") + "): il totale del giorno non può cambiare.";
        if (fineG is not null && fine > fineG) return "Fine dopo la fine della giornata (" + fineG.Value.ToString("HH:mm:ss") + "): il totale del giorno non può cambiare.";
        foreach (var m in manuali)
        {
            if (Ps.Eq(m.Id, idEscluso)) continue;
            if (inizio < m.Fine && fine > m.Inizio)
                return "Si sovrappone alla riga " + m.Inizio.ToString("HH:mm:ss") + "-" + m.Fine.ToString("HH:mm:ss") + " (" + m.Attivita + ").";
        }
        return "";
    }

    /// <summary>Righe senza collegamento abbinate all'attività pianificata dello stesso cliente (SAFETIA mai in automatico).</summary>
    public static Dictionary<string, string> CollegamentiAutomatici(IEnumerable<Piano> piani, IEnumerable<Riga> righe)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var attivi = piani.Where(p => Ps.Si(p.RS) && !Ps.Match(p.RS, "^(?i)safetia$") && !Ps.In(p.Stato, "Eliminata", "Rimandata"))
                          .OrderBy(p => Testo.Rango(p.Priorita)).ToList();
        if (attivi.Count == 0) return map;
        foreach (var r in righe)
        {
            if (Ps.Si(r.Piano) || Catalogo.NonLavoro(r.Tipo) || !Ps.Si(r.RS)) continue;
            var p = attivi.FirstOrDefault(p => Testo.StessoCliente(r.RS, p.RS));
            if (p is not null) map[r.Id] = p.Id;
        }
        return map;
    }

    /// <summary>Per ogni pianificata: consuntivo e orari dalle righe collegate (a mano o in automatico), stato.</summary>
    public static List<PianoCalcolato> PianiCalcolati(IReadOnlyList<Piano> piani, IReadOnlyList<Riga> righe)
    {
        var auto = CollegamentiAutomatici(piani, righe);
        var out_ = new List<PianoCalcolato>();
        foreach (var p in piani)
        {
            double sec = 0; DateTime? ini = null, fin = null; int n = 0;
            foreach (var r in righe)
            {
                var pid = Ps.Si(r.Piano) ? r.Piano : auto.GetValueOrDefault(r.Id, "");
                if (!Ps.Eq(pid, p.Id)) continue;
                sec += r.Secondi(); n++;
                if (ini is null || r.Inizio < ini) ini = r.Inizio;
                if (fin is null || r.Fine > fin) fin = r.Fine;
            }
            var stato = p.Stato;
            if (!Ps.In(stato, "Fatta", "Rimandata", "Eliminata")) stato = n > 0 ? "In corso" : "Da fare";
            var presunto = Ps.Si(p.Presunto) && int.TryParse(p.Presunto, out var pr) ? pr : 0;
            out_.Add(new PianoCalcolato(p.Id, p.Priorita, p.RS, p.Attivita, p.Tipo, presunto, sec, ini, fin, n, stato));
        }
        return out_;
    }

    /// <summary>In alto le pianificate (A…E), poi le righe rilevate (priorità, poi orario).</summary>
    public static List<VoceOrdinata> RigheOrdinate(IEnumerable<Riga> righe, IEnumerable<PianoCalcolato> piani) =>
        piani.Select(p => (v: new VoceOrdinata("Piano", p.Id, p), g: 0, r: Testo.Rango(p.Priorita), o: p.Inizio ?? DateTime.MinValue))
             .Concat(righe.Select(r => (v: new VoceOrdinata("Riga", r.Id, r), g: 1, r: Testo.Rango(r.Priorita), o: r.Inizio)))
             .OrderBy(x => x.g).ThenBy(x => x.r).ThenBy(x => x.o).Select(x => x.v).ToList();

    /// <summary>Secondi di lavoro per chiave (cliente o tipo), dal più lungo; le chiavi non distinguono maiuscole.</summary>
    public static List<Riepilogo> RiepilogoPer(IEnumerable<Riga> righe, Func<Riga, string> chiave, string vuoto = "(non indicata)")
    {
        var h = new Dictionary<string, (string Nome, double Sec)>(StringComparer.OrdinalIgnoreCase);
        foreach (var r in righe)
        {
            if (Catalogo.NonLavoro(r.Tipo)) continue;
            var k = chiave(r);
            if (!Ps.Si(k)) k = vuoto;
            h[k] = h.TryGetValue(k, out var v) ? (v.Nome, v.Sec + r.Secondi()) : (k, r.Secondi());
        }
        return h.Values.OrderByDescending(v => v.Sec).Select(v => new Riepilogo(v.Nome, v.Sec)).ToList();
    }

    /// <summary>Tempo lavorato, fatturabile al cliente (non SAFETIA e non "in capo a Safetia") e addebitato a SAFETIA.</summary>
    public static Ripartizione Ripartizione(IEnumerable<Riga> righe)
    {
        double lav = 0, cli = 0;
        foreach (var r in righe)
        {
            if (Catalogo.NonLavoro(r.Tipo)) continue;
            lav += r.Secondi();
            var rs = r.RS.Trim();
            if (Ps.Si(rs) && !Ps.Match(rs, "^(?i)safetia") && !Ps.Eq(r.Capo, "SI")) cli += r.Secondi();
        }
        var pc = lav > 0 ? Math.Round(100.0 * cli / lav, 1) : 0;
        return new Ripartizione(lav, cli, Math.Max(0, lav - cli), pc, lav > 0 ? Math.Round(100 - pc, 1) : 0);
    }

    /// <summary>rosso sotto la soglia rossa, arancione fino all'obiettivo, verde dall'obiettivo in su.</summary>
    public static string Soglia(double perc, double rossa = 65, double verde = 75) =>
        perc < rossa ? "rosso" : perc < verde ? "arancione" : "verde";

    /// <summary>Il nuovo inserimento [inizio, fine] prevale: le righe dell'operatore vengono accorciate, divise o tolte.</summary>
    public static List<Riga> TogliSovrapposizione(IEnumerable<Riga> manuali, DateTime inizio, DateTime fine)
    {
        var out_ = new List<Riga>();
        foreach (var m in manuali)
        {
            if (!(inizio < m.Fine && fine > m.Inizio)) { out_.Add(m); continue; }
            int k = 0;
            foreach (var (a, z) in TogliIntervalli(m.Inizio, m.Fine, [(inizio, fine)]))
            {
                if ((z - a).TotalSeconds < 1) continue;
                var c = m.Copia();
                c.Inizio = a; c.Fine = z;
                if (k > 0) c.Id = m.Id + "b" + k;
                out_.Add(c); k++;
            }
        }
        return out_;
    }

    // ---- report compatto: al massimo N righe di attività al giorno ----

    static bool Unibile(Riga r) =>
        !Ps.Eq(r.Modificato, "SI") && r.Id.StartsWith("A", StringComparison.OrdinalIgnoreCase) && !Catalogo.NonLavoro(r.Tipo) && Controlli.NonPertinente(r) == "";

    static string UnisciElenco(string a, string b, string sep, string re, int max) =>
        string.Join(sep, Ps.Split(a, re).Concat(Ps.Split(b, re)).Where(Ps.Si).Distinct(StringComparer.Ordinal).Take(max));

    static Riga UnisciDue(Riga a, Riga b)
    {
        var n = (b.Secondi() > a.Secondi() ? b : a).Copia();
        n.Id = a.Id; n.Inizio = a.Inizio; n.Fine = b.Fine;
        n.Documenti = UnisciElenco(a.Documenti, b.Documenti, " / ", " / ", 6);
        n.Rilevato = UnisciElenco(a.Rilevato, b.Rilevato, " / ", " / ", 6);
        n.Percorsi = UnisciElenco(a.Percorsi, b.Percorsi, "|", @"\|", 10);
        return n;
    }

    /// <summary>
    /// Le righe rilevate dal PC vicine con lo stesso cliente si uniscono; poi, finché le attività sono più di max,
    /// le brevi confluiscono nella vicina con soglia crescente. Righe dell'operatore, pause e righe personali restano.
    /// </summary>
    public static List<Riga> Compatta(IEnumerable<Riga> righe, int max = 20)
    {
        var l = righe.OrderBy(r => r.Inizio).ToList();
        var ok = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        foreach (var r in l) ok[r.Id] = Unibile(r);
        List<Riga> Passata(bool soloStessoCliente, double soglia)
        {
            var out_ = new List<Riga>();
            foreach (var b in l)
            {
                if (out_.Count > 0)
                {
                    var a = out_[^1];
                    if (ok[a.Id] && ok[b.Id] && (b.Inizio - a.Fine).TotalSeconds <= 120)
                    {
                        var stesso = Ps.Eq(a.RS, b.RS);
                        var breve = Math.Min((a.Fine - a.Inizio).TotalMinutes, (b.Fine - b.Inizio).TotalMinutes) < soglia;
                        if (stesso || (!soloStessoCliente && breve)) { out_[^1] = UnisciDue(a, b); continue; }
                    }
                }
                out_.Add(b);
            }
            return out_;
        }
        l = Passata(true, 0);
        for (double soglia = 5; l.Count(r => !Catalogo.NonLavoro(r.Tipo)) > max && soglia <= 90; soglia += 5)
        {
            l = Passata(false, soglia);
            l = Passata(true, 0);
        }
        return l;
    }

    /// <summary>Attività di almeno 1 ora = un appuntamento ciascuna; le più brevi in un appuntamento 18:00-18:30.</summary>
    public static List<Appuntamento> Appuntamenti(IEnumerable<Riga> righe, DateTime giorno)
    {
        var out_ = new List<Appuntamento>();
        var brevi = new List<Riga>();
        // lo script voleva escludere anche il tipo "Pianificata", ma il controllo non scattava mai: si tiene com'era
        foreach (var r in righe.OrderBy(r => r.Inizio))
        {
            if (Catalogo.NonLavoro(r.Tipo)) continue;
            var min = (r.Fine - r.Inizio).TotalMinutes;
            var rs = Ps.Si(r.RS) ? r.RS : "SAFETIA";
            if (min >= 60)
                out_.Add(new Appuntamento(r.Inizio, r.Fine, "Diario: " + rs + " - " + r.Tipo,
                    r.Inizio.ToString("HH:mm") + "-" + r.Fine.ToString("HH:mm") + "  " + rs + " - " + r.Tipo + "\r\n" + r.Attivita
                    + (Ps.Si(r.Documenti) ? "\r\nAppunti: " + r.Documenti : "")));
            else if (min >= 1) brevi.Add(r);
        }
        if (brevi.Count > 0)
        {
            var tot = brevi.Sum(r => (r.Fine - r.Inizio).TotalMinutes);
            var testo = brevi.Select(r => r.Inizio.ToString("HH:mm") + "-" + r.Fine.ToString("HH:mm") + "  " + (Ps.Si(r.RS) ? r.RS : "SAFETIA")
                + " - " + r.Tipo + " (" + (int)Math.Round((r.Fine - r.Inizio).TotalMinutes) + " min)");
            out_.Add(new Appuntamento(giorno.Date.AddHours(18), giorno.Date.AddHours(18).AddMinutes(30),
                "Diario: attività brevi (" + brevi.Count + ", totale " + Testo.FormatMinuti((int)Math.Round(tot)) + ")", string.Join("\r\n", testo)));
        }
        return out_;
    }
}
