using System.Globalization;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace Diario.Core;

public sealed record Destinatari(List<string> Validi, List<string> Scartati);
public sealed record RiepilogoRS(string RS, double Secondi, double Oggi, double Effettuato, double? Preventivo, double? Residuo);
public sealed record RiepilogoTipo(string Tipo, double Secondi, int Minuti);
public sealed record Riepiloghi(List<RiepilogoRS> RS, List<RiepilogoTipo> Tipo);

/// <summary>Dati fissi che compaiono negli output (revisione, testi, soglie).</summary>
public sealed record Intestazione(string Revisione, string DataRev, string TestoMail, double SogliaRossa, double SogliaVerde, string Copyright = "");

/// <summary>Corpo della mail, fogli Excel e registro delle esportazioni: stessi testi e stessi fogli dello script.</summary>
public static class Esportazione
{
    static readonly CultureInfo It = CultureInfo.GetCultureInfo("it-IT");
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    public static readonly string[] ColLogInvii = ["DataOra", "Mittente", "Destinatario", "Oggetto", "Righe", "Allegato", "Esito", "Giorno"];
    public static readonly string[] ColRegistro = ["Data", "Priorita", "OraInizio", "OraFine", "Secondi", "Tipo", "RS", "Attivita", "Documenti", "Capo", "Operatore", "Esportato", "Sessione"];
    static readonly Dictionary<string, string> ColoriP = new() { ["A"] = "#C00000", ["B"] = "#E94E1B", ["C"] = "#F2C200", ["D"] = "#2F75B5", ["E"] = "#808080" };

    public static string Html(string? t) => WebUtility.HtmlEncode(t ?? "");
    static string Si(string? capo) => Ps.Eq(capo, "SI") ? "SI" : "NO";
    static string Inv0(double v) => v.ToString(Inv);

    public static Destinatari ControllaDestinatari(string? testo)
    {
        var ok = new List<string>(); var scarti = new List<string>();
        foreach (var x in Regex.Split(testo ?? "", "[;,]"))
        {
            var a = x.Trim(); if (a == "") continue;
            if (Ps.Match(a, @"^[^@\s]+@[^@\s]+\.[^@\s]+$")) { if (!ok.Any(o => string.Equals(o, a, StringComparison.OrdinalIgnoreCase))) ok.Add(a); }
            else scarti.Add(a);
        }
        return new Destinatari(ok, scarti);
    }

    /// <summary>Evita che Excel scambi un testo per una formula.</summary>
    public static string TestoCella(string? t) => t is { Length: > 0 } && "=+-@".Contains(t[0]) ? "'" + t : t ?? "";

    /// <summary>Tabella semplice (una riga per attività) più lo stesso contenuto come testo con campi separati da ;.</summary>
    public static string TabellaAttivita(IEnumerable<Riga> righe)
    {
        const string th = "<th style=\"background:#E94E1B;color:#FFFFFF;padding:5px 8px;border:1px solid #C8401A;text-align:left\">";
        const string td = "<td style=\"padding:4px 8px;border:1px solid #D6D6D6;vertical-align:top\">";
        string[] col = ["Data", "Ora inizio", "Ora fine", "Durata minuti", "Durata HH:MM:SS", "Priorita", "Tipo attivita", "Ragione sociale", "Attivita svolta", "Miei appunti", "In capo a Safetia"];
        var sb = new StringBuilder("<table style=\"border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt\"><tr>");
        foreach (var h in col) sb.Append(th + h + "</th>");
        sb.Append("</tr>");
        var txt = new StringBuilder();
        txt.AppendLine(string.Join(";", col));
        foreach (var r in righe.OrderBy(r => r.Inizio))
        {
            var sec = r.Secondi();
            string[] v = [r.Inizio.ToString("yyyy-MM-dd", Inv), r.Inizio.ToString("HH:mm", Inv), r.Fine.ToString("HH:mm", Inv), ((int)Math.Round(sec / 60.0)).ToString(Inv), Testo.Durata3(sec),
                r.Priorita, r.Tipo, r.RS, r.Attivita, r.Documenti, Si(r.Capo)];
            sb.Append("<tr>");
            foreach (var x in v) sb.Append(td + Html(x) + "</td>");
            sb.Append("</tr>");
            txt.AppendLine(string.Join(";", v.Select(x => Regex.Replace(x ?? "", "[;\r\n]+", " ").Trim())));
        }
        sb.Append("</table>");
        var pre = "<p style=\"font-family:Segoe UI,Arial,sans-serif;font-size:9pt;color:#555555;margin:12px 0 2px 0\">Dati in formato testo (una riga per attività, campi separati da ;):</p>" +
            "<pre style=\"font-family:Consolas,Courier New,monospace;font-size:9pt;background:#F5F5F5;border:1px solid #D6D6D6;padding:6px\">" + Html(txt.ToString()) + "</pre>";
        return sb + pre;
    }

    /// <summary>Per ragione sociale: oggi, effettuate finora, da preventivo, residue. Per tipo: durata e minuti.</summary>
    public static Riepiloghi CalcolaRiepiloghi(IReadOnlyList<Riga> righe, IReadOnlyDictionary<string, double> effettuate, IReadOnlyDictionary<string, double> preventivo)
    {
        var rs = Report.RiepilogoPer(righe, r => r.RS).Select(x =>
        {
            var k = x.Chiave.ToLower();
            var e = effettuate.TryGetValue(k, out var ef) ? ef / 3600.0 : x.Secondi / 3600.0;
            double? p = preventivo.TryGetValue(k, out var pv) ? pv : null;
            return new RiepilogoRS(x.Chiave, x.Secondi, Math.Round(x.Secondi / 3600.0, 2), Math.Round(e, 2), p, p is double pp ? Math.Round(pp - e, 2) : null);
        }).ToList();
        var tp = Report.RiepilogoPer(righe, r => r.Tipo, "Varie").Select(x => new RiepilogoTipo(x.Chiave, x.Secondi, (int)Math.Round(x.Secondi / 60.0))).ToList();
        return new Riepiloghi(rs, tp);
    }

    static readonly string[] Segnaposto = ["Nome", "Data", "Righe", "Tabella"];

    /// <summary>Get-CorpoMail: testo dell'operatore con riquadri, tabelle e dettaglio attività.</summary>
    public static string CorpoMail(IReadOnlyList<Riga> righe, ReportGiorno rep, DateTime giorno, string nome, Riepiloghi riep, IReadOnlyList<PianoCalcolato> piani, Intestazione i)
    {
        var testo = i.TestoMail ?? "";
        foreach (Match m in Regex.Matches(testo, @"\{(\w+)\}"))
            if (!Ps.In(m.Groups[1].Value, Segnaposto))
                throw new InvalidOperationException("Nel testo della mail c'è il segnaposto {" + m.Groups[1].Value + "} che il programma non conosce. Correggerlo con il pulsante Testo mail.");
        var sb = new StringBuilder("<table style=\"border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt\">");
        sb.Append("<tr>");
        foreach (var h in new[] { "Priorità", "Ora inizio", "Ora fine", "HH:MM:SS impiegati", "Tipo attività", "Ragione sociale", "Attività svolta", "Miei appunti", "In capo a Safetia" })
            sb.Append("<th style=\"background:#E94E1B;color:#FFFFFF;padding:6px 8px;border:1px solid #C8401A;text-align:left\">" + Html(h) + "</th>");
        sb.Append("</tr>");
        int n = 0;
        foreach (var r in righe)
        {
            var nl = Catalogo.NonLavoro(r.Tipo);
            var fondo = nl ? "#ECECEC" : Ps.Match(r.Tipo, "^Telefonata") ? "#E2EEFB" : n % 2 == 1 ? "#F7F7F7" : "#FFFFFF";
            var col = nl ? "#777777" : "#222222";
            var td = "<td style=\"padding:5px 8px;border:1px solid #D6D6D6;background:" + fondo + ";color:" + col + "\">";
            var tdp = ColoriP.TryGetValue(r.Priorita ?? "", out var cp)
                ? "<td style=\"padding:5px 8px;border:1px solid #D6D6D6;text-align:center;font-weight:bold;background:" + cp + ";color:" + (Ps.Eq(r.Priorita, "C") ? "#000000" : "#FFFFFF") + "\">"
                : td;
            var (h1, h2) = Testo.OraGrassetto(Testo.Durata3(r.Secondi()));
            sb.Append("<tr>" + tdp + r.Priorita + "</td>" + td + r.Inizio.ToString("HH:mm", Inv) + "</td>" + td + r.Fine.ToString("HH:mm", Inv) + "</td>" + td + "<b>" + h1 + "</b>" + h2 + "</td>" +
                td + Html(Catalogo.IconaTipo(r.Tipo) + " " + r.Tipo) + "</td>" + td + Html(r.RS) + "</td>" + td + Html(r.Attivita) + "</td>" +
                td + Html(r.Documenti) + "</td>" + td + Si(r.Capo) + "</td></tr>");
            n++;
        }
        sb.Append("</table>");
        var rf = Report.Ripartizione(righe);
        var colF = Report.Soglia(rf.PercCliente, i.SogliaRossa, i.SogliaVerde) switch { "rosso" => "#C00000", "arancione" => "#E68C00", _ => "#008C3C" };
        var riepilogo = new StringBuilder("<table style=\"border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:8px 0 12px 0\"><tr>");
        foreach (var (t, v, c) in new[]
        {
            ("TEMPO LAVORATO OGGI", Testo.Durata3(rf.Lavoro), "#4A4A49"),
            ("TEMPO FATTURATO AL CLIENTE", Testo.Durata3(rf.Cliente) + " - " + rf.PercCliente.ToString("0.#", It) + "% (obiettivo " + Inv0(i.SogliaVerde) + "%)", colF),
            ("TEMPO ADDEBITATO A SAFETIA", Testo.Durata3(rf.Safetia) + " - " + rf.PercSafetia.ToString("0.#", It) + "%", "#4A4A49"),
            ("Pausa", Testo.Durata3(rep.Pausa), "#4A4A49"),
            ("Telefonate", rep.NTelefonate + " (" + Testo.Durata3(rep.Telefonate) + ")", "#4A4A49"),
            ("Totale giornata", Testo.Durata3(rep.Totale), "#4A4A49"),
        })
            riepilogo.Append("<td style=\"background:" + c + ";color:#FFFFFF;padding:6px 12px;border:2px solid #FFFFFF\"><span style=\"font-size:8pt\">" + t + "</span><br><b style=\"font-size:12pt\">" + v + "</b></td>");
        riepilogo.Append("</tr></table>");
        const string th = "<th style=\"background:#4A4A49;color:#FFFFFF;padding:5px 8px;border:1px solid #333333;text-align:left\">";
        const string tdx = "<td style=\"padding:4px 8px;border:1px solid #D6D6D6\">";
        static string Num(double? v) => v is double d ? d.ToString("#,##0.00", It) : "-";
        var t1 = new StringBuilder("<p style=\"font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:10px 0 4px 0\"><b>Ore per ragione sociale</b></p><table style=\"border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt\"><tr>" +
            th + "Ragione sociale</th>" + th + "Oggi [h]</th>" + th + "Effettuato [h]</th>" + th + "Da preventivo [h]</th>" + th + "Residuo [h]</th></tr>");
        foreach (var x in riep.RS)
        {
            var res = x.Residuo is < 0 ? "<td style=\"padding:4px 8px;border:1px solid #D6D6D6;background:#FACDCD\">" : tdx;
            t1.Append("<tr>" + tdx + Html(x.RS) + "</td>" + tdx + Num(x.Oggi) + "</td>" + tdx + Num(x.Effettuato) + "</td>" + tdx + Num(x.Preventivo) + "</td>" + res + Num(x.Residuo) + "</td></tr>");
        }
        t1.Append("</table>");
        var t2 = new StringBuilder("<p style=\"font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:10px 0 4px 0\"><b>Riepilogo per tipo di attività</b></p><table style=\"border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt\"><tr>" +
            th + "Tipo di attività</th>" + th + "HH:MM:SS</th>" + th + "Minuti</th></tr>");
        foreach (var x in riep.Tipo) t2.Append("<tr>" + tdx + Html(Catalogo.IconaTipo(x.Tipo) + " " + x.Tipo) + "</td>" + tdx + Testo.Durata3(x.Secondi) + "</td>" + tdx + x.Minuti + "</td></tr>");
        t2.Append("</table>");
        var t3 = new StringBuilder();
        if (piani.Count > 0)
        {
            t3.Append("<p style=\"font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:10px 0 4px 0\"><b>Attività pianificate: previsto e consuntivo</b></p><table style=\"border-collapse:collapse;font-family:Segoe UI,Arial,sans-serif;font-size:10pt\"><tr>" +
                th + "Priorità</th>" + th + "Ragione sociale</th>" + th + "Che cosa</th>" + th + "Tempo presunto</th>" + th + "Tempo consuntivo</th>" + th + "Orario</th>" + th + "Stato</th></tr>");
            foreach (var p in piani.OrderBy(p => Testo.Rango(p.Priorita)))
            {
                var tp = ColoriP.TryGetValue(p.Priorita ?? "", out var cp)
                    ? "<td style=\"padding:4px 8px;border:1px solid #D6D6D6;text-align:center;font-weight:bold;background:" + cp + ";color:" + (Ps.Eq(p.Priorita, "C") ? "#000000" : "#FFFFFF") + "\">"
                    : tdx;
                var ora = p.Inizio is DateTime pi ? pi.ToString("HH:mm", Inv) + " - " + p.Fine!.Value.ToString("HH:mm", Inv) : "-";
                t3.Append("<tr>" + tp + p.Priorita + "</td>" + tdx + Html(p.RS) + "</td>" + tdx + Html(p.Attivita) + "</td>" + tdx + Testo.FormatMinuti(p.Presunto) + "</td>" + tdx +
                    (p.Consuntivo > 0 ? Testo.Durata3(p.Consuntivo) : "-") + "</td>" + tdx + ora + "</td>" + tdx + Html(p.Stato) + "</td></tr>");
            }
            t3.Append("</table>");
        }
        const string det = "<p style=\"font-family:Segoe UI,Arial,sans-serif;font-size:10pt;margin:10px 0 4px 0\"><b>Dettaglio attività</b></p>";
        var tabella = riepilogo.ToString() + t3 + t1 + t2 + det + TabellaAttivita(righe.Where(r => !Ps.Eq(r.Tipo, "Pianificata")));
        var tt = Html(testo).Replace("{Nome}", Html(nome)).Replace("{Data}", giorno.ToString("dd/MM/yyyy", Inv)).Replace("{Righe}", righe.Count.ToString(Inv));
        tt = Regex.Replace(tt, "\r?\n", "<br>");
        tt = tt.Contains("{Tabella}") ? tt.Replace("{Tabella}", tabella) : tt + "<br>" + tabella;
        var piede = "<p style=\"font-family:Segoe UI,Arial,sans-serif;font-size:8pt;color:#777777\">SAFETIA - Diario del giorno - Revisione: " + i.Revisione + " " + i.DataRev + ". Report verificato dall'operatore prima dell'invio.</p>";
        return "<div style=\"font-family:Segoe UI,Arial,sans-serif;font-size:10pt\">" + tt + "</div>" + piede + "<br>";
    }

    /// <summary>Mail con le sole attività spuntate (per il gestionale): oggetto e corpo.</summary>
    public static (string Oggetto, string Corpo) MailScelte(IReadOnlyList<Riga> righe, string nome, string revisione)
    {
        var ini = righe.Min(r => r.Inizio); var fin = righe.Max(r => r.Fine);
        var oggetto = "Invio attività svolte da inserire a gestionale Eduplanweb del " + ini.ToString("yyyy-MM-dd", Inv) + " dalle ore " + ini.ToString("HH:mm", Inv) + " alle ore " + fin.ToString("HH:mm", Inv);
        var corpo = "<div style=\"font-family:Segoe UI,Arial,sans-serif;font-size:10pt\"><p>Attività svolte da inserire nel gestionale Eduplanweb.<br>Operatore: " + Html(nome) + " - Attività: " + righe.Count + "</p>" +
            TabellaAttivita(righe) + "<p style=\"font-size:8pt;color:#777777\">SAFETIA - Diario del giorno - Revisione: " + revisione + "</p></div><br>";
        return (oggetto, corpo);
    }

    public static string StileRiga(string? tipo, string base_)
    {
        if (Catalogo.NonLavoro(tipo)) return base_ == "Ora" ? "OraP" : base_ == "Durata" ? "DurataP" : "TestoP";
        if (Ps.Match(tipo, "^Telefonata")) return base_ == "Ora" ? "OraT" : base_ == "Durata" ? "DurataT" : "TestoT";
        return base_;
    }

    static Cella C(object? v, string s = "Normale") => Xlsx.C(v, s);
    static string StileP(string pr, string altrimenti) => Regex.IsMatch(pr ?? "", "^[A-Ea-e]$") ? "P" + pr!.ToUpperInvariant() : altrimenti;

    /// <summary>New-FogliReport: foglio del giorno, impostazioni e (se presente) registro degli invii.</summary>
    public static List<Foglio> FogliReport(IReadOnlyList<Riga> righe, ReportGiorno rep, Riepiloghi rp, DateTime giorno, string nome, string iso, string cartella,
        IReadOnlyList<PianoCalcolato> piani, Intestazione i, string oggetto, IReadOnlyList<IReadOnlyDictionary<string, string>> logInvii)
    {
        var fr = new List<IReadOnlyList<Cella?>?>();
        void Add(params Cella?[] c) => fr.Add(c);
        Add(C("SAFETIA - Diario del giorno", "Titolo"));
        Add(C("Revisione: " + i.Revisione + " " + i.DataRev, "Grigio"));
        Add(C("Ultimo export: " + iso, "Grigio"));
        Add(C("Operatore: " + nome + "  -  Giorno: " + giorno.ToString("dd/MM/yyyy", Inv), "Grassetto"));
        var rf = Report.Ripartizione(righe);
        Add(C("TEMPO LAVORATO OGGI " + Testo.Durata3(rf.Lavoro) + "  -  TEMPO FATTURATO AL CLIENTE " + Testo.Durata3(rf.Cliente) + " (" + rf.PercCliente.ToString("0.#", It) + "%, obiettivo " + Inv0(i.SogliaVerde) +
            "%)  -  TEMPO ADDEBITATO A SAFETIA " + Testo.Durata3(rf.Safetia) + " (" + rf.PercSafetia.ToString("0.#", It) + "%)", "Grassetto"));
        Add(C("Pausa " + Testo.Durata3(rep.Pausa) + "  -  Telefonate " + rep.NTelefonate + " (" + Testo.Durata3(rep.Telefonate) + ")  -  Totale giornata " + Testo.Durata3(rep.Totale), "Grigio"));
        fr.Add(null);
        Add([.. new[] { "Priorità", "Ora inizio", "Ora fine", "HH:MM:SS impiegati", "Tipo attività", "Ragione sociale", "Attività svolta", "Miei appunti", "In capo a Safetia" }.Select(h => C(h, "Intestazione"))]);
        foreach (var r in righe)
        {
            var pr = r.Priorita ?? "";
            string T(string b) => StileRiga(r.Tipo, b);
            Add(C(pr, StileP(pr, T("Testo"))), C(r.Inizio.TimeOfDay.TotalDays, T("Ora")), C(r.Fine.TimeOfDay.TotalDays, T("Ora")),
                C(r.Secondi() / 86400.0, T("Durata")), C(Catalogo.IconaTipo(r.Tipo) + " " + r.Tipo, T("Testo")),
                C(r.RS, T("Testo")), C(r.Attivita, T("Testo")), C(r.Documenti, T("Testo")), C(Si(r.Capo), T("Testo")));
        }
        var ps = piani.OrderBy(p => Testo.Rango(p.Priorita)).ToList();
        if (ps.Count > 0)
        {
            fr.Add(null); Add(C("Attività pianificate: previsto e consuntivo", "TestoG"));
            Add([.. new[] { "Priorità", "Ragione sociale", "Che cosa", "Tempo presunto", "Tempo consuntivo", "Orario", "Stato" }.Select(h => C(h, "Intestazione"))]);
            foreach (var p in ps)
            {
                var pr = p.Priorita ?? "";
                Add(C(pr, StileP(pr, "Testo")), C(p.RS, "Testo"), C(p.Attivita, "Testo"), C(p.Presunto / 1440.0, "OreMin"), C(p.Consuntivo / 86400.0, "Durata"),
                    C(p.Inizio is DateTime pi ? pi.ToString("HH:mm", Inv) + " - " + p.Fine!.Value.ToString("HH:mm", Inv) : "", "Testo"), C(p.Stato, "Testo"));
            }
        }
        fr.Add(null); Add(C("Ore per ragione sociale", "TestoG"));
        Add([.. new[] { "Ragione sociale", "HH:MM:SS oggi", "Oggi [h]", "Effettuato [h]", "Da preventivo [h]", "Residuo [h]" }.Select(h => C(h, "Intestazione"))]);
        foreach (var x in rp.RS)
            Add(C(x.RS, "Testo"), C(x.Secondi / 86400.0, "Durata"), C(x.Oggi, "Decimali"), C(x.Effettuato, "Decimali"), C(x.Preventivo, "Decimali"), C(x.Residuo, "DecRosso"));
        fr.Add(null); Add(C("Riepilogo per tipo di attività", "TestoG"));
        Add(C("Tipo di attività", "Intestazione"), C("HH:MM:SS", "Intestazione"), C("Minuti", "Intestazione"));
        foreach (var x in rp.Tipo) Add(C(Catalogo.IconaTipo(x.Tipo) + " " + x.Tipo, "Testo"), C(x.Secondi / 86400.0, "Durata"), C((double)x.Minuti, "Intero"));

        var imp = new List<IReadOnlyList<Cella?>?>
        {
            new[] { C("SAFETIA - Diario del giorno - Impostazioni", "Titolo") },
            new[] { C("Revisione: " + i.Revisione + " " + i.DataRev, "Grigio") },
            new[] { C("Cartella di salvataggio", "Grassetto"), C(cartella) },
            new[] { C("Ultimo export:", "Grassetto"), C(iso) },
            new[] { C(i.Copyright, "Grigio") },
            new[] { C("Oggetto mail predefinito", "Grassetto"), C(oggetto) },
            new[] { C("Testo mail predefinito", "Grassetto"), C(i.TestoMail, "Testo") },
        };
        var fogli = new List<Foglio>
        {
            new("Report " + giorno.ToString("dd-MM-yyyy", Inv), fr, [10, 11, 11, 12, 30, 28, 55, 30, 11]),
            new("Impostazioni", imp, [28, 70]),
        };
        if (logInvii.Count > 0)
        {
            string[] c7 = ["DataOra", "Mittente", "Destinatario", "Oggetto", "Righe", "Allegato", "Esito"];
            var l = new List<IReadOnlyList<Cella?>?> { new[] { "Data e ora", "Mittente", "Destinatario", "Oggetto", "Righe", "Allegato", "Esito" }.Select(h => (Cella?)C(h, "Intestazione")).ToList() };
            foreach (var x in logInvii) l.Add(c7.Select(c => (Cella?)C(x.GetValueOrDefault(c, ""), "Testo")).ToList());
            fogli.Add(new Foglio("Log invii", l, [18, 26, 30, 45, 8, 40, 40]));
        }
        return fogli;
    }

    /// <summary>Update-Registro: le righe della stessa giornata e sessione sostituiscono le precedenti; ordine per data, priorità, ora.</summary>
    public static List<Dictionary<string, string>> AggiornaRegistro(IEnumerable<IReadOnlyDictionary<string, string>> registro, string giorno, IEnumerable<Dictionary<string, string>> nuove, string sessione = "")
    {
        static Dictionary<string, string> D(IReadOnlyDictionary<string, string> r) => new(r.ToDictionary(k => k.Key, k => k.Value), StringComparer.OrdinalIgnoreCase);
        var out_ = registro.Where(r => !(r.GetValueOrDefault("Data", "") == giorno && r.GetValueOrDefault("Sessione", "") == sessione)).Select(D).ToList();
        out_.AddRange(nuove.Select(n => D(n)));
        return [.. out_.OrderBy(r => r.GetValueOrDefault("Data", ""), StringComparer.Ordinal)
                       .ThenBy(r => Testo.Rango(r.GetValueOrDefault("Priorita", "")))
                       .ThenBy(r => r.GetValueOrDefault("OraInizio", ""), StringComparer.Ordinal)];
    }

    public static List<Dictionary<string, string>> RigheRegistro(IEnumerable<Riga> righe, DateTime giorno, string nome, string iso, string sessione) =>
        righe.Select(r => new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["Data"] = giorno.ToString("yyyy-MM-dd", Inv), ["Priorita"] = r.Priorita ?? "", ["OraInizio"] = r.Inizio.ToString("HH:mm:ss", Inv), ["OraFine"] = r.Fine.ToString("HH:mm:ss", Inv),
            ["Secondi"] = ((int)Math.Round(r.Secondi())).ToString(Inv), ["Tipo"] = r.Tipo ?? "", ["RS"] = r.RS ?? "", ["Attivita"] = r.Attivita ?? "", ["Documenti"] = r.Documenti ?? "",
            ["Capo"] = Si(r.Capo), ["Operatore"] = nome, ["Esportato"] = iso, ["Sessione"] = sessione,
        }).ToList();

    public static List<Foglio> FogliRegistro(IReadOnlyList<IReadOnlyDictionary<string, string>> reg, string nome, string iso, string cartella, Intestazione i)
    {
        var fr = new List<IReadOnlyList<Cella?>?>
        {
            new[] { C("SAFETIA - Diario del giorno - Registro delle esportazioni", "Titolo") },
            new[] { C("Revisione: " + i.Revisione + " " + i.DataRev, "Grigio") },
            new[] { C("Ultimo export: " + iso + "  -  Operatore: " + nome, "Grigio") },
            null,
            new[] { "Data", "Priorità", "Ora inizio", "Ora fine", "HH:MM:SS impiegati", "Tipo attività", "Ragione sociale", "Attività svolta", "Miei appunti", "In capo a Safetia", "Operatore", "Esportato il" }.Select(h => (Cella?)C(h, "Intestazione")).ToList(),
        };
        foreach (var x in reg)
        {
            string V(string k) => x.GetValueOrDefault(k, "");
            var d = DateTime.ParseExact(V("Data"), "yyyy-MM-dd", Inv);
            var ti = Testo.OraTesto(V("OraInizio")); var tf = Testo.OraTesto(V("OraFine"));
            var pr = V("Priorita"); var tipo = V("Tipo");
            string T(string b) => StileRiga(tipo, b);
            fr.Add(new Cella?[]
            {
                C(d.ToString("dd/MM/yyyy", Inv), "Testo"), C(pr, StileP(pr, T("Testo"))),
                C(ti?.TotalDays, T("Ora")), C(tf?.TotalDays, T("Ora")),
                C((double.TryParse(V("Secondi"), NumberStyles.Float, Inv, out var s) ? s : 0) / 86400.0, T("Durata")), C(Catalogo.IconaTipo(tipo) + " " + tipo, T("Testo")),
                C(V("RS"), T("Testo")), C(V("Attivita"), T("Testo")), C(V("Documenti"), T("Testo")),
                C(V("Capo"), T("Testo")), C(V("Operatore"), T("Testo")), C(V("Esportato"), T("Testo")),
            });
        }
        var imp = new List<IReadOnlyList<Cella?>?>
        {
            new[] { C("Impostazioni", "Titolo") }, null,
            new[] { C("Cartella di salvataggio", "Grassetto"), C(cartella) },
            new[] { C("Ultimo export:", "Grassetto"), C(iso) },
        };
        return [new("Registro", fr, [11, 9, 10, 10, 11, 28, 28, 55, 30, 10, 22, 17]), new("Impostazioni", imp, [26, 70])];
    }

    /// <summary>Data e ora dell'ultimo invio del Diario di un giorno ("" se mai inviato).</summary>
    public static string InvioGiorno(IEnumerable<IReadOnlyDictionary<string, string>> log, DateTime d, string ultimoInvioGiorno, string ultimoInvio)
    {
        var g = d.ToString("yyyy-MM-dd", Inv); var ult = "";
        foreach (var x in log)
        {
            string V(string k) => x.GetValueOrDefault(k, "");
            if (Ps.Match(V("Esito"), "^Errore")) continue;
            if (V("Giorno") == g || Ps.Match(V("Oggetto"), "^" + Regex.Escape(g) + ".*Diario") || Ps.Match(V("Oggetto"), "^" + Regex.Escape(g) + ".*Report")) ult = V("DataOra");
        }
        if (ult == "" && ultimoInvioGiorno == g) ult = ultimoInvio;
        return ult;
    }
}
