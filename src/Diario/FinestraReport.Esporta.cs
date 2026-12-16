using System.Text.RegularExpressions;
using Diario.Core;
using static Diario.Grafica;

namespace Diario;

/// <summary>Esportazione Excel, registro, bozza mail, attività scelte e calendario (Start-Export e seguenti).</summary>
sealed partial class FinestraReport
{
    string NomeFile => Regex.Replace(m.NomeOperatore, "[\\\\/:*?\"<>|]", "_");

    List<Riga> RigheVisibili()
    {
        var out_ = new List<Riga>();
        if (g.Filtrata is null) return out_;
        foreach (System.Data.DataRow r in g.Filtrata.Rows) if (V!.Riga(Convert.ToString(r["Id"]) ?? "") is { } x) out_.Add(x);
        return out_;
    }

    Riepiloghi Riepiloghi(IReadOnlyList<Riga> righe, DateTime giorno) =>
        Esportazione.CalcolaRiepiloghi(righe, m.Archivio.OreEffettuate(giorno, d => m.CalcolaReport(m.Dati(d))), m.Archivio.OrePreventivo());

    List<IReadOnlyDictionary<string, string>> LogInvii() => [.. m.Archivio.Tabella("log_invii.csv", Esportazione.ColLogInvii)];

    void SalvaCome()
    {
        using var dlg = new SaveFileDialog
        {
            Filter = "Cartella di lavoro Excel (*.xlsx)|*.xlsx", InitialDirectory = txtCartella.Text,
            FileName = "SAFETIA Diario del giorno Risultati " + NomeFile + " " + DateTime.Now.ToString("yyyy-MM-dd_HH-mm") + ".xlsx",
        };
        if (dlg.ShowDialog(this) == DialogResult.OK) Esporta(dlg.FileName, false);
    }

    string? Destinatari()
    {
        var chk = Esportazione.ControllaDestinatari(txtDest.Text);
        if (chk.Scartati.Count > 0) { Sicuro.Info("Indirizzi non validi, da correggere:\n" + string.Join("\n", chk.Scartati), MessageBoxIcon.Warning); return null; }
        if (chk.Validi.Count == 0) { Sicuro.Info("Scrivere l'indirizzo del destinatario nel campo A: (es. il proprio responsabile).", MessageBoxIcon.Warning); return null; }
        return string.Join("; ", chk.Validi);
    }

    string? Casella()
    {
        var c = Dialoghi.SceltaCasella(m, false, this);
        lblCasella.Text = m.Imp.CasellaMail != "" ? m.Imp.CasellaMail : "(da scegliere)";
        if (c == "") { Sicuro.Info("Scegliere la casella di Outlook da cui inviare (tasto Cambia casella).", MessageBoxIcon.Warning); return null; }
        return c;
    }

    /// <summary>Start-Export: Excel del giorno e registro; con conMail anche il controllo e la bozza in Outlook.</summary>
    void Esporta(string? percorsoScelto, bool conMail)
    {
        if (OutlookOccupato) { Sicuro.Info("Operazione già in corso."); return; }
        SalvaDati();
        if (V!.Dati.Data == m.C.Giorno) m.Salva();
        var righe = RigheVisibili();
        var rep = V.Report;
        if (righe.Count == 0) { Sicuro.Info("Nessuna attività registrata per il giorno scelto."); return; }
        var nome = m.NomeOperatore;
        var giorno = V.Dati.Data;
        string? dest = null, corpo = null, casella = null;
        if (conMail)
        {
            // 1) attività estranee al lavoro per SAFETIA: righe rosse da approvare, modificare o eliminare
            var dv = Controlli.DaVerificare(rep.Righe);
            if (dv.Count > 0)
            {
                Aggiorna();
                foreach (var tb in g.Filtri.Values) if (tb.Text != "") tb.Text = "";
                var esito = Dialoghi.ControlloPersonali(dv, this);
                if (esito.Scelta == "elimina")
                {
                    // spuntate eliminate, non spuntate approvate come lavoro, poi si prosegue con l'invio
                    var appr = esito.NonScelti.Select(V.Riga).OfType<Riga>().ToList();
                    if (appr.Count > 0) { Avvisi(V.Approva(appr)); SalvaDati(); Aggiorna(); }
                    if (esito.Scelti.Count > 0) Elimina([.. esito.Scelti], true);
                    App.Log("Controllo prima dell'invio: eliminate " + esito.Scelti.Count + ", approvate " + esito.NonScelti.Count);
                    Esporta(percorsoScelto, conMail);
                    return;
                }
                if (esito.Scelta == "modifica")
                {
                    SelezionaRighe(esito.Scelti);
                    Stato("Modificare i testi delle righe selezionate (un clic sulla cella), poi premere di nuovo \"Vedi bozza e-mail e poi invia\".", RossoChiaro);
                }
                else Stato("Invio annullato: righe da verificare " + dv.Count + " (in rosso).", RossoChiaro);
                return;
            }
            dest = Destinatari(); if (dest is null) return;
            casella = Casella(); if (casella is null) return;
            // 2) domanda finale all'operatore
            var rf = Report.Ripartizione(righe);
            var giaInv = Esportazione.InvioGiorno(LogInvii(), giorno, m.Imp.UltimoInvioGiorno, m.Imp.UltimoInvio);
            var dom = (giaInv != "" ? "ATTENZIONE: il Diario del " + giorno.ToString("dd/MM/yyyy") + " è già stato inviato (" + giaInv.Replace("T", " ore ") + "). Si può inviare di nuovo.\n\n" : "") +
                "Hai controllato il report e eliminato le righe che non vuoi inviare?\n\nGiorno: " + giorno.ToString("dd/MM/yyyy") + "\nTempo lavorato: " + Testo.Durata3(rf.Lavoro) +
                "\nTempo fatturato al cliente: " + Testo.Durata3(rf.Cliente) + " (" + rf.PercCliente.ToString("0.#", It) + "%)\nTempo addebitato a SAFETIA: " + Testo.Durata3(rf.Safetia) +
                "\n\nDa: " + casella + "\nA: " + dest;
            if (MessageBox.Show(this, dom, App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            { statoLbl.Text = "Invio annullato: il report non è stato inviato."; return; }
            App.Log("Report confermato dall'operatore per l'invio: " + giorno.ToString("yyyy-MM-dd"));
            corpo = Esportazione.CorpoMail(righe, rep, giorno, nome, Riepiloghi(righe, giorno), V.Piani, App.Intestazione(m.Imp));
            m.Imp.Destinatario = txtDest.Text.Trim(); m.Imp.AllegaExcel = chkAllega.Checked;
        }
        var cartella = txtCartella.Text.Trim();
        if (cartella == "") { Sicuro.Info("Indicare la cartella di salvataggio.", MessageBoxIcon.Warning); return; }
        Directory.CreateDirectory(cartella);
        m.Imp.CartellaExport = cartella; m.SalvaImpostazioni();
        var ora = DateTime.Now; var ts = ora.ToString("yyyy-MM-dd_HH-mm"); var iso = ora.ToString("yyyy-MM-ddTHH:mm");
        var percorso = percorsoScelto ?? Path.Combine(cartella, "Diario del giorno " + giorno.ToString("yyyy-MM-dd") + " " + NomeFile + " (esportato " + ts + ").xlsx");
        Stato("Scrittura del file Excel...", ArancioChiaro); progress.Value = 20; Application.DoEvents();
        try { m.Archivio.SalvaRiepilogoRS(giorno, rep); } catch { }
        var rp = Riepiloghi(righe, giorno);
        Xlsx.Scrivi(percorso, Esportazione.FogliReport(righe, rep, rp, giorno, nome, iso, cartella, V.Piani, App.Intestazione(m.Imp), txtOggetto.Text, LogInvii()));
        progress.Value = 50;
        var avvisoReg = Registro(righe, giorno, nome, iso, cartella);
        if (avvisoReg != "") App.Log(avvisoReg);
        m.Imp.UltimoExport = iso; m.SalvaImpostazioni();
        App.Log("Export: " + percorso);
        if (!conMail)
        {
            progress.Value = 100; Stato("Export completato: " + percorso, Verdino);
            var msg = "Export completato:\n" + percorso + "\n\nRegistro unico aggiornato: Diario - registro.xlsx" + (avvisoReg != "" ? "\n\nATTENZIONE: " + avvisoReg : "") + "\n\nAprire la cartella?";
            if (MessageBox.Show(this, msg, App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + percorso + "\"");
            return;
        }
        // la mail si apre come bozza in Outlook: l'operatore la controlla e preme Invia
        AvviaOutlook(new ParametriOutlook(casella!, dest!, txtOggetto.Text, corpo!, chkAllega.Checked ? [percorso] : [], righe.Count.ToString(), Report: true, Giorno: giorno.ToString("yyyy-MM-dd")), "Report attività");
    }

    /// <summary>Update-RegistroEsportazioni: "" oppure l'avviso da mostrare.</summary>
    string Registro(IEnumerable<Riga> righe, DateTime giorno, string nome, string iso, string cartella)
    {
        var col = Esportazione.ColRegistro;
        var ses = m.Archivio.Sessione(giorno);
        var reg = Esportazione.AggiornaRegistro(m.Archivio.Tabella("registro_esportazioni.csv", col), giorno.ToString("yyyy-MM-dd"), Esportazione.RigheRegistro(righe, giorno, nome, iso, ses), ses);
        m.Archivio.SalvaTabella("registro_esportazioni.csv", col, reg);
        if (File.Exists(Path.Combine(cartella, "~$Diario - registro.xlsx"))) return "Registro non aggiornato: il file è aperto in Excel. Chiuderlo: si aggiornerà alla prossima esportazione.";
        try { Xlsx.Scrivi(Path.Combine(cartella, "Diario - registro.xlsx"), Esportazione.FogliRegistro([.. reg], nome, iso, cartella, App.Intestazione(m.Imp))); }
        catch (Exception e) { return "Registro non aggiornato: " + e.Message; }
        return "";
    }

    /// <summary>Start-MailScelte: le sole attività spuntate, per il gestionale.</summary>
    void MailScelte()
    {
        if (OutlookOccupato) { Sicuro.Info("Operazione già in corso."); return; }
        var righe = V!.Report.Righe.Where(r => selezionate.Contains(r.Id) && !Catalogo.NonLavoro(r.Tipo)).ToList();
        if (righe.Count == 0) { Sicuro.Info("Spuntare nella colonna \"Scegli\" le attività da inviare (clic sull'intestazione = tutte)."); return; }
        var dest = Destinatari(); if (dest is null) return;
        var casella = Casella(); if (casella is null) return;
        var (oggetto, corpo) = Esportazione.MailScelte(righe, m.NomeOperatore, App.Versione);
        AvviaOutlook(new ParametriOutlook(casella, dest, oggetto, corpo, [], righe.Count.ToString()), "Attività per Eduplanweb");
    }

    /// <summary>Start-CalendarioOutlook.</summary>
    void Calendario()
    {
        if (OutlookOccupato) { Sicuro.Info("Operazione già in corso."); return; }
        var giorno = V!.Dati.Data;
        var ap = Report.Appuntamenti(V.Report.Righe, giorno);
        if (ap.Count == 0) { Sicuro.Info("Nessuna attività da copiare nel calendario."); return; }
        var casella = Dialoghi.SceltaCasella(m, false, this);
        if (casella == "") { Sicuro.Info("Scegliere la casella di Outlook (tasto Cambia casella).", MessageBoxIcon.Warning); return; }
        var lunghi = ap.Count(a => !a.Oggetto.StartsWith("Diario: attività brevi"));
        var msg = "Copiare nel calendario di Outlook (" + casella + ") le attività del " + giorno.ToString("dd/MM/yyyy") + "?\n\n- " + lunghi + " appuntamenti per le attività di almeno 1 ora\n" +
            (ap.Count > lunghi ? "- 1 appuntamento dalle 18:00 alle 18:30 con le attività più brevi\n" : "") + "\nGli appuntamenti già copiati non vengono duplicati.";
        if (MessageBox.Show(this, msg, App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
        AvviaOutlook(new ParametriOutlook(casella, "calendario Outlook", "Calendario " + giorno.ToString("yyyy-MM-dd"), "", [], ap.Count.ToString(), Calendario: true, Appuntamenti: ap, GiornoCalendario: giorno), "Calendario Outlook");
    }

    /// <summary>Start-MailOutlook / Update-Export: Outlook su un thread STA a parte, avanzamento nella barra di stato.</summary>
    async void AvviaOutlook(ParametriOutlook p, string cosa)
    {
        OutlookOccupato = true; btnMail.Enabled = false;
        Stato("Preparazione...", ArancioChiaro); progress.Value = 0;
        var st = new StatoOutlook(); var inizio = DateTime.Now;
        using var t = new System.Windows.Forms.Timer { Interval = 300 };
        t.Tick += (_, _) => { progress.Value = Math.Clamp(st.Perc, 0, 100); statoLbl.Text = st.Testo; tempoLbl.Text = (DateTime.Now - inizio).TotalSeconds.ToString("0.0", It) + " s"; };
        t.Start();
        try { await Outlook.Esegui(p.Calendario ? Outlook.Calendario : Outlook.Mail, p, st); }
        finally { t.Stop(); OutlookOccupato = false; btnMail.Enabled = !pnlInfo.Visible; }
        progress.Value = Math.Clamp(st.Perc, 0, 100);
        var esito = st.Errore is { } err ? "Errore: " + err : st.Mail ?? "";
        var col = Esportazione.ColLogInvii;
        var l = m.Archivio.Tabella("log_invii.csv", col);
        l.Add(new Dictionary<string, string>
        {
            ["DataOra"] = DateTime.Now.ToString("yyyy-MM-ddTHH:mm"), ["Mittente"] = p.Mittente, ["Destinatario"] = p.Destinatari, ["Oggetto"] = p.Oggetto, ["Righe"] = p.Righe,
            ["Allegato"] = string.Join("; ", p.Allegati.Where(a => a != "").Select(Path.GetFileName)), ["Esito"] = esito, ["Giorno"] = p.Report ? p.Giorno : "",
        });
        m.Archivio.SalvaTabella("log_invii.csv", col, l);
        if (st.Errore is not null)
        {
            if (st.Dettaglio is { } det) App.Log("Dettaglio invio: " + det);
            Stato("Errore", RossoChiaro);
            App.Log("ERRORE " + cosa + ": " + st.Errore);
            MessageBox.Show(this, "Operazione: " + cosa + "\n\n" + st.Errore + "\n\nSe la mail era già stata creata è nelle Bozze di Outlook.\n\nDettaglio nel file di log:\n" + App.FileLog,
                App.Nome, MessageBoxButtons.OK, MessageBoxIcon.Error);
            return;
        }
        Stato(cosa + ": " + st.Mail + " da " + p.Mittente + " a " + p.Destinatari, Verdino);
        App.Log(cosa + ": " + st.Mail + " - " + p.Oggetto);
        if (p.Report) { m.Imp.UltimoInvio = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss"); m.Imp.UltimoInvioGiorno = p.Giorno; m.SalvaImpostazioni(); }
        if (p.Calendario) Sicuro.Info("Calendario Outlook: " + st.Mail + ".");
        else Sicuro.Info(cosa + ": bozza aperta in Outlook.\nControllarla e premere Invia in Outlook.\nDa: " + p.Mittente + "\nA: " + p.Destinatari);
    }
}
