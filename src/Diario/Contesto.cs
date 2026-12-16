using Diario.Core;

namespace Diario;

/// <summary>Icona vicino all'orologio, palette, schede e il timer "Varie" dello script (ogni secondo).</summary>
public sealed class Contesto : ApplicationContext
{
    readonly NotifyIcon tray;
    readonly SynchronizationContext ui;
    readonly RegisteredWaitHandle attesaMostra;
    readonly Motore motore;
    readonly ToolStripMenuItem sospendi;
    readonly FinestraReport fr;
    readonly Palette palette;
    readonly System.Windows.Forms.Timer varie = new() { Interval = 1000 };
    int secondi;
    volatile bool chiestoMostra;

    public Contesto(IstanzaUnica istanza, bool nascosto)
    {
        ui = SynchronizationContext.Current ?? new WindowsFormsSynchronizationContext();
        motore = new Motore();
        Migrazione.Pulisci(motore.Imp);
        motore.SalvaImpostazioni();
        fr = new FinestraReport(motore, Esci, Spegni);

        if (!motore.Imp.PrimoAvvioFatto)
        {
            Dialoghi.NomeOperatore(motore, false, null);
            motore.Imp.PrimoAvvioFatto = true; motore.SalvaImpostazioni();
        }
        if (!nascosto && (motore.Imp.Destinatario == "" || motore.Imp.DestSegnalazioni == ""))
            Sicuro.Esegui(() => Dialoghi.Destinatari(motore, null), "Destinatari");
        if (motore.Imp.CasellaMail == "" && !nascosto)
        {
            try { Dialoghi.SceltaCasella(motore, false, null); }
            catch (Exception e)
            {
                App.Log("Scelta casella mail: " + e.Message);
                Sicuro.Info(e.Message + "\nLa casella si potrà scegliere dopo con il tasto Cambia casella.", MessageBoxIcon.Warning);
            }
        }

        var menu = new ContextMenuStrip();
        var apri = new ToolStripMenuItem("Apri il report attività") { Font = new Font("Segoe UI", 9f, FontStyle.Bold) };
        apri.Click += (_, _) => Mostra();
        sospendi = new ToolStripMenuItem("SOSPENDI DIARIO");
        sospendi.Click += (_, _) => Sicuro.Esegui(() =>
        {
            if (motore.C.Monitoraggio) { motore.Sospendi(false); fr.Mostra(DateTime.Now); }
            else fr.RiavvioAssistenza(false);
        }, "Sospendi Diario");
        var avvioWin = new ToolStripMenuItem("Avvia con Windows");
        avvioWin.Click += (_, _) => CambiaAvvio(avvioWin);
        menu.Opening += (_, _) => avvioWin.Checked = AvvioWindows.Attivo();
        var esci = new ToolStripMenuItem("Esci e chiudi il programma");
        esci.Click += (_, _) => Esci();
        menu.Items.AddRange([apri, sospendi, avvioWin, new ToolStripSeparator(), esci]);

        tray = new NotifyIcon
        {
            Icon = Icona.DaBitmap(Icona.Disegna(32, false)),
            Text = App.Nome + " - attivo",
            ContextMenuStrip = menu,
            Visible = true,
        };
        tray.MouseClick += (_, e) => { if (e.Button == MouseButtons.Left) Mostra(); };
        tray.BalloonTipClicked += (_, _) => Mostra();
        motore.Cambiato += Stato;

        // un'altra copia chiede di mostrare il Diario
        attesaMostra = ThreadPool.RegisterWaitForSingleObject(istanza.Mostra, (_, _) => chiestoMostra = true, null, Timeout.Infinite, false);

        palette = new Palette(motore, () => fr.Visible, () => { if (fr.Visible) fr.Hide(); else fr.Mostra(DateTime.Now); });
        varie.Tick += (_, _) => Secondo();
        varie.Start();
        try { palette.Show(); } catch (Exception e) { App.Log("Palette non creata: " + e.Message); }
        App.Log("Avvio " + App.Versione + " utente " + Environment.UserName);
        try { fr.RiavvioAssistenza(true); } catch (Exception e) { App.Log("Riavvio assistenza: " + e.Message); }
        if (nascosto) tray.ShowBalloonTip(4000, App.Nome, "Diario attivo. Clic sull'icona per vedere il Diario.", ToolTipIcon.Info);
        else Mostra();
    }

    void Mostra() => Sicuro.Esegui(() => fr.Mostra(DateTime.Now), "Apertura report");

    /// <summary>Il timer "Varie" dello script.</summary>
    void Secondo()
    {
        try
        {
            secondi++;
            if (chiestoMostra) { chiestoMostra = false; Mostra(); }
            palette.Aggiorna();
            if (secondi % 5 == 0) palette.Posiziona();
            fr.Secondo(secondi);
            if (secondi % 2 == 0 && motore.Assenze.Count > 0 && !PannelliAttivita.PausaAperta)
                PannelliAttivita.MostraPausa(motore, motore.Assenze.Prendi());
            if (secondi % 30 == 0 && Testo.OraTesto(motore.Imp.OraPromemoria) is TimeSpan op)
            {
                var oggi = DateTime.Now.ToString("yyyy-MM-dd");
                if (DateTime.Now.TimeOfDay >= op && motore.Imp.UltimoPromemoria != oggi && motore.C.Segmenti.Count > 0)
                    PannelliAttivita.Promemoria(motore, tray, () => fr.Mostra(DateTime.Now));
            }
        }
        catch (Exception e) { App.Log("Timer: " + e.Message); }
    }

    void Stato()
    {
        var attivo = motore.C.Monitoraggio;
        motore.C.SchedaPausaAperta = PannelliAttivita.PausaAperta;
        var testo = !attivo ? " - in pausa" : motore.C.Attivo ? " - attivo" : " - in pausa (nessun uso del PC)";
        if (tray.Text != App.Nome + testo) tray.Text = App.Nome + testo;
        if (sospendi.Text != (attivo ? "SOSPENDI DIARIO" : "AVVIA DIARIO"))
        {
            sospendi.Text = attivo ? "SOSPENDI DIARIO" : "AVVIA DIARIO";
            tray.Icon = Icona.DaBitmap(Icona.Disegna(32, !attivo));
        }
        if (fr.Visible) fr.AggiornaStato();
    }

    void CambiaAvvio(ToolStripMenuItem voce)
    {
        bool voluto = !AvvioWindows.Attivo();
        if (!AvvioWindows.Imposta(voluto, Environment.ProcessPath!))
            MessageBox.Show("Windows non ha permesso di cambiare l'avvio automatico.\nDettaglio nel file:\n" + App.FileLog,
                App.Nome, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        voce.Checked = AvvioWindows.Attivo();
        motore.Imp.AvvioWindows = voce.Checked; motore.SalvaImpostazioni();
    }

    void Esci()
    {
        var r = MessageBox.Show("Chiudere il programma?\nIl Diario si ferma fino al prossimo avvio di Windows.",
            App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        if (r == DialogResult.Yes) ExitThread();
    }

    void Spegni() => ExitThread();

    protected override void ExitThreadCore()
    {
        varie.Stop();
        attesaMostra.Unregister(null);
        motore.Dispose();
        try { palette.Close(); } catch { }
        tray.Visible = false;
        tray.Dispose();
        fr.UscitaVera = true;
        try { fr.Close(); } catch { }
        App.Log("Chiusura programma");
        base.ExitThreadCore();
    }
}
