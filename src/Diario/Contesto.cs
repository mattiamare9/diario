namespace Diario;

/// <summary>Icona vicino all'orologio e menu, come il tray dello script.</summary>
public sealed class Contesto : ApplicationContext
{
    readonly NotifyIcon tray;
    readonly SynchronizationContext ui;
    readonly RegisteredWaitHandle attesaMostra;
    readonly Motore motore;
    readonly ToolStripMenuItem sospendi;
    FinestraInfo? finestra;

    public Contesto(IstanzaUnica istanza, bool nascosto)
    {
        ui = SynchronizationContext.Current ?? new WindowsFormsSynchronizationContext();
        motore = new Motore();

        var menu = new ContextMenuStrip();
        var apri = new ToolStripMenuItem("Apri il report attività") { Font = new Font("Segoe UI", 9f, FontStyle.Bold) };
        apri.Click += (_, _) => Mostra();
        sospendi = new ToolStripMenuItem("SOSPENDI DIARIO");
        sospendi.Click += (_, _) => motore.Sospendi(!motore.C.Monitoraggio);
        var avvioWin = new ToolStripMenuItem("Avvia con Windows") { CheckOnClick = false };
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
        attesaMostra = ThreadPool.RegisterWaitForSingleObject(istanza.Mostra,
            (_, _) => ui.Post(_ => Mostra(), null), null, Timeout.Infinite, false);

        if (nascosto) tray.ShowBalloonTip(4000, App.Nome, "Diario attivo. Clic sull'icona per vedere il Diario.", ToolTipIcon.Info);
        else Mostra();
    }

    void Mostra()
    {
        if (finestra is null || finestra.IsDisposed) finestra = new FinestraInfo();
        finestra.Show();
        if (finestra.WindowState == FormWindowState.Minimized) finestra.WindowState = FormWindowState.Normal;
        finestra.Activate();
    }

    void Stato()
    {
        var attivo = motore.C.Monitoraggio;
        var testo = !attivo ? " - in pausa" : motore.C.Attivo ? " - attivo" : " - in pausa (nessun uso del PC)";
        if (tray.Text != App.Nome + testo) tray.Text = App.Nome + testo;
        if (sospendi.Text != (attivo ? "SOSPENDI DIARIO" : "AVVIA DIARIO"))
        {
            sospendi.Text = attivo ? "SOSPENDI DIARIO" : "AVVIA DIARIO";
            tray.Icon = Icona.DaBitmap(Icona.Disegna(32, !attivo));
        }
    }

    void CambiaAvvio(ToolStripMenuItem voce)
    {
        bool voluto = !AvvioWindows.Attivo();
        if (!AvvioWindows.Imposta(voluto, Environment.ProcessPath!))
            MessageBox.Show("Windows non ha permesso di cambiare l'avvio automatico.\nDettaglio nel file:\n" + App.FileLog,
                App.Nome, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        voce.Checked = AvvioWindows.Attivo();
    }

    void Esci()
    {
        var r = MessageBox.Show("Chiudere il programma?\nIl Diario si ferma fino al prossimo avvio di Windows.",
            App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question);
        if (r == DialogResult.Yes) ExitThread();
    }

    protected override void ExitThreadCore()
    {
        attesaMostra.Unregister(null);
        motore.Dispose();
        tray.Visible = false;
        tray.Dispose();
        finestra?.Close();
        App.Log("Chiusura programma");
        base.ExitThreadCore();
    }
}
