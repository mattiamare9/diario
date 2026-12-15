using Diario.Core;
using Velopack;

namespace Diario;

static class Program
{
    [STAThread]
    static void Main(string[] args)
    {
        // deve essere la prima istruzione: gestisce installazione, aggiornamento e disinstallazione
        VelopackApp.Build()
            .OnAfterInstallFastCallback(_ => AvvioWindows.Imposta(true, Environment.ProcessPath!))
            .OnBeforeUninstallFastCallback(_ => AvvioWindows.Imposta(false, Environment.ProcessPath!))
            .Run();

        var avvio = Avvio.Da(args);
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) => Errore(e.Exception);
        AppDomain.CurrentDomain.UnhandledException += (_, e) => App.Log("ERRORE non gestito: " + e.ExceptionObject);

        using var istanza = IstanzaUnica.Prendi(avvio.Nascosto, TimeSpan.FromSeconds(10));
        if (istanza is null) return; // c'è già una copia attiva (anche il vecchio script)

        App.Log("Avvio utente " + Environment.UserName);
        var ctx = new Contesto(istanza, avvio.Nascosto);
        var timer = new System.Windows.Forms.Timer { Interval = 30_000 };
        timer.Tick += async (_, _) => { timer.Interval = 6 * 3600_000; await Aggiornamenti.Controlla(); };
        timer.Start();
        Application.Run(ctx);
    }

    // come Invoke-Sicuro: si registra e si avvisa, il programma resta aperto
    static void Errore(Exception e)
    {
        App.Log("ERRORE: " + e);
        MessageBox.Show("Si è verificato un errore:\n\n" + e.Message + "\n\nDettaglio nel file:\n" + App.FileLog,
            App.Nome, MessageBoxButtons.OK, MessageBoxIcon.Error);
    }
}
