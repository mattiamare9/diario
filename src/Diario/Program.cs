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
        Application.SetHighDpiMode(HighDpiMode.SystemAware);
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) => Errore(e.Exception);
        AppDomain.CurrentDomain.UnhandledException += (_, e) => App.Log("ERRORE non gestito: " + e.ExceptionObject);

        Migrazione.ChiudiVecchio(); // il vecchio script usa la stessa copia unica: va chiuso prima
        using var istanza = IstanzaUnica.Prendi(avvio.Nascosto, TimeSpan.FromSeconds(10));
        if (istanza is null) return; // c'è già una copia attiva (anche il vecchio script)

        // solo chi ha il permesso in Argo (gruppo app-assistente); il browser si apre al massimo una volta al mese
        if (!Safetia.ArgoLogin.Ensure(App.AppArgo)) { App.Log("Accesso Argo non concesso: programma chiuso"); return; }
        App.Log("Avvio utente " + Environment.UserName);
        var ctx = new Contesto(istanza, avvio.Nascosto);
        var timer = new System.Windows.Forms.Timer { Interval = 30_000 };
        timer.Tick += async (_, _) => { timer.Interval = 6 * 3600_000; await Aggiornamenti.Controlla(); };
        timer.Start();
        // controllo giornaliero del permesso (Check chiede ad Argo solo se sono passate 24 ore)
        var permesso = new System.Windows.Forms.Timer { Interval = 3600_000 };
        permesso.Tick += async (_, _) =>
        {
            var (v, _) = await Task.Run(() => Safetia.ArgoLogin.Check(App.AppArgo, interactive: false));
            if (v != Safetia.ArgoLogin.Outcome.Denied) return;
            permesso.Stop();
            App.Log("Permesso Argo tolto: programma chiuso");
            MessageBox.Show("Il tuo permesso per il Diario del giorno è stato tolto. Se pensi sia un errore, chiedi a chi gestisce gli accessi.", App.Nome, MessageBoxButtons.OK, MessageBoxIcon.Warning);
            ctx.ExitThread();
        };
        permesso.Start();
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
