using Velopack;
using Velopack.Sources;

namespace Diario;

/// <summary>Aggiornamenti dalle GitHub Releases: scaricati in silenzio, applicati alla chiusura.</summary>
public static class Aggiornamenti
{
    const string Repo = "https://github.com/mattiamare9/diario";
    static bool pronto;

    public static async Task Controlla()
    {
        if (pronto) return;
        try
        {
            // prerelease escluse: le fasi di prova non arrivano ai PC in uso
            var mgr = new UpdateManager(new GithubSource(Repo, null, false));
            if (!mgr.IsInstalled) return; // avviato da una cartella di prova, non installato
            var nuova = await mgr.CheckForUpdatesAsync();
            if (nuova is null) return;
            await mgr.DownloadUpdatesAsync(nuova);
            mgr.WaitExitThenApplyUpdates(nuova.TargetFullRelease, silent: true, restart: false);
            pronto = true;
            App.Log("Aggiornamento " + nuova.TargetFullRelease.Version + " scaricato: si installa alla chiusura");
        }
        catch (Exception e)
        {
            App.Log("Aggiornamenti: " + e.Message);
        }
    }
}
