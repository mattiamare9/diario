using System.Reflection;
using Diario.Core;

namespace Diario;

/// <summary>Dati comuni del programma: versione, cartella dati, log.</summary>
public static class App
{
    public const string Nome = "Diario del giorno";
    /// <summary>Nome per Argo: il permesso è il gruppo "app-assistente" (slug dell'app in Argo).</summary>
    public const string AppArgo = "Assistente";

    public static readonly string Versione =
        Assembly.GetExecutingAssembly().GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion.Split('+')[0] ?? "0.0.0";

    // la stessa cartella dello script: i dati raccolti finora restano dove sono
    public static readonly string DataDir =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SAFETIA", "AssistenteAttivita");

    public static readonly string FileLog = Path.Combine(DataDir, $"{Nome} log {Environment.UserName}.txt");

    /// <summary>Data della build (per "Revisione: x.y.z data" in mail ed Excel, come lo script).</summary>
    public static readonly string DataRev =
        Assembly.GetExecutingAssembly().GetCustomAttributes<AssemblyMetadataAttribute>().FirstOrDefault(a => a.Key == "DataBuild")?.Value ?? "";

    public const string TestoNDA = "ACCORDO DI RISERVATEZZA (non disclosure agreement) che si applica dall'apertura di questo software.";
    public const string TestoCopyright = "Copyright © SAFETIA SRL. Tutti i diritti riservati. È vietata la copia e la riproduzione dei contenuti e immagini in qualsiasi forma.";
    // "non è installato nel pc" non vale più con l'installatore: testo proposto nella spec, da confermare
    public const string TestoInformativa = "Questo software non comunica alcun dato del Diario al di fuori di questo PC (si collega solo per gli aggiornamenti e per l'accesso con Argo). Solo dopo aver verificato il report del lavoro del giorno potrai inviare la mail con il report con ciò che desideri venga inviato. Questo software non è programmato per inviare dati all'esterno a meno che non venga manomesso.";

    public static Intestazione Intestazione(Impostazioni imp) => new(Versione, DataRev, imp.TestoMail, imp.SogliaRossa, imp.SogliaVerde, TestoCopyright);

    public static void Log(string msg) => Registro.Scrivi(FileLog, Versione, msg);
}
