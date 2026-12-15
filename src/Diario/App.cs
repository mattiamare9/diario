using System.Reflection;
using Diario.Core;

namespace Diario;

/// <summary>Dati comuni del programma: versione, cartella dati, log.</summary>
public static class App
{
    public const string Nome = "Diario del giorno";

    public static readonly string Versione =
        Assembly.GetExecutingAssembly().GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion.Split('+')[0] ?? "0.0.0";

    // la stessa cartella dello script: i dati raccolti finora restano dove sono
    public static readonly string DataDir =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SAFETIA", "AssistenteAttivita");

    public static readonly string FileLog = Path.Combine(DataDir, $"{Nome} log {Environment.UserName}.txt");

    public static void Log(string msg) => Registro.Scrivi(FileLog, Versione, msg);
}
