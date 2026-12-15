using Microsoft.Win32;

namespace Diario;

/// <summary>Avvio automatico con Windows: chiave Run dell'utente, con l'argomento "nascosto".</summary>
public static class AvvioWindows
{
    public const string Nome = "SAFETIA Diario del giorno";
    const string ChiaveRun = @"Software\Microsoft\Windows\CurrentVersion\Run";

    public static bool Attivo()
    {
        try
        {
            using var k = Registry.CurrentUser.OpenSubKey(ChiaveRun);
            return k?.GetValue(Nome) is string;
        }
        catch { return false; }
    }

    /// <summary>Restituisce false (e scrive nel log) se Windows o l'antivirus negano la scrittura.</summary>
    public static bool Imposta(bool attivo, string exe)
    {
        try
        {
            using var k = Registry.CurrentUser.CreateSubKey(ChiaveRun);
            if (attivo) k.SetValue(Nome, $"\"{exe}\" nascosto");
            else k.DeleteValue(Nome, false);
            App.Log("Avvio con Windows " + (attivo ? "attivato" : "disattivato"));
            return true;
        }
        catch (Exception e)
        {
            App.Log("Avvio con Windows non impostato: " + e.Message);
            return false;
        }
    }
}
