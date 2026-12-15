namespace Diario;

/// <summary>
/// Una sola copia del Diario. Stessi nomi dello script PowerShell, così vecchio e nuovo
/// programma non girano mai insieme sugli stessi dati.
/// </summary>
public sealed class IstanzaUnica : IDisposable
{
    const string NomeMutex = @"Local\SAFETIA_AssistenteAttivita";
    const string NomeMostra = @"Local\SAFETIA_AssistenteAttivita_Mostra";

    readonly Mutex mutex;
    readonly EventWaitHandle mostra;

    /// <summary>Scatta quando un'altra copia chiede di mostrare il Diario.</summary>
    public WaitHandle Mostra => mostra;

    IstanzaUnica(Mutex m)
    {
        mutex = m;
        mostra = new EventWaitHandle(false, EventResetMode.AutoReset, NomeMostra);
    }

    /// <summary>
    /// Prende il posto di copia attiva, o restituisce null se ce n'è già una.
    /// Con un avvio normale la copia attiva viene invitata a mostrarsi; con "nascosto"
    /// (avvio di Windows o riavvio dopo un aggiornamento) si aspetta che la precedente si chiuda.
    /// </summary>
    public static IstanzaUnica? Prendi(bool nascosto, TimeSpan attesa)
    {
        var m = new Mutex(false, NomeMutex);
        if (Attendi(m, TimeSpan.Zero) || (nascosto && Attendi(m, attesa)))
            return new IstanzaUnica(m);
        m.Dispose();
        if (!nascosto) ChiediDiMostrare();
        return null;
    }

    static bool Attendi(Mutex m, TimeSpan t)
    {
        try { return m.WaitOne(t); }
        catch (AbandonedMutexException) { return true; } // la copia precedente è terminata senza rilasciarlo
    }

    public static void ChiediDiMostrare()
    {
        try
        {
            using var ev = EventWaitHandle.OpenExisting(NomeMostra);
            ev.Set();
        }
        catch (WaitHandleCannotBeOpenedException) { }
    }

    public void Dispose()
    {
        try { mutex.ReleaseMutex(); } catch (ApplicationException) { } // non più nostro (thread diverso)
        mutex.Dispose();
        mostra.Dispose();
    }
}
