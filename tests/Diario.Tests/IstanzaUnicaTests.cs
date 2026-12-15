using Diario;

namespace Diario.Tests;

public class IstanzaUnicaTests
{
    // un mutex con nome appartiene al thread che lo prende: la "seconda copia" gira su un altro thread
    static T SuAltroThread<T>(Func<T> f)
    {
        T r = default!;
        var t = new Thread(() => r = f());
        t.Start(); t.Join();
        return r;
    }

    [Fact]
    public void Seconda_copia_non_parte_e_chiede_di_mostrare_la_prima()
    {
        using var prima = IstanzaUnica.Prendi(false, TimeSpan.Zero);
        Assert.NotNull(prima);
        var seconda = SuAltroThread(() => IstanzaUnica.Prendi(false, TimeSpan.Zero));
        Assert.Null(seconda);
        Assert.True(prima!.Mostra.WaitOne(TimeSpan.FromSeconds(1)));
    }

    [Fact]
    public void Dopo_la_chiusura_si_puo_ripartire()
    {
        var prima = IstanzaUnica.Prendi(false, TimeSpan.Zero);
        Assert.NotNull(prima);
        prima!.Dispose();
        using var di_nuovo = SuAltroThread(() => IstanzaUnica.Prendi(false, TimeSpan.Zero));
        Assert.NotNull(di_nuovo);
    }
}
