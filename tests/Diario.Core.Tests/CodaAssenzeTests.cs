using Diario.Core;

namespace Diario.Core.Tests;

public class CodaAssenzeTests
{
    static readonly DateTime G = new(2026, 11, 13, 9, 0, 0);
    static DateTime M(int min) => G.AddMinutes(min);

    [Fact]
    public void Assenze_a_meno_di_5_minuti_diventano_una_domanda()
    {
        var c = new CodaAssenze();
        c.Aggiungi(M(0), M(10)); c.Aggiungi(M(14), M(20)); c.Aggiungi(M(40), M(50));
        Assert.Equal(new Intervallo(M(0), M(20)), c.Prendi());
        Assert.Equal(new Intervallo(M(40), M(50)), c.Prendi());
        Assert.Equal(0, c.Count);
    }

    [Fact]
    public void Con_la_scheda_aperta_la_nuova_assenza_la_allunga()
    {
        var c = new CodaAssenze { InCorso = new Intervallo(M(0), M(10)) };
        Assert.True(c.Aggiungi(M(13), M(25)));
        Assert.Equal(new Intervallo(M(0), M(25)), c.InCorso);
        Assert.Equal(0, c.Count);
        Assert.False(c.Aggiungi(M(40), M(50)));
        Assert.Equal(1, c.Count);
    }

    [Fact]
    public void Un_intervallo_gia_chiesto_non_si_richiede()
    {
        var c = new CodaAssenze { UltimaChiesta = new Intervallo(M(0), M(30)) };
        c.Aggiungi(M(5), M(20));
        Assert.Equal(0, c.Count);
    }
}

public class NomeChiamanteTests
{
    [Theory]
    [InlineData("ChiChiama - Chiamata in arrivo da: Rossi Mario +39 0444 123456", "Rossi Mario")]
    [InlineData("Chi chiama", "")]
    [InlineData("Telefonata: 3331234567", "")]
    public void Dal_titolo_resta_il_nome(string titolo, string atteso) => Assert.Equal(atteso, Testo.NomeChiamante(titolo));
}
