using Diario.Core;

namespace Diario.Core.Tests;

public class AvvioTests
{
    [Fact] public void Nascosto_senza_distinguere_maiuscole() => Assert.True(Avvio.Da(["NASCOSTO"]).Nascosto);
    [Fact] public void Senza_argomenti_non_nascosto() => Assert.False(Avvio.Da([]).Nascosto);
    [Fact] public void Argomenti_di_velopack_ignorati() => Assert.False(Avvio.Da(["--veloapp-install", "1.0.0"]).Nascosto);
}
