using System.Text;
using Diario.Core;

namespace Diario.Core.Tests;

public class RegistroTests
{
    [Fact]
    public void Riga_ha_data_iso_versione_e_messaggio()
    {
        Assert.Equal("2026-12-16T09:05:07 v1.0.3 Avvio",
            Registro.Riga(new DateTime(2026, 12, 16, 9, 5, 7), "1.0.3", "Avvio"));
    }

    [Fact]
    public void Scrivi_crea_cartella_e_file_con_bom_e_accoda()
    {
        var dir = Path.Combine(Path.GetTempPath(), "diario-test-" + Guid.NewGuid(), "sotto");
        var file = Path.Combine(dir, "log.txt");
        Registro.Scrivi(file, "1.0.0", "uno");
        Registro.Scrivi(file, "1.0.0", "due");
        var byte3 = File.ReadAllBytes(file).Take(3).ToArray();
        Assert.Equal(new byte[] { 0xEF, 0xBB, 0xBF }, byte3);
        var righe = File.ReadAllLines(file, Encoding.UTF8);
        Assert.Equal(2, righe.Length);
        Assert.EndsWith(" v1.0.0 uno", righe[0]);
        Assert.EndsWith(" v1.0.0 due", righe[1]);
        Directory.Delete(Path.GetDirectoryName(dir)!, true);
    }

    [Fact]
    public void Scrivi_su_percorso_non_valido_non_lancia()
    {
        Registro.Scrivi("\0", "1.0.0", "x");
    }
}
