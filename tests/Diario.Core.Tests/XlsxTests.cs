using System.IO.Compression;
using Diario.Core;

namespace Diario.Core.Tests;

public class XlsxTests
{
    static string Golden(string nome)
    {
        var d = new DirectoryInfo(AppContext.BaseDirectory);
        while (!File.Exists(Path.Combine(d!.FullName, "Diario.sln"))) d = d.Parent;
        return Path.Combine(d.FullName, "tests", "golden", nome);
    }

    static Dictionary<string, string> Parti(string file)
    {
        using var z = ZipFile.OpenRead(file);
        return z.Entries.Where(e => e.FullName != "docProps/core.xml") // contiene l'ora di creazione
                        .ToDictionary(e => e.FullName, e => new StreamReader(e.Open()).ReadToEnd());
    }

    [Fact]
    public void Stesso_file_dello_script_originale()
    {
        var C = Xlsx.C;
        var fogli = new List<Foglio>
        {
            new("Diario: 2026/11/13 [prova] con un nome lunghissimo",
            [
                [C("Titolo <&> \"q\"", "Titolo")],
                null,
                [C("Ora", "Intestazione"), C("Durata", "Intestazione"), C("Testo", "Intestazione")],
                [C(0.375, "Ora"), C(0.0123456789, "Durata"), C("riga1\r\nriga2\u0007fine", "Testo")],
                [C("", "PA"), null, C(1234.5, "DecRosso"), C(true, "Normale"), C(-2, "Intero")],
                [C("", "Normale"), C(3, "OreMin")],
            ], [8, 12.5, 40]),
            new("Secondo", [Enumerable.Range(1, 28).Select(i => (Cella?)C(i, "Intero")).ToList()]),
        };
        var f = Path.Combine(Path.GetTempPath(), "diario-" + Guid.NewGuid() + ".xlsx");
        Xlsx.Scrivi(f, fogli);
        var atteso = Parti(Golden("atteso.xlsx"));
        var ottenuto = Parti(f);
        File.Delete(f);
        Assert.Equal(atteso.Keys.Order(), ottenuto.Keys.Order());
        foreach (var k in atteso.Keys) Assert.Equal(atteso[k], ottenuto[k]);
    }

    [Theory]
    [InlineData(1, "A"), InlineData(26, "Z"), InlineData(27, "AA"), InlineData(28, "AB"), InlineData(702, "ZZ"), InlineData(703, "AAA")]
    public void Lettera_della_colonna(int n, string atteso) => Assert.Equal(atteso, Xlsx.Colonna(n));
}
