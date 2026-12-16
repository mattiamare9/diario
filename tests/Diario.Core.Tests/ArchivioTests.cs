using System.Text;
using Diario.Core;

namespace Diario.Core.Tests;

public class ArchivioTests : IDisposable
{
    readonly string dir = Path.Combine(Path.GetTempPath(), "diario-arch-" + Guid.NewGuid());
    readonly Archivio a;
    static readonly DateTime G = new(2026, 11, 13);

    public ArchivioTests() => a = new Archivio(dir);
    public void Dispose() { if (Directory.Exists(dir)) Directory.Delete(dir, true); }

    static Segmento S(int h, int m, int durMin, string titolo = "DVR.docx - Word") =>
        new() { Inizio = G.AddHours(h).AddMinutes(m), Fine = G.AddHours(h).AddMinutes(m + durMin), App = "WINWORD", Titolo = titolo, Percorso = "", Cliente = "" };

    [Fact]
    public void Segmenti_e_righe_dell_operatore_tornano_uguali_dal_disco()
    {
        a.SalvaSegmenti(G, [S(9, 0, 10, "Titolo con \"virgolette\"; e punto e virgola")]);
        var d = new DatiGiorno(G, [],
            [new Riga { Id = "M1", Inizio = G.AddHours(10), Fine = G.AddHours(11), RS = "Rossi", Attivita = "Sopralluogo", Tipo = "Sopralluogo dal cliente", Capo = "NO", Luogo = "Thiene" }],
            [new Intervallo(G.AddHours(12), G.AddHours(13))],
            [new Piano { Id = "P1", Priorita = "A", RS = "Rossi", Attivita = "DVR", Presunto = "90", Stato = "", Tipo = "Preventivi e offerte" }]);
        a.SalvaOperatore(d);
        var l = a.Leggi(G);
        Assert.Equal("Titolo con \"virgolette\"; e punto e virgola", Assert.Single(l.Segmenti).Titolo);
        var m = Assert.Single(l.Manuali);
        Assert.Equal(("M1", G.AddHours(10), "Thiene"), (m.Id, m.Inizio, m.Luogo));
        Assert.Equal(G.AddHours(13), Assert.Single(l.Esclusioni).Fine);
        Assert.Equal("90", Assert.Single(l.Piani).Presunto);
    }

    [Fact]
    public void Formato_identico_allo_script()
    {
        a.SalvaSegmenti(G, [S(9, 0, 10)]);
        var f = Path.Combine(dir, "giorni", "2026-11-13", "segmenti.csv");
        var b = File.ReadAllBytes(f);
        Assert.Equal(new byte[] { 0xEF, 0xBB, 0xBF }, b[..3]);
        var righe = File.ReadAllLines(f, Encoding.UTF8);
        Assert.Equal("\"Inizio\";\"Fine\";\"App\";\"Titolo\";\"Percorso\";\"Cliente\"", righe[0]);
        Assert.Equal("\"2026-11-13T09:00:00\";\"2026-11-13T09:10:00\";\"WINWORD\";\"DVR.docx - Word\";\"\";\"\"", righe[1]);
    }

    [Fact]
    public void Riga_con_data_illeggibile_viene_saltata()
    {
        var f = Path.Combine(dir, "giorni", "2026-11-13", "segmenti.csv");
        Directory.CreateDirectory(Path.GetDirectoryName(f)!);
        File.WriteAllLines(f, ["\"Inizio\";\"Fine\";\"App\";\"Titolo\";\"Percorso\";\"Cliente\"",
            "\"rotta\";\"2026-11-13T09:10:00\";\"x\";\"\";\"\";\"\"", "\"2026-11-13T09:00:00\";\"2026-11-13T09:10:00\";\"WINWORD\";\"\";\"\";\"\""]);
        Assert.Equal("WINWORD", Assert.Single(a.LeggiSegmenti(G)).App);
    }

    [Fact]
    public void Nuovo_giorno_di_lavoro_archivia_e_conta_le_sessioni()
    {
        Assert.Equal("", a.Sessione(G));
        a.SalvaSegmenti(G, [S(9, 0, 10)]);
        a.Archivia(G, new DateTime(2026, 11, 13, 14, 0, 0));
        Assert.Empty(a.LeggiSegmenti(G));
        Assert.Equal("1", a.Sessione(G));
        Assert.True(File.Exists(Path.Combine(dir, "giorni", "2026-11-13", "archiviato_14-00-00", "segmenti.csv")));
    }

    [Fact]
    public void Reset_sposta_i_file_in_eliminato_e_non_li_conta()
    {
        a.SalvaSegmenti(G, [S(9, 0, 10)]);
        a.Reset(G, new DateTime(2026, 11, 13, 15, 0, 0));
        Assert.Empty(a.LeggiSegmenti(G));
        Assert.Equal("", a.Sessione(G));
        Assert.True(Directory.Exists(Path.Combine(dir, "giorni", "2026-11-13", "eliminato_2026-11-13_15-00-00")));
    }

    [Fact]
    public void Ore_effettuate_sommano_giorni_e_archivi_fino_alla_data()
    {
        var rep = new ReportGiorno { Righe = [new Riga { Id = "A1", Inizio = G.AddHours(9), Fine = G.AddHours(10), RS = "Rossi", Tipo = "Varie" }] };
        a.SalvaRiepilogoRS(G, rep);
        a.SalvaSegmenti(G, [S(9, 0, 10)]);
        a.Archivia(G, G.AddHours(14));
        a.SalvaRiepilogoRS(G, rep);
        a.SalvaRiepilogoRS(G.AddDays(1), rep);
        var h = a.OreEffettuate(G, _ => throw new InvalidOperationException("non serve ricalcolare"));
        Assert.Equal(7200, h["rossi"]);
    }

    [Fact]
    public void Giorno_da_chiudere_e_oggi_o_il_precedente_con_dati()
    {
        Assert.Null(a.GiornoDaChiudere(G, 0));
        a.SalvaSegmenti(G.AddDays(-2), Enumerable.Range(0, 5).Select(i => S(9, i * 10, 5)).ToList());
        Assert.Equal(G.AddDays(-2), a.GiornoDaChiudere(G, 0));
        Assert.Equal(G, a.GiornoDaChiudere(G, 3));
    }

    [Fact]
    public void Aziende_scritte_ricordate_senza_doppioni_e_senza_safetia()
    {
        a.AggiungiAzienda("Rossi Srl", G);
        a.AggiungiAzienda("ROSSI SRL", G.AddDays(1));
        a.AggiungiAzienda("safetia", G);
        a.AggiungiAzienda("x", G);
        var nomi = new Archivio(dir).Aziende();
        Assert.Equal(["Rossi Srl"], nomi.Select(n => n.Nome));
        Assert.Equal("2026-11-14", nomi[0].Ultimo);
    }

    [Fact]
    public void Regole_create_al_primo_avvio_e_apprese_per_cartella()
    {
        var imp = new Impostazioni();
        var r = a.CaricaRegole(imp);
        Assert.Equal(Interprete.RegoleAttivitaPredefinite.Count, r.Attivita.Count);
        Assert.Equal(5, imp.VersioneRegole);
        a.AggiungiAppresa(r, @"D:\Clienti\Rossi\DVR\a.docx|D:\Clienti\Rossi\DVR\b.docx", "Rossi Srl");
        var di_nuovo = a.CaricaRegole(imp);
        var ap = Assert.Single(di_nuovo.Apprese);
        Assert.Equal((@"D:\Clienti\Rossi\DVR", "Rossi Srl"), (ap.Parola, ap.Valore));
    }

    [Fact]
    public void Regole_dell_operatore_restano_e_si_aggiungono_le_nuove()
    {
        Csv.Scrivi(Path.Combine(dir, "regole_attivita.csv"), ["Parola", "Valore"], [["dvr", "Il mio DVR"]]);
        var imp = new Impostazioni { VersioneRegole = 3 };
        var r = a.CaricaRegole(imp);
        Assert.Equal("Il mio DVR", r.Attivita[0].Valore);
        Assert.Equal(Interprete.RegoleAttivitaPredefinite.Count, r.Attivita.Count); // "DVR" già presente (maiuscole ignorate)
    }
}

public class ImpostazioniTests : IDisposable
{
    readonly string dir = Path.Combine(Path.GetTempPath(), "diario-imp-" + Guid.NewGuid());
    public void Dispose() { if (Directory.Exists(dir)) Directory.Delete(dir, true); }

    [Fact]
    public void Legge_il_file_scritto_dallo_script_e_lo_riscrive_con_le_stesse_chiavi()
    {
        Directory.CreateDirectory(dir);
        var f = Path.Combine(dir, "impostazioni.json");
        // come ConvertTo-Json di PowerShell 5.1: BOM, rientri, PaletteX vuoto, MaxRighe numero, una chiave sconosciuta
        File.WriteAllText(f, "{\r\n    \"NomeOperatore\":  \"Baldo Giorgio\",\r\n    \"SogliaMin\":  5,\r\n    \"AllegaExcel\":  true,\r\n" +
            "    \"PaletteX\":  \"\",\r\n    \"PaletteY\":  812,\r\n    \"MaxRighe\":  \"12\",\r\n    \"Altro\":  \"x\"\r\n}", new UTF8Encoding(true));
        var i = Impostazioni.Leggi(f);
        Assert.Equal(("Baldo Giorgio", 5, true, null, 812, 12), (i.NomeOperatore, i.SogliaMin, i.AllegaExcel, i.PaletteX, i.PaletteY, i.MaxRighe));
        Assert.Equal("18:00", i.OraPromemoria); // predefinito per le chiavi assenti
        i.Salva(f);
        var di_nuovo = Impostazioni.Leggi(f);
        Assert.Equal(("Baldo Giorgio", 812, 12), (di_nuovo.NomeOperatore, di_nuovo.PaletteY, di_nuovo.MaxRighe));
    }

    [Fact]
    public void File_rovinato_vuol_dire_predefiniti()
    {
        Directory.CreateDirectory(dir);
        var f = Path.Combine(dir, "impostazioni.json");
        File.WriteAllText(f, "{ rotto");
        Assert.Equal(20, Impostazioni.Leggi(f).MaxRighe);
    }
}
