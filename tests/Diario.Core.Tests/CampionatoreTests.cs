using Diario.Core;

namespace Diario.Core.Tests;

public class CampionatoreTests
{
    static readonly DateTime G = new(2026, 11, 13, 9, 0, 0);
    readonly List<(DateTime, DateTime)> pause = [];
    readonly List<string> ocr = [];
    int risolti;
    readonly Campionatore c;

    public CampionatoreTests()
    {
        c = new Campionatore(G.Date, [])
        {
            SogliaSec = 300,
            Risolvi = (app, tit, h) => { risolti++; return (@"D:\Clienti\Rossi\" + tit, app == "WINWORD" ? "ROSSI SRL" : ""); },
            ChiediOcr = (k, h) => ocr.Add(k),
            Pausa = (a, b) => pause.Add((a, b)),
        };
    }

    void Campione(int sec, string app, string tit, double idle = 0) => c.Campione(G.AddSeconds(sec), idle, app, tit, 1);

    [Fact]
    public void Stesso_documento_allunga_il_segmento_e_il_documento_si_legge_una_volta()
    {
        Campione(0, "WINWORD", "DVR.docx - Word");
        Campione(10, "WINWORD", "DVR.docx - Word");
        Campione(20, "EXCEL", "Conti.xlsx - Excel");
        Campione(30, "WINWORD", "DVR.docx - Word");
        Assert.Equal(3, c.Segmenti.Count);
        Assert.Equal((G, G.AddSeconds(10)), (c.Segmenti[0].Inizio, c.Segmenti[1].Inizio)); // il nuovo parte dove finisce il precedente
        Assert.Equal("ROSSI SRL", c.Segmenti[0].Cliente);
        Assert.Equal(@"D:\Clienti\Rossi\DVR.docx - Word", c.Segmenti[2].Percorso);
        Assert.Equal(2, risolti);
    }

    [Fact]
    public void Assenza_lunga_chiude_il_segmento_e_chiede_la_pausa_al_ritorno()
    {
        Campione(0, "WINWORD", "a");
        Campione(10, "WINWORD", "a");
        Campione(400, "WINWORD", "a", idle: 390); // fermo da 10 s dopo l'ultimo campione
        Assert.Equal(G.AddSeconds(10), c.Segmenti[0].Fine);
        Campione(1000, "WINWORD", "a", idle: 2);
        Assert.Equal([(G.AddSeconds(10), G.AddSeconds(998))], pause);
        Assert.Equal(2, c.Segmenti.Count);
    }

    [Fact]
    public void Assenza_oltre_4_ore_non_chiede_la_pausa()
    {
        Campione(0, "WINWORD", "a");
        Campione(5 * 3600, "WINWORD", "a", idle: 5 * 3600 - 10);
        Campione(5 * 3600 + 10, "WINWORD", "a", idle: 1);
        Assert.Empty(pause);
    }

    [Fact]
    public void PC_sospeso_vuol_dire_assenza_dall_ultimo_campione()
    {
        Campione(0, "WINWORD", "a");
        Campione(10, "WINWORD", "a");
        Campione(3600, "WINWORD", "a", idle: 1);
        Assert.Equal([(G.AddSeconds(10), G.AddSeconds(3599))], pause);
        Assert.Equal(2, c.Segmenti.Count);
    }

    [Fact]
    public void Schermo_bloccato_e_assenza()
    {
        Campione(0, "WINWORD", "a");
        Campione(10, "LockApp", "", idle: 0);
        Assert.Equal(G, c.Segmenti[0].Fine);
        Assert.False(c.Attivo);
    }

    [Fact]
    public void Con_la_scheda_della_pausa_aperta_non_si_conta_assenza()
    {
        c.SchedaPausaAperta = true;
        Campione(0, "WINWORD", "a", idle: 400);
        Campione(10, "WINWORD", "a");
        Assert.Empty(pause);
    }

    [Fact]
    public void Sospeso_non_registra()
    {
        c.Monitoraggio = false;
        Campione(0, "WINWORD", "a");
        Assert.Empty(c.Segmenti);
    }

    [Fact]
    public void Mezzanotte_chiude_il_giorno()
    {
        DateTime? chiuso = null;
        c.NuovoGiorno = (vecchio, nuovo) => { chiuso = vecchio; return []; };
        Campione(0, "WINWORD", "a");
        c.Campione(G.Date.AddDays(1).AddSeconds(5), 0, "WINWORD", "a", 1);
        Assert.Equal(G.Date, chiuso);
        Assert.Equal(G.Date.AddDays(1), c.Giorno);
        var s = Assert.Single(c.Segmenti);
        Assert.Equal(G.Date.AddDays(1).AddSeconds(5), s.Inizio);
    }

    [Fact]
    public void Programma_senza_documento_letto_dallo_schermo_dopo_15_secondi_una_volta_al_minuto()
    {
        Campione(0, "chrome", "Gestionale - cliente");
        Campione(10, "chrome", "Gestionale - cliente");
        Assert.Empty(ocr);
        Campione(20, "chrome", "Gestionale - cliente");
        Campione(30, "chrome", "Gestionale - cliente");
        Assert.Equal(["chrome|Gestionale - cliente"], ocr);
        c.ClienteLetto("chrome|Gestionale - cliente", "BIANCHI SPA");
        Assert.Equal("BIANCHI SPA", c.Segmenti[0].Cliente);
        Campione(40, "WINWORD", "b");
        Campione(50, "chrome", "Gestionale - cliente");
        Assert.Equal("BIANCHI SPA", c.Segmenti[^1].Cliente);
    }

    [Fact]
    public void Il_proprio_programma_si_chiama_Assistente()
    {
        Campione(0, "SAFETIA Diario del giorno", "Diario del giorno");
        Assert.Equal("Assistente", c.Segmenti[0].App);
    }
}
