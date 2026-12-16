using Diario.Core;

namespace Diario.Core.Tests;

public class VistaTests
{
    static readonly DateTime G = new(2026, 11, 13);
    static DateTime H(int h, int m = 0) => G.AddHours(h).AddMinutes(m);

    // due ore di Word dalle 9 alle 11 (cliente Rossi), pausa, mezz'ora di Excel dalle 11:30
    static Vista Nuova(List<Riga>? manuali = null, List<Piano>? piani = null)
    {
        var seg = new List<Segmento>
        {
            new() { Inizio = H(9), Fine = H(11), App = "WINWORD", Titolo = "DVR Rossi.docx - Word", Percorso = @"D:\Clienti\Rossi\DVR Rossi.docx" },
            new() { Inizio = H(11, 30), Fine = H(12), App = "EXCEL", Titolo = "Conti.xlsx - Excel", Percorso = "" },
        };
        var dati = new DatiGiorno(G, seg, manuali ?? [], [], piani ?? []);
        var interp = new Interprete(Interprete.RegoleAttivitaPredefinite, [], [], []);
        return new Vista(dati, d =>
        {
            var auto = Report.UnisciSegmenti(d.Segmenti.Select(interp.Segmento).ToList());
            var rep = Report.Giorno(auto, d.Manuali, d.Esclusioni, null);
            rep.Righe = Report.Compatta(rep.Righe, 20);
            return rep;
        });
    }

    static Riga Auto(Vista v) => v.Report.Righe.First(r => r.Id.StartsWith('A'));
    static Riga Pausa(Vista v) => v.Report.Righe.First(Vista.Ricavata);

    [Fact]
    public void Correggere_una_riga_automatica_la_copia_tra_quelle_dell_operatore()
    {
        var v = Nuova();
        var r = Auto(v);
        var e = v.Modifica(r.Id, "Ragione sociale", "  Rossi Srl ");
        Assert.True(e.Cambiato);
        Assert.Equal("Rossi Srl", e.Azienda);
        var m = Assert.Single(v.Dati.Manuali);
        Assert.Equal(("Rossi Srl", r.Inizio, r.Fine), (m.RS, m.Inizio, m.Fine));
        Assert.StartsWith("M", m.Id);
        Assert.Equal(new Intervallo(r.Inizio, r.Fine), Assert.Single(v.Dati.Esclusioni));
        v.Aggiorna();
        Assert.Contains(v.Report.Righe, x => x.RS == "Rossi Srl" && x.Modificato == "SI");
    }

    [Fact]
    public void Stesso_valore_non_cambia_nulla()
    {
        var v = Nuova();
        var r = Auto(v);
        Assert.False(v.Modifica(r.Id, "Ragione sociale", r.RS).Cambiato);
        Assert.Empty(v.Dati.Manuali);
    }

    [Theory]
    [InlineData("Priorità", "Z", "Priorità: scrivere A, B, C, D oppure E.")]
    [InlineData("Ora inizio", "25:99", "Ora non valida: scrivere HH:MM:SS (es. 09:30:00).")]
    public void Valori_non_validi_danno_l_avviso_e_non_toccano_i_dati(string col, string valore, string avviso)
    {
        var v = Nuova();
        var e = v.Modifica(Auto(v).Id, col, valore);
        Assert.Equal((avviso, true, false), (e.Avviso, e.Avvertenza, e.Cambiato));
        Assert.Empty(v.Dati.Manuali);
    }

    [Fact]
    public void Le_pause_non_hanno_priorita_ne_orari_modificabili()
    {
        var v = Nuova();
        var p = Pausa(v);
        Assert.StartsWith("Le pause non hanno priorità", v.Modifica(p.Id, "Priorità", "A").Avviso);
        Assert.StartsWith("Gli orari della pausa derivano", v.Modifica(p.Id, "Ora fine", "11:20").Avviso);
    }

    [Fact]
    public void Scrivere_l_attivita_in_una_pausa_la_trasforma_in_lavoro_senza_escludere_tempo()
    {
        var v = Nuova();
        var p = Pausa(v);
        Assert.True(v.Modifica(p.Id, "Attività svolta", "Telefonata con Bianchi").Cambiato);
        var m = Assert.Single(v.Dati.Manuali);
        Assert.Equal(("Telefonata con Bianchi", "Varie"), (m.Attivita, m.Tipo));
        Assert.Empty(v.Dati.Esclusioni);
    }

    [Fact]
    public void Spostare_l_orario_su_un_altra_riga_dell_operatore_e_rifiutato()
    {
        var man = new List<Riga> { new() { Id = "M1", Inizio = H(14), Fine = H(15), RS = "Bianchi", Attivita = "Sopralluogo", Tipo = "Sopralluogo dal cliente", Capo = "NO" } };
        var v = Nuova(man);
        var r = v.Riga("M1")!;
        Assert.True(v.Modifica("M1", "Ora inizio", "15:00").Avvertenza); // fine prima dell'inizio
        Assert.Equal(H(14), man[0].Inizio);
        Assert.True(v.Modifica("M1", "Ora fine", "15:30").Cambiato);
        Assert.Equal(H(15, 30), man[0].Fine);
        Assert.Equal(new Intervallo(H(14), H(15)), Assert.Single(v.Dati.Esclusioni));
    }

    [Theory]
    [InlineData("sì", "SI"), InlineData("x", "SI"), InlineData("no", "NO"), InlineData("", "NO")]
    public void In_capo_a_Safetia_accetta_si_x_1(string scritto, string atteso)
    {
        var v = Nuova();
        var r = Auto(v);
        r.Capo = atteso == "SI" ? "NO" : "SI";
        v.Modifica(r.Id, "In capo a Safetia", scritto);
        Assert.Equal(atteso, Assert.Single(v.Dati.Manuali).Capo);
    }

    [Fact]
    public void Pianificate_modifica_elimina_riporta_a_domani()
    {
        var piani = new List<Piano> { new() { Id = "Q1", Priorita = "", RS = "Rossi", Attivita = "DVR", Presunto = "60", Stato = "", Tipo = "Preventivi e offerte" } };
        var v = Nuova(piani: piani);
        Assert.True(v.Modifica("Q1", "Tempo presunto", "01:30").Cambiato);
        Assert.Equal("90", piani[0].Presunto);
        var e = v.Modifica("Q1", "Ora inizio", "10:00");
        Assert.StartsWith("Per le attività pianificate", e.Avviso);
        var domani = new DatiGiorno(G.AddDays(1), [], [], [], []);
        Assert.Equal(1, v.RiportaADomani(["Q1"], domani));
        Assert.Equal("Rimandata", piani[0].Stato);
        Assert.Equal(("DVR", "", "Preventivi e offerte"), (domani.Piani[0].Attivita, domani.Piani[0].Stato, domani.Piani[0].Tipo));
        v.EliminaPiani(["Q1"]);
        Assert.Equal(("Eliminata", "E"), (piani[0].Stato, piani[0].Priorita));
    }

    [Fact]
    public void Priorita_del_piano_passa_alle_righe_collegate()
    {
        var piani = new List<Piano> { new() { Id = "Q1", Priorita = "B", RS = "Rossi", Attivita = "DVR", Presunto = "60" } };
        var v = Nuova(piani: piani);
        var r = Auto(v);
        v.Collega([r], "Q1");
        var m = Assert.Single(v.Dati.Manuali);
        Assert.Equal(("Q1", "B"), (m.Piano, m.Priorita));
        v.ImpostaPriorita(["Q1"], "A");
        Assert.Equal("A", m.Priorita);
    }

    [Fact]
    public void Eliminare_rende_pausa_e_non_tocca_le_pause()
    {
        var v = Nuova();
        var ids = v.Report.Righe.Select(r => r.Id).ToList();
        var el = v.RigheEliminabili(ids);
        Assert.DoesNotContain(el, Vista.Ricavata);
        v.Elimina(el);
        v.Aggiorna();
        Assert.All(v.Report.Righe, r => Assert.True(Catalogo.NonLavoro(r.Tipo) || Vista.Ricavata(r)));
    }

    [Fact]
    public void Aggiungere_a_PC_spento_prevale_sulle_righe_scritte_e_senza_cliente_e_SAFETIA()
    {
        var man = new List<Riga> { new() { Id = "M1", Inizio = H(14), Fine = H(16), RS = "Bianchi", Attivita = "x", Tipo = "Varie", Capo = "NO" } };
        var v = Nuova(man);
        Assert.Single(v.Sovrapposte(H(15), H(17)));
        var m = v.Aggiungi(H(15), H(17), "", "Sopralluogo", "", "Sopralluogo dal cliente", "A", "Thiene", togli: true);
        Assert.Equal(("SAFETIA", "SI", "SI"), (m.RS, m.Capo, m.Approvata));
        Assert.Equal(H(15), v.Dati.Manuali.Single(x => x.Id == "M1").Fine);
    }

    [Fact]
    public void Registrare_dalla_palette_rifiuta_le_sovrapposizioni()
    {
        var dati = new DatiGiorno(G, [], [new Riga { Id = "M1", Inizio = H(9), Fine = H(10), Attivita = "a" }], [], []);
        Assert.StartsWith("Riga non registrata: Si sovrappone", Vista.Registra(dati, new Riga { Id = "T1", Inizio = H(9, 30), Fine = H(9, 40) }));
        Assert.Equal("", Vista.Registra(dati, new Riga { Id = "T2", Inizio = H(10), Fine = H(10, 5) }));
        Assert.Equal(2, dati.Manuali.Count);
    }

    [Fact]
    public void Capo_si_inverte_solo_se_tutte_erano_SI()
    {
        var v = Nuova();
        var righe = v.RigheLavoro(v.Report.Righe.Select(r => r.Id).ToList());
        Assert.NotEmpty(righe);
        var tutteSi = righe.All(r => r.Capo == "SI");
        v.CambiaCapo(righe);
        Assert.All(v.Dati.Manuali, m => Assert.Equal(tutteSi ? "NO" : "SI", m.Capo));
        v.Aggiorna();
        var dopo = v.RigheLavoro(v.Report.Righe.Select(r => r.Id).ToList());
        v.CambiaCapo(dopo); // di nuovo: torna com'era
        Assert.All(v.Dati.Manuali, m => Assert.Equal(tutteSi ? "SI" : "NO", m.Capo));
    }
}
