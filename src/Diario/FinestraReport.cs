using System.Data;
using Diario.Core;
using static Diario.Grafica;

namespace Diario;

/// <summary>New-FinestraReport: il report del giorno a tutto schermo, con tabella, statistiche, comandi e invio.</summary>
sealed partial class FinestraReport : Form
{
    static readonly string[] ColReport = ["Id", "Scegli", "Priorità", "Stato", "Tempo presunto", "HH:MM:SS impiegati", "Ora inizio", "Ora fine", "Icona", "Tipo attività", "Ragione sociale", "Attività svolta", "Miei appunti", "In capo a Safetia", "Rilevato dal PC", "Tipo", "Modificato", "Percorsi"];
    static readonly Font FontGrassetto = F(10, FontStyle.Bold), FontCorsivo = F(10, FontStyle.Italic), FontPiccolo = F(8), FontPriorita = F(11, FontStyle.Bold);

    readonly Motore m;
    readonly Action esci, spegni;
    public Vista? V { get; private set; }
    readonly Griglia g;
    readonly Dictionary<string, Label> tile = [];
    readonly Dictionary<string, Panel> tilePannello = [];
    readonly Label lblOra, lblCasella, lblScelte;
    readonly FlowLayoutPanel pnlSchema;
    readonly DateTimePicker dtGiorno;
    readonly TextBox txtCartella, txtDest, txtOggetto;
    readonly CheckBox chkAllega;
    readonly Button btnStop, btnPers, btnMail;
    readonly Panel pnlInfo;
    readonly ToolStripStatusLabel statoLbl, tempoLbl;
    readonly ToolStripProgressBar progress;
    readonly ToolStripMenuItem mnuSchermo, mnuAvvio;
    readonly System.Windows.Forms.Timer timerApplica = new() { Interval = 60 };
    (string Id, string Col, string Valore)? modificaInAttesa;

    readonly HashSet<string> selezionate = [];
    DateTime? giornoSelezioni;
    HashSet<string> selezioneSalvata = [];
    Dictionary<string, string> daVerificare = [];
    string? idInCorso;
    DateTime inizioInCorso;
    DateTime? ultimoAggiornamento;
    int segmentiVisti;
    bool correnteVisto, bloccoData, oggettoModificato, personaliSelezionate, invioDopoConferma;
    string? firmaSchema;
    public bool UscitaVera { get; set; }
    /// <summary>Operazione con Outlook in corso (una alla volta).</summary>
    public bool OutlookOccupato { get; private set; }

    public FinestraReport(Motore m, Action esci, Action spegni)
    {
        this.m = m; this.esci = esci; this.spegni = spegni;
        AutoScaleDimensions = new SizeF(96, 96); AutoScaleMode = AutoScaleMode.Dpi;
        Text = "SAFETIA - Diario del giorno - Revisione: " + App.Versione + " " + App.DataRev;
        Size = new Size(1300, 800); MinimumSize = new Size(1000, 600);
        StartPosition = FormStartPosition.CenterScreen; Font = F(9.5f); Icon = Diario.Icona.DaBitmap(Diario.Icona.Disegna(32, false)); BackColor = Bianco;
        KeyPreview = true;

        // testata con ora attuale
        var head = new Panel { Dock = DockStyle.Fill, BackColor = Arancio, Margin = new Padding(0) };
        var l1 = new Label { Text = "SAFETIA", ForeColor = Bianco, Font = F(20, FontStyle.Bold), AutoSize = true, Location = new Point(14, 10) };
        var l2 = new Label { Text = "Diario del giorno  |  rev." + App.Versione, ForeColor = Bianco, Font = F(13), AutoSize = true, Location = new Point(160, 18) };
        lblOra = new Label { ForeColor = Bianco, Font = F(26, FontStyle.Bold), AutoSize = true, Text = DateTime.Now.ToString("HH:mm:ss"), Margin = new Padding(10, 6, 14, 0) };
        var hr = new FlowLayoutPanel { Dock = DockStyle.Right, AutoSize = true, WrapContents = false, BackColor = Arancio, Padding = new Padding(0, 2, 0, 0) };
        foreach (var (k, t, w) in new[] { ("Giorno", "Giorno", 210), ("Inizio", "Inizio - fine giornata", 190) })
        {
            var pt = new Panel { Size = new Size(w, 56), Margin = new Padding(4, 2, 4, 2), BackColor = Color.FromArgb(200, 60, 15) };
            var a1 = new Label { Text = t, ForeColor = Color.FromArgb(255, 225, 210), Font = F(8.5f, FontStyle.Bold) }; a1.SetBounds(8, 3, w - 12, 16);
            var a2 = new Label { Text = "-", ForeColor = Bianco, Font = F(12, FontStyle.Bold) }; a2.SetBounds(8, 21, w - 10, 28);
            pt.Controls.AddRange([a1, a2]); tile[k] = a2; tilePannello[k] = pt;
            hr.Controls.Add(pt);
        }
        hr.Controls.Add(lblOra);
        var hb = new FlowLayoutPanel { Dock = DockStyle.Right, AutoSize = true, WrapContents = false, BackColor = Arancio, Padding = new Padding(0, 12, 6, 0) };
        var bSpegni = Pulsante("Spegni Diario");
        bSpegni.Image = Forma("spegni", 20, Color.FromArgb(192, 0, 0)); bSpegni.ImageAlign = ContentAlignment.MiddleLeft; bSpegni.TextImageRelation = TextImageRelation.ImageBeforeText; LarghezzaTasto(bSpegni, 20);
        var bReset = Pulsante(Ico(0x1F5D1) + "  Reset dati");
        hb.Controls.AddRange([bReset, bSpegni]);
        bSpegni.Click += (_, _) => Sicuro.Esegui(SpegniConConferma, "Spegni Diario");
        bReset.Click += (_, _) => Sicuro.Esegui(ResetDati, "Reset dati");
        head.Controls.AddRange([l1, l2, hr, hb]);

        // statistiche
        var st = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, BackColor = Grigio, Padding = new Padding(8, 4, 8, 4), Margin = new Padding(0) };
        st.Controls.AddRange([Tile("Lavoro", "TEMPO LAVORATO OGGI", 190), Tile("Fatturato", "TEMPO FATTURATO AL CLIENTE", 270), Tile("Safetia", "TEMPO ADDEBITATO A SAFETIA", 215),
            Tile("Pausa", "Pausa"), Tile("Telefonate", "Telefonate (numero e durata)"), Tile("Totale", "Totale giornata (costante)"), Tile("Stato", "Diario", 130)]);
        pnlSchema = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, BackColor = Color.FromArgb(250, 244, 240), Padding = new Padding(6, 3, 6, 3), Margin = new Padding(0) };

        // barra comandi
        var bar = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, BackColor = Color.FromArgb(110, 110, 109), Padding = new Padding(6, 3, 6, 3), Margin = new Padding(0) };
        var lg = new Label { Text = "Giorno:", ForeColor = Bianco, AutoSize = true, Margin = new Padding(4, 10, 2, 0) };
        dtGiorno = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd/MM/yyyy", Width = 110, Margin = new Padding(3, 6, 3, 3) };
        var bOggi = Pulsante(Ico(0x1F4C5) + "  Oggi");
        var bAgg = Pulsante(Ico(0x2795) + "  Aggiungi / Pianifica");
        var bColl = Pulsante(Ico(0x1F517) + "  Collega a pianificata");
        var bDel = Pulsante(Ico(0x1F5D1) + "  Elimina riga");
        var bTipo = Pulsante(Ico(0x1F3F7) + "  Tipo attività");
        var bAppr = Pulsante(Ico(0x2714) + "  Approva riga");
        var bSalva = Pulsante(Ico(0x1F4BE) + "  Salva", true);
        btnStop = Pulsante("SOSPENDI DIARIO", true);
        btnStop.Font = F(11, FontStyle.Bold); btnStop.BackColor = Color.FromArgb(192, 0, 0); btnStop.FlatAppearance.BorderColor = Color.FromArgb(192, 0, 0);
        btnStop.Image = Forma("stop", 20, Bianco); btnStop.ImageAlign = ContentAlignment.MiddleLeft; btnStop.TextImageRelation = TextImageRelation.ImageBeforeText;
        LarghezzaTasto(btnStop, 20);
        btnPers = Pulsante(Ico(0x1F6AB) + "  Seleziona le attività personali");
        var lc = new Label { Text = "Cartella:", ForeColor = Bianco, AutoSize = true, Margin = new Padding(10, 10, 2, 0) };
        txtCartella = new TextBox { Width = 300, Margin = new Padding(3, 7, 3, 3), Text = m.Imp.CartellaExport };
        var bSfoglia = Pulsante(Ico(0x1F4C1) + "  Sfoglia cartella");
        var bSegn = Pulsante(Ico(0x1F4A1) + "  Segnalazione per migliorare");
        var bCambia = Pulsante(Ico(0x1F4C5) + "  Cambia giorno");
        bCambia.Click += (_, _) => Sicuro.Esegui(CambiaGiorno, "Cambia giorno");
        bar.Controls.AddRange([lg, dtGiorno, bCambia, bOggi, bAgg, bColl, bDel, btnPers, bAppr, bTipo, bSalva, btnStop, lc, txtCartella, bSfoglia, bSegn]);
        // tasti più piccoli, tutti su una riga
        foreach (Control c in bar.Controls)
            if (c is Button b && b != btnStop) { b.Font = F(8.5f, b.Font.Style); b.Margin = new Padding(2, 3, 2, 3); LarghezzaTasto(b, b.Image is null ? 0 : 18); b.Height = 28; }
        txtCartella.Width = 220;

        // legenda priorità con tasti A-E e pianificazione
        var leg = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, BackColor = Color.FromArgb(250, 244, 240), Padding = new Padding(6, 3, 6, 3), Margin = new Padding(0) };
        leg.Controls.Add(new Label { Text = "PRIORITÀ", Font = F(10, FontStyle.Bold), AutoSize = true, Margin = new Padding(4, 10, 6, 0) });
        SceltaPriorita.TastiPrincipali.Clear();
        foreach (var (k, d) in new[] { ("A", ""), ("B", "URGENTI: se non le faccio avrò/creo problemi"), ("C", "IMPORTANTI: fare ma posso rimandare"), ("D", "non ho tempo e posso delegarla"), ("E", "eliminare") })
        {
            var b = new Button { Text = k, FlatStyle = FlatStyle.Flat, Size = new Size(36, 32), Margin = new Padding(3, 4, 2, 3), Font = F(12, FontStyle.Bold), BackColor = ColoriPriorita[k], ForeColor = k == "C" ? Color.Black : Bianco, Cursor = Cursors.Hand };
            b.FlatAppearance.BorderSize = 0;
            b.Click += (_, _) => Sicuro.Esegui(() => CopiaPriorita(k), "Priorità");
            SceltaPriorita.TastiPrincipali[k] = b;
            leg.Controls.Add(b);
            if (d != "") leg.Controls.Add(new Label { Text = d, AutoSize = true, ForeColor = Grigio, Margin = new Padding(2, 11, 12, 0) });
        }
        var bDom = Pulsante(Ico(0x23ED) + "  Riporta a domani");
        bDom.Margin = new Padding(2, 4, 2, 2); bDom.Font = F(8.5f, bDom.Font.Style); LarghezzaTasto(bDom, 18); bDom.Height = 28;
        leg.Controls.Add(new Label { Text = "|  PIANIFICAZIONE", AutoSize = true, Font = F(10, FontStyle.Bold), Margin = new Padding(8, 10, 4, 0) });
        leg.Controls.Add(bDom);
        leg.Controls.Add(new Label { Text = "Clic sulla lettera = seleziona (va sulle righe selezionate); clic sulla cella Priorità = assegna; di nuovo clic = toglie. A in alto.", AutoSize = true, ForeColor = Color.Gray, Margin = new Padding(10, 11, 3, 0) });
        bColl.Click += (_, _) => Sicuro.Esegui(CollegaPiano, "Collega a pianificata");
        bDom.Click += (_, _) => Sicuro.Esegui(PianiADomani, "Riporta a domani");

        // tabella + informativa
        var area = new Panel { Dock = DockStyle.Fill, Margin = new Padding(0) };
        g = new Griglia("Attività", ["Ora inizio", "Ora fine", "Tempo presunto", "Ragione sociale", "Attività svolta", "Miei appunti", "In capo a Safetia"])
        {
            Nascoste = ["Id", "Tipo", "Modificato", "Percorsi", "Attività svolta"],
            Intestazioni = new() { ["Tempo presunto"] = "Tempo previsto HH:MM", ["HH:MM:SS impiegati"] = "Tempo consuntivo HH:MM", ["Ora inizio"] = "Orario inizio HH:MM", ["Ora fine"] = "Orario fine HH:MM", ["In capo a Safetia"] = "Safetia" },
            SenzaTrascina = true,
            Pesi = new() { ["Scegli"] = 2.5f, ["Priorità"] = 4, ["Stato"] = 6, ["Ora inizio"] = 5, ["Ora fine"] = 5, ["HH:MM:SS impiegati"] = 5.5f, ["Tempo presunto"] = 5.5f, ["Icona"] = 3, ["Tipo attività"] = 11, ["Ragione sociale"] = 13, ["Attività svolta"] = 22, ["Miei appunti"] = 11, ["In capo a Safetia"] = 5, ["Rilevato dal PC"] = 20 },
        };
        var dgv = g.Dgv;
        dgv.ScrollBars = ScrollBars.Vertical;
        dgv.CellClick += (_, e) => Sicuro.Esegui(() => ClicCella(e), "Tabella");
        dgv.ColumnHeaderMouseClick += (_, e) => { if (dgv.Columns[e.ColumnIndex].Name == "Scegli") SceglieTutte(); };
        dgv.EditingControlShowing += (_, e) =>
        {
            if (e.Control is not TextBox tb) return;
            if (dgv.CurrentCell?.OwningColumn.Name == "Ragione sociale")
            {
                tb.AutoCompleteMode = AutoCompleteMode.SuggestAppend; tb.AutoCompleteSource = AutoCompleteSource.CustomSource;
                tb.AutoCompleteCustomSource.Clear(); tb.AutoCompleteCustomSource.AddRange([.. m.AziendeSuggerite()]);
            }
            else tb.AutoCompleteMode = AutoCompleteMode.None;
        };
        dgv.KeyDown += (_, e) => { if (e.KeyCode == Keys.Delete && !dgv.IsCurrentCellInEditMode) { e.Handled = true; Sicuro.Esegui(() => Elimina(null, false), "Elimina riga"); } };
        dgv.KeyPress += (_, e) =>
        {
            if (dgv.CurrentCell is null || dgv.IsCurrentCellInEditMode || dgv.Columns[dgv.CurrentCell.ColumnIndex].Name != "Priorità") return;
            var k = char.ToUpperInvariant(e.KeyChar).ToString();
            if ("ABCDE".Contains(k)) { e.Handled = true; var ids = IdSelezionati(); Sicuro.Esegui(() => PrioritaRighe(ids, k), "Priorità"); }
        };
        dgv.CellPainting += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 || dgv.Columns[e.ColumnIndex].Name != "Icona") return;
            // icona colorata disegnata (le emoji come testo non si vedono)
            var sel = (e.State & DataGridViewElementStates.Selected) != 0;
            e.PaintBackground(e.CellBounds, sel);
            if (e.Value is string ic && ic != "" && Grafica.Icona(ic, 22, ColoreIcona(ic)) is { } img)
            {
                var lw = img.Width;
                e.Graphics!.DrawImage(img, e.CellBounds.X + (e.CellBounds.Width - lw) / 2, e.CellBounds.Y + Math.Max(1, (e.CellBounds.Height - lw) / 2), lw, lw);
            }
            e.Handled = true;
        };
        dgv.Font = F(10);
        dgv.DataBindingComplete += (_, _) =>
        {
            try
            {
                StiliRighe();
                dgv.ClearSelection();
                if (selezioneSalvata.Count > 0)
                    foreach (DataGridViewRow row in dgv.Rows) if (selezioneSalvata.Contains(IdRiga(row))) row.Selected = true;
            }
            catch (Exception ex) { App.Log("Stili righe: " + ex.Message); }
        };
        dgv.CellEndEdit += (_, e) =>
        {
            var row = dgv.Rows[e.RowIndex];
            modificaInAttesa = (IdRiga(row), dgv.Columns[e.ColumnIndex].Name, Convert.ToString(row.Cells[e.ColumnIndex].Value) ?? "");
            timerApplica.Start();
        };
        timerApplica.Tick += (_, _) =>
        {
            timerApplica.Stop();
            if (modificaInAttesa is { } x) { modificaInAttesa = null; Sicuro.Esegui(() => ApplicaModifica(x.Id, x.Col, x.Valore), "Modifica riga"); }
        };
        // tendina sopra la tabella: un clic la toglie (conferma la lettura dell'informativa)
        pnlInfo = new Panel { Dock = DockStyle.Fill, BackColor = Color.FromArgb(74, 74, 73), Cursor = Cursors.Hand };
        var lt1 = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, ForeColor = Bianco, Cursor = Cursors.Hand, Font = F(20, FontStyle.Bold), Text = "Clicca qui per vedere la tabella delle attività" };
        var li = new Label { Dock = DockStyle.Bottom, Height = 70, Text = App.TestoInformativa, Font = F(9), ForeColor = Color.Gainsboro, TextAlign = ContentAlignment.MiddleCenter, Padding = new Padding(20, 0, 20, 8), Cursor = Cursors.Hand };
        pnlInfo.Controls.AddRange([lt1, li]);
        foreach (var c in new Control[] { pnlInfo, lt1, li }) c.Click += (_, _) => ConfermaInfo();
        area.Controls.Add(dgv); area.Controls.Add(pnlInfo); pnlInfo.BringToFront();

        // invio mail
        var pm = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, BackColor = Color.FromArgb(245, 245, 245), Padding = new Padding(6, 3, 6, 3), Margin = new Padding(0) };
        var lm = new Label { Text = "Invio mail - Mittente (Outlook):", Font = F(9.5f, FontStyle.Bold), AutoSize = true, Margin = new Padding(4, 9, 2, 0) };
        var grp = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0) };
        lblCasella = new Label { AutoSize = true, Margin = new Padding(3, 9, 3, 3), Font = F(9.5f, FontStyle.Bold), ForeColor = Arancio, Text = m.Imp.CasellaMail != "" ? m.Imp.CasellaMail : "(da scegliere)" };
        var bCas = Pulsante(Ico(0x1F4EE) + "  Cambia casella");
        bCas.Click += (_, _) => Sicuro.Esegui(() => SceltaCasella(true), "Casella mail");
        grp.Controls.AddRange([lblCasella, bCas]);
        var la = new Label { Text = "A:", AutoSize = true, Margin = new Padding(10, 9, 2, 0) };
        txtDest = new TextBox { Width = 250, Margin = new Padding(3, 6, 3, 3), Text = m.Imp.Destinatario };
        var lo = new Label { Text = "Oggetto:", AutoSize = true, Margin = new Padding(10, 9, 2, 0) };
        txtOggetto = new TextBox { Width = 380, Margin = new Padding(3, 6, 3, 3) };
        txtOggetto.KeyPress += (_, _) => oggettoModificato = true;
        chkAllega = new CheckBox { Text = "Allega Excel", AutoSize = true, Checked = m.Imp.AllegaExcel, Margin = new Padding(10, 8, 3, 3) };
        var bTesto = Pulsante(Ico(0x1F4DD) + "  Testo mail...");
        btnMail = Pulsante(Ico(0x2709) + "  Vedi bozza e-mail e poi invia", true);
        var bScelte = Pulsante(Ico(0x1F5C2) + "  Invio e-mail solo attività selezionate");
        lblScelte = new Label { AutoSize = true, Margin = new Padding(10, 10, 3, 0), Text = "Attività scelte: 0" };
        bScelte.Click += (_, _) => Sicuro.Esegui(MailScelte, "Invia attività scelte");
        var bCal = Pulsante(Ico(0x1F4C5) + "  Copia nel calendario Outlook");
        bCal.Click += (_, _) => Sicuro.Esegui(Calendario, "Calendario Outlook");
        pm.Controls.AddRange([lm, grp, la, txtDest, lo, txtOggetto, chkAllega, bTesto, btnMail, lblScelte, bScelte, bCal]);

        // barra di stato
        var status = new StatusStrip();
        statoLbl = new ToolStripStatusLabel { Spring = true, TextAlign = ContentAlignment.MiddleLeft, Text = "Pronto. Doppio clic su una cella per modificarla." };
        progress = new ToolStripProgressBar { Width = 220 };
        tempoLbl = new ToolStripStatusLabel();
        status.Items.AddRange([statoLbl, progress, tempoLbl]);

        // menu
        var menu = new MenuStrip { BackColor = Grigio };
        ToolStripMenuItem Top(string t) { var x = new ToolStripMenuItem(t) { ForeColor = Bianco }; menu.Items.Add(x); return x; }
        ToolStripMenuItem Voce(ToolStripMenuItem padre, string t, Action a, Keys tasti = Keys.None)
        {
            var v = new ToolStripMenuItem(t);
            if (tasti != Keys.None) v.ShortcutKeys = tasti;
            v.Click += (_, _) => Sicuro.Esegui(a, t.Replace("&", ""));
            padre.DropDownItems.Add(v); return v;
        }
        var mF = Top("&File");
        Voce(mF, "Esporta in Excel", () => Esporta(null, false), Keys.Control | Keys.E);
        Voce(mF, "Salva con nome...", SalvaCome, Keys.Control | Keys.Shift | Keys.S);
        Voce(mF, "Apri cartella", ApriCartella);
        mF.DropDownItems.Add(new ToolStripSeparator());
        Voce(mF, "Chiudi finestra (il Diario continua)", Hide);
        Voce(mF, "Esci e chiudi il programma", esci);
        var mR = Top("&Report");
        Voce(mR, "Oggi", () => Mostra(DateTime.Now));
        Voce(mR, "Giorno precedente", () => Mostra(V!.Dati.Data.AddDays(-1)));
        Voce(mR, "Giorno successivo", () => Mostra(V!.Dati.Data.AddDays(1)));
        Voce(mR, "Cambia giorno (calendario)...", CambiaGiorno);
        Voce(mR, "Copia nel calendario Outlook", Calendario);
        Voce(mR, "Aggiorna", Aggiorna, Keys.F5);
        Voce(mR, "Pulisci filtri", () => { foreach (var tb in g.Filtri.Values) tb.Text = ""; });
        var mM = Top("D&iario");
        Voce(mM, "SOSPENDI / AVVIA DIARIO", Stop);
        Voce(mM, "Soglie del tempo fatturato al cliente...", Soglie);
        mnuSchermo = Voce(mM, "Leggi il nome del cliente dallo schermo (OCR di Windows)", () => { var n = !mnuSchermo!.Checked; mnuSchermo.Checked = n; m.Imp.LeggiSchermo = n; m.SalvaImpostazioni(); });
        mnuSchermo.Checked = m.Imp.LeggiSchermo;
        Voce(mM, "Minuti di inattività per la pausa...", () =>
        {
            var v = Dialoghi.Chiedi("Minuti senza mouse/tastiera oltre i quali il tempo è pausa (1-60):", m.Imp.SogliaMin.ToString(It), this);
            if (int.TryParse(v, out var n) && n is >= 1 and <= 60) { m.Imp.SogliaMin = n; m.C.SogliaSec = n * 60; m.SalvaImpostazioni(); }
        });
        Voce(mM, "Orario del promemoria serale...", () =>
        {
            var v = Dialoghi.Chiedi("Orario del promemoria (HH:MM, ora del PC):", m.Imp.OraPromemoria, this);
            if (Testo.OraTesto(v) is TimeSpan t) { m.Imp.OraPromemoria = t.ToString(@"hh\:mm"); m.Imp.UltimoPromemoria = ""; m.SalvaImpostazioni(); }
        });
        var mI = Top("&Impostazioni");
        Voce(mI, "Cognome e Nome operatore (oggetto mail)...", () => Dialoghi.NomeOperatore(m, true, this));
        Voce(mI, "Casella mail di invio (Outlook)...", () => SceltaCasella(true));
        Voce(mI, "Destinatari delle mail (report e segnalazioni)...", () => { Dialoghi.Destinatari(m, this); txtDest.Text = m.Imp.Destinatario; });
        Voce(mI, "Righe di attività al giorno (massimo)...", () =>
        {
            var v = Dialoghi.Chiedi("Numero massimo di righe di attività nel report del giorno (le attività brevi vicine vengono unite). Consigliato: 15-20.", m.Imp.MaxRighe.ToString(It), this);
            if (int.TryParse(v?.Trim(), out var n) && n >= 5 && n <= 999) { m.Imp.MaxRighe = n; m.SalvaImpostazioni(); Aggiorna(); }
            else if (!string.IsNullOrEmpty(v)) Sicuro.Info("Scrivere un numero da 5 in su.", MessageBoxIcon.Warning);
        });
        Voce(mI, "Regole attività...", () => EditorRegole("Regole attività", "regole_attivita.csv", "Attività svolta", "Parola chiave -> descrizione dell'attività. Vale la prima regola che corrisponde. Senza regola: tipo di programma usato."));
        Voce(mI, "Regole ragioni sociali...", () => EditorRegole("Regole ragioni sociali", "regole_ragioni_sociali.csv", "Ragione sociale", "Parola chiave -> ragione sociale del cliente. Le correzioni fatte nella tabella vengono imparate in automatico per cartella."));
        Voce(mI, "Ore da preventivo per ragione sociale...", () => EditorRegole("Ore da preventivo", "ore_da_preventivo.csv", "Ore da preventivo [h]", "Ragione sociale (scritta come nella tabella) -> ore da preventivo. Nel riepilogo: ore di oggi, effettuate finora, da preventivo e residue."));
        Voce(mI, "Cartelle clienti...", () =>
        {
            var v = Dialoghi.Chiedi("Cartelle che contengono una sottocartella per cliente (separate da ;).\nEs. D:\\T1 Dropbox\\DOC-SA\\CLIENTI", m.Imp.RadiciClienti, this);
            if (v is not null) { m.Imp.RadiciClienti = v.Trim(); m.SalvaImpostazioni(); m.RicaricaRegole(); if (Visible) Aggiorna(); }
        });
        mnuAvvio = Voce(mI, "Avvia con Windows", () =>
        {
            var n = !mnuAvvio!.Checked;
            if (!AvvioWindows.Imposta(n, Environment.ProcessPath!)) Sicuro.Info("Windows non ha permesso di cambiare l'avvio automatico.", MessageBoxIcon.Warning);
            mnuAvvio.Checked = AvvioWindows.Attivo(); m.Imp.AvvioWindows = mnuAvvio.Checked; m.SalvaImpostazioni();
        });
        mnuAvvio.Checked = AvvioWindows.Attivo();
        Voce(mI, "Ricrea icona sul desktop", () => { Migrazione.CollegamentoDesktop(); Sicuro.Info("Icona creata. Tasto destro sull'icona > Aggiungi alla barra delle applicazioni."); });
        Voce(mI, "Apri cartella dati locali", () => System.Diagnostics.Process.Start("explorer.exe", "\"" + App.DataDir + "\""));
        var mE = Top("&Modifica");
        Voce(mE, "Aggiungi riga...", () => DialogoRiga(null), Keys.Control | Keys.N);
        Voce(mE, "Elimina righe selezionate (diventano pausa)", () => Elimina(null, false));
        Voce(mE, "Tipo attività delle righe selezionate...", SceltaTipo);
        Voce(mE, "Incolla la priorità copiata nelle righe selezionate", () => { if (SceltaPriorita.Copiata != "") PrioritaRighe(IdSelezionati(), SceltaPriorita.Copiata); else Sicuro.Info("Clic prima su una lettera A-E."); }, Keys.Control | Keys.Shift | Keys.V);
        Voce(mE, "Approva le righe rosse selezionate (attività di lavoro)", Approva);
        mE.DropDownItems.Add(new ToolStripSeparator());
        Voce(mE, "Pianifica attività...", DialogoPiano);
        Voce(mE, "Collega righe a un'attività pianificata...", CollegaPiano);
        Voce(mE, "Attività pianificata: fatta / da fare", StatoPiano);
        Voce(mE, "Riporta a domani le attività pianificate selezionate", PianiADomani);
        Voce(mE, "Seleziona tutto", () => dgv.SelectAll());
        var mH = Top("&?");
        Voce(mH, "Legenda tasti (icone e descrizioni)", () => Dialoghi.Legenda(this, txtCartella.Text.Trim()), Keys.F1);
        Voce(mH, "Segnalazione per migliorare questo software...", Segnalazione);
        Voce(mH, "Informativa", () => Sicuro.Info(App.TestoInformativa));
        Voce(mH, "Informazioni", () => Sicuro.Info("Diario del giorno\nRevisione: " + App.Versione + " " + App.DataRev + "\n\n" + App.TestoNDA + "\n" + App.TestoCopyright +
            "\n\nDati: " + App.DataDir + "\nLog: " + App.FileLog + "\n\nInterpretazione: regole locali su programma, finestra e cartella del documento. Nessun servizio esterno."));

        // composizione
        var tl = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 7, Margin = new Padding(0) };
        tl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        tl.RowStyles.Add(new RowStyle(SizeType.Absolute, 64));
        for (int k = 1; k <= 4; k++) tl.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        tl.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        tl.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        tl.Controls.Add(head, 0, 0); tl.Controls.Add(st, 0, 1); tl.Controls.Add(pnlSchema, 0, 2); tl.Controls.Add(bar, 0, 3); tl.Controls.Add(leg, 0, 4); tl.Controls.Add(area, 0, 5); tl.Controls.Add(pm, 0, 6);
        Controls.Add(tl); Controls.Add(status); Controls.Add(menu); MainMenuStrip = menu;

        bOggi.Click += (_, _) => Sicuro.Esegui(() => Mostra(DateTime.Now), "Oggi");
        bAgg.Click += (_, _) => Sicuro.Esegui(() => DialogoRiga(null), "Aggiungi riga");
        bDel.Click += (_, _) => Sicuro.Esegui(() => Elimina(null, false), "Elimina riga");
        bTipo.Click += (_, _) => Sicuro.Esegui(SceltaTipo, "Tipo attività");
        bAppr.Click += (_, _) => Sicuro.Esegui(Approva, "Approva riga");
        btnPers.Click += (_, _) => Sicuro.Esegui(SelezionaPersonali, "Seleziona attività personali");
        bSalva.Click += (_, _) => Sicuro.Esegui(() => { SalvaDati(); m.Salva(); Stato("Report salvato alle " + DateTime.Now.ToString("HH:mm:ss"), Verdino); }, "Salva");
        btnStop.Click += (_, _) => Sicuro.Esegui(Stop, "Sospendi Diario");
        bSegn.Click += (_, _) => Sicuro.Esegui(Segnalazione, "Segnalazione");
        bSfoglia.Click += (_, _) => Sicuro.Esegui(() =>
        {
            using var d = new FolderBrowserDialog { Description = "Cartella degli export Excel", SelectedPath = txtCartella.Text };
            if (d.ShowDialog(this) == DialogResult.OK) { txtCartella.Text = d.SelectedPath; m.Imp.CartellaExport = d.SelectedPath; m.SalvaImpostazioni(); }
        }, "Sfoglia");
        bTesto.Click += (_, _) => Sicuro.Esegui(() => { if (Dialoghi.TestoMail(m.Imp.TestoMail, this) is { } v) { m.Imp.TestoMail = v; m.SalvaImpostazioni(); } }, "Testo mail");
        btnMail.Click += (_, _) => Sicuro.Esegui(() => Esporta(null, true), "Salva e prepara mail");
        dtGiorno.ValueChanged += (_, _) => { if (!bloccoData) Sicuro.Esegui(() => Mostra(dtGiorno.Value), "Cambio giorno"); };
        FormClosing += (_, e) => { if (!UscitaVera && e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; Hide(); } };
        m.RigheCambiate += d => { if (Visible && V is not null && V.Dati.Data == d) Aggiorna(); };
    }

    Panel Tile(string chiave, string titolo, int larghezza = 160)
    {
        var p = new Panel { Size = new Size(larghezza, 50), Margin = new Padding(6, 4, 6, 4), BackColor = Color.FromArgb(95, 95, 94) };
        var t = new Label { Text = titolo, ForeColor = Color.Gainsboro, Font = F(8.5f, FontStyle.Bold) }; t.SetBounds(8, 4, larghezza - 12, 16);
        var v = new Label { Text = "-", ForeColor = Bianco, Font = F(11.5f, FontStyle.Bold) }; v.SetBounds(8, 21, larghezza - 10, 26);
        p.Controls.AddRange([t, v]);
        tile[chiave] = v; tilePannello[chiave] = p;
        return p;
    }

    void Stato(string testo, Color fondo) { statoLbl.Text = testo; statoLbl.BackColor = fondo; }
    static string IdRiga(DataGridViewRow row) => row.DataBoundItem is DataRowView dr ? Convert.ToString(dr.Row["Id"]) ?? "" : "";

    // ------------------------------------------------------------------ apertura e aggiornamento

    /// <summary>Show-Report.</summary>
    public void Mostra(DateTime giorno)
    {
        V = new Vista(m.Dati(giorno.Date), m.CalcolaReport);
        m.VistaAperta = V;
        oggettoModificato = false;
        bloccoData = true; dtGiorno.Value = giorno.Date; bloccoData = false;
        Aggiorna();
        // informativa da confermare a ogni apertura
        pnlInfo.Visible = true; pnlInfo.BringToFront();
        btnMail.Enabled = false;
        if (!Visible)
        {
            var wa = Schermo.Lavoro().WorkingArea;
            WindowState = FormWindowState.Normal; StartPosition = FormStartPosition.Manual; Location = new Point(wa.X + 20, wa.Y + 20);
        }
        WindowState = FormWindowState.Maximized;
        Show(); TopMost = true; Activate(); TopMost = false;
        Griglia.UltimaInterazione = DateTime.Now.AddMinutes(-5);
    }

    /// <summary>Update-TabellaReport.</summary>
    public void Aggiorna()
    {
        if (V is null) return;
        V.Aggiorna();
        var rep = V.Report;
        var nomiPiani = V.Dati.Piani.GroupBy(p => p.Id).ToDictionary(x => x.Key, x => x.Last().Attivita);
        // attività in corso: la riga che contiene l'attività rilevata adesso
        idInCorso = null;
        if (V.Dati.Data == m.C.Giorno && m.C.Corrente is { } cur && m.C.Monitoraggio)
            foreach (var r in rep.Righe)
                if (r.Modificato != "SI" && r.Id.StartsWith('A') && r.Inizio <= cur.Inizio && r.Fine >= cur.Inizio) { idInCorso = r.Id; inizioInCorso = r.Inizio; }
        daVerificare = Controlli.DaVerificare(rep.Righe).GroupBy(x => x.Id).ToDictionary(x => x.Key, x => x.Last().Motivo);
        var t = new DataTable("Report");
        foreach (var c in ColReport) t.Columns.Add(c, c == "Scegli" ? typeof(bool) : typeof(string));
        if (giornoSelezioni != V.Dati.Data) { selezionate.Clear(); giornoSelezioni = V.Dati.Data; }
        foreach (var o in Report.RigheOrdinate(rep.Righe, V.Piani))
        {
            var n = t.NewRow();
            n["Scegli"] = selezionate.Contains(o.Id);
            if (o.Oggetto is PianoCalcolato p)
            {
                n["Id"] = p.Id; n["Priorità"] = p.Priorita; n["Stato"] = p.Stato;
                n["Ora inizio"] = p.Inizio?.ToString("HH:mm") ?? ""; n["Ora fine"] = p.Fine?.ToString("HH:mm") ?? "";
                n["HH:MM:SS impiegati"] = p.Consuntivo > 0 ? Testo.OreMinuti(p.Consuntivo) : ""; n["Tempo presunto"] = Testo.FormatMinuti(p.Presunto);
                n["Icona"] = Ps.Si(p.Tipo) ? Catalogo.IconaTipo(p.Tipo) : Ico(0x1F5D3); n["Tipo attività"] = Ps.Si(p.Tipo) ? p.Tipo : "Attività pianificata";
                n["Ragione sociale"] = p.RS; n["Attività svolta"] = p.Attivita;
                n["Rilevato dal PC"] = p.Righe > 0 ? p.Righe + " righe collegate" : "Da collegare alle righe svolte (tasto Collega)";
                n["Tipo"] = "Pianificata"; n["Modificato"] = "SI"; n["In capo a Safetia"] = "";
            }
            else if (o.Oggetto is Riga r)
            {
                n["Id"] = r.Id; n["Priorità"] = r.Priorita;
                n["Stato"] = idInCorso is not null && r.Id == idInCorso ? "IN CORSO"
                    : daVerificare.TryGetValue(r.Id, out var mot) ? "DA VERIFICARE: " + mot
                    : r.Approvata == "SI" ? "Approvata"
                    : Ps.Si(r.Piano) ? "Collegata: " + nomiPiani.GetValueOrDefault(r.Piano, "")
                    : V.AutoCollegate.TryGetValue(r.Id, out var ap) ? "Collegata (auto): " + nomiPiani.GetValueOrDefault(ap, "") : "";
                n["Ora inizio"] = r.Inizio.ToString("HH:mm"); n["Ora fine"] = r.Fine.ToString("HH:mm");
                n["HH:MM:SS impiegati"] = Testo.OreMinuti(r.Secondi());
                n["Icona"] = Catalogo.IconaTipo(r.Tipo); n["Tipo attività"] = r.Tipo; n["In capo a Safetia"] = r.Capo == "SI" ? "SI" : "NO";
                n["Ragione sociale"] = r.RS; n["Attività svolta"] = r.Attivita; n["Miei appunti"] = r.Documenti;
                n["Rilevato dal PC"] = r.Rilevato; n["Tipo"] = r.Tipo; n["Modificato"] = r.Modificato; n["Percorsi"] = r.Percorsi;
            }
            t.Rows.Add(n);
        }
        selezioneSalvata = [];
        foreach (DataGridViewRow row in g.Dgv.SelectedRows) selezioneSalvata.Add(IdRiga(row));
        g.Sorgente = t;
        g.AggiornaFiltri();
        lblScelte.Text = "Attività scelte: " + selezionate.Count;
        Statistiche();
        ultimoAggiornamento = DateTime.Now;
        segmentiVisti = m.C.Segmenti.Count; correnteVisto = m.C.Corrente is not null;
        Schema();
    }

    /// <summary>Update-Statistiche.</summary>
    void Statistiche()
    {
        var rep = V!.Report; var d = V.Dati.Data;
        tile["Giorno"].Text = d.ToString("dddd dd/MM/yyyy", It);
        if (rep.Inizio is DateTime ri)
        {
            tile["Inizio"].Text = ri.ToString("HH:mm:ss") + " - " + rep.Fine!.Value.ToString("HH:mm:ss");
            tile["Lavoro"].Text = Testo.Durata3(rep.Lavoro);
            tile["Pausa"].Text = Testo.Durata3(rep.Pausa);
            tile["Telefonate"].Text = rep.NTelefonate + "  (" + Testo.Durata3(rep.Telefonate) + ")";
            tile["Totale"].Text = Testo.Durata3(rep.Totale);
            var rf = Report.Ripartizione(rep.Righe);
            tile["Fatturato"].Text = Testo.Durata3(rf.Cliente) + "  " + rf.PercCliente.ToString("0.#", It) + "%  (obiettivo " + m.Imp.SogliaVerde.ToString(System.Globalization.CultureInfo.InvariantCulture) + "%)";
            tile["Safetia"].Text = Testo.Durata3(rf.Safetia) + "  " + rf.PercSafetia.ToString("0.#", It) + "%";
            tilePannello["Fatturato"].BackColor = Report.Soglia(rf.PercCliente, m.Imp.SogliaRossa, m.Imp.SogliaVerde) switch
            {
                "rosso" => Color.FromArgb(192, 0, 0), "arancione" => Color.FromArgb(230, 140, 0), _ => Color.FromArgb(0, 140, 60),
            };
        }
        else
        {
            foreach (var k in new[] { "Inizio", "Lavoro", "Pausa", "Telefonate", "Totale", "Fatturato", "Safetia" }) tile[k].Text = "-";
            tilePannello["Fatturato"].BackColor = Color.FromArgb(95, 95, 94);
        }
        AggiornaStato();
        if (!oggettoModificato) txtOggetto.Text = d.ToString("yyyy-MM-dd") + " Diario del giorno - " + m.NomeOperatore;
    }

    /// <summary>Tile "Diario" e tasto SOSPENDI/AVVIA secondo lo stato della rilevazione.</summary>
    public void AggiornaStato()
    {
        var on = m.C.Monitoraggio;
        tile["Stato"].Text = on ? "ATTIVO" : "IN PAUSA";
        tile["Stato"].ForeColor = on ? Color.FromArgb(150, 255, 150) : Color.FromArgb(255, 160, 160);
        var testo = on ? "SOSPENDI DIARIO" : "AVVIA DIARIO";
        if (btnStop.Text != testo)
        {
            btnStop.Text = testo;
            btnStop.BackColor = on ? Color.FromArgb(192, 0, 0) : Color.FromArgb(0, 140, 60);
            btnStop.FlatAppearance.BorderColor = btnStop.BackColor;
            btnStop.Image = Forma(on ? "stop" : "play", 20, Bianco);
            LarghezzaTasto(btnStop, 20);
        }
    }

    /// <summary>Set-StiliRighe: colori e caratteri calcolati una volta per riga dopo ogni aggiornamento.</summary>
    void StiliRighe()
    {
        var dgv = g.Dgv;
        if (!dgv.Columns.Contains("Priorità")) return;
        int iPr = dgv.Columns["Priorità"]!.Index, iSt = dgv.Columns["Stato"]!.Index;
        foreach (var nc in new[] { "Scegli", "Priorità", "Ora inizio", "Ora fine", "HH:MM:SS impiegati", "Tempo presunto", "In capo a Safetia", "Icona" })
            if (dgv.Columns.Contains(nc)) dgv.Columns[nc]!.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
        if (dgv.Columns.Contains("HH:MM:SS impiegati")) dgv.Columns["HH:MM:SS impiegati"]!.DefaultCellStyle.Font = FontGrassetto;
        if (dgv.Columns.Contains("Rilevato dal PC")) dgv.Columns["Rilevato dal PC"]!.DefaultCellStyle.Font = FontPiccolo;
        foreach (DataGridViewRow row in dgv.Rows)
        {
            if (row.DataBoundItem is not DataRowView dr) continue;
            var id = Convert.ToString(dr.Row["Id"]) ?? ""; var tipo = Convert.ToString(dr.Row["Tipo"]) ?? ""; var stato = Convert.ToString(dr.Row["Stato"]) ?? "";
            var st = row.DefaultCellStyle;
            Color back = Color.Empty, fore = Color.Empty;
            if (daVerificare.ContainsKey(id))
            {
                back = Color.FromArgb(255, 160, 160); fore = Color.FromArgb(140, 0, 0);
                st.SelectionBackColor = Color.FromArgb(220, 60, 60); st.SelectionForeColor = Color.White;
            }
            else if (idInCorso is not null && id == idInCorso) back = Color.FromArgb(214, 245, 214);
            else if (Catalogo.NonLavoro(tipo)) { back = GrigioPausa; fore = Color.DimGray; }
            else if (tipo.StartsWith("Telefonata", StringComparison.OrdinalIgnoreCase)) back = AzzurroTel;
            else if (tipo == "Pianificata")
            {
                back = Color.FromArgb(255, 248, 225);
                if (stato is "Eliminata" or "Rimandata") fore = Color.Gray; else if (stato == "Fatta") fore = Color.FromArgb(0, 110, 0);
            }
            if (!back.IsEmpty) st.BackColor = back;
            if (!fore.IsEmpty) st.ForeColor = fore;
            if (Convert.ToString(dr.Row["Modificato"]) == "SI") st.Font = FontCorsivo;
            if (stato == "IN CORSO" || stato.StartsWith("DA VERIFICARE")) row.Cells[iSt].Style.Font = FontGrassetto;
            var pv = Convert.ToString(dr.Row["Priorità"]) ?? "";
            if (ColoriPriorita.TryGetValue(pv, out var cp))
            {
                var cs = row.Cells[iPr].Style;
                cs.BackColor = cp; cs.ForeColor = pv == "C" ? Color.Black : Bianco;
                cs.SelectionBackColor = cp; cs.SelectionForeColor = cs.ForeColor;
                cs.Alignment = DataGridViewContentAlignment.MiddleCenter; cs.Font = FontPriorita;
            }
        }
    }

    /// <summary>Update-SchemaRS: tempo per ragione sociale con barra; clic = filtra la tabella.</summary>
    void Schema()
    {
        var gr = Report.RiepilogoPer(V!.Report.Righe, r => r.RS, "SAFETIA");
        var firma = string.Join(";", gr.Select(x => x.Chiave + "=" + (int)(x.Secondi / 60))) + "|" + idInCorso;
        if (firma == firmaSchema) return;
        firmaSchema = firma;
        var p = pnlSchema;
        p.SuspendLayout();
        foreach (Control c in p.Controls.Cast<Control>().ToList()) c.Dispose();
        p.Controls.Clear();
        // ruling: il titolo una sola volta (lo script lo aggiungeva prima del controllo della firma, raddoppiandolo o perdendolo)
        p.Controls.Add(new Label { Text = "PER RAGIONE SOCIALE", AutoSize = true, Font = F(9.5f, FontStyle.Bold), Margin = new Padding(4, 12, 8, 0) });
        string? rsInCorso = null;
        if (idInCorso is not null) foreach (var r in V.Report.Righe) if (r.Id == idInCorso) rsInCorso = Ps.Si(r.RS) ? r.RS : "SAFETIA";
        var tot = gr.Sum(x => x.Secondi);
        var k = ScalaDpi;
        var tt = new ToolTip();
        foreach (var x in gr)
        {
            var perc = tot > 0 ? 100.0 * x.Secondi / tot : 0;
            var chip = new Panel
            {
                Size = new Size((int)(210 * k), (int)(36 * k)), Margin = new Padding(4), Cursor = Cursors.Hand, BorderStyle = BorderStyle.FixedSingle,
                BackColor = rsInCorso is not null && x.Chiave == rsInCorso ? Color.FromArgb(214, 245, 214) : Color.White,
            };
            var bar = new Panel { BackColor = Ps.Match(x.Chiave, "^(?i)safetia") ? Color.FromArgb(160, 160, 160) : Arancio };
            bar.SetBounds(0, (int)(31 * k), (int)Math.Max(3, 208 * k * perc / 100), (int)(4 * k));
            var ln = new Label { AutoSize = false, AutoEllipsis = true, Text = x.Chiave, Font = F(8.5f, FontStyle.Bold) }; ln.SetBounds((int)(4 * k), (int)(1 * k), (int)(202 * k), (int)(15 * k));
            var lv = new Label { AutoSize = false, Text = Testo.Durata3(x.Secondi) + "   " + perc.ToString("0", It) + "%", ForeColor = Grigio }; lv.SetBounds((int)(4 * k), (int)(16 * k), (int)(202 * k), (int)(15 * k));
            chip.Controls.AddRange([ln, lv, bar]);
            tt.SetToolTip(chip, "Clic: mostra solo le righe di " + x.Chiave + " (di nuovo clic: tutte)");
            var rs = x.Chiave;
            foreach (var c in new Control[] { chip, ln, lv, bar }) c.Click += (_, _) => FiltroRS(rs);
            p.Controls.Add(chip);
        }
        p.ResumeLayout();
    }

    void FiltroRS(string rs)
    {
        if (!g.Filtri.TryGetValue("Ragione sociale", out var tb)) return;
        var nuovo = "=" + rs + "|";
        tb.Text = tb.Text == nuovo ? "" : nuovo;
    }

    /// <summary>Update-InCorso: contatore dell'attività in corso senza ricostruire la tabella.</summary>
    void InCorso()
    {
        if (!Visible || idInCorso is null || g.Filtrata is null || g.Dgv.IsCurrentCellInEditMode) return;
        var ora = DateTime.Now;
        foreach (DataRow r in g.Filtrata.Rows)
        {
            if (Convert.ToString(r["Id"]) != idInCorso) continue;
            r["Ora fine"] = ora.ToString("HH:mm");
            r["HH:MM:SS impiegati"] = Testo.OreMinuti((ora - inizioInCorso).TotalSeconds);
            r["Stato"] = "IN CORSO";
            break;
        }
        if (ultimoAggiornamento is DateTime u) tile["Lavoro"].Text = Testo.Durata3(V!.Report.Lavoro + Math.Max(0, (ora - u).TotalSeconds));
    }

    /// <summary>La parte del timer "Varie" (ogni secondo) che riguarda la finestra.</summary>
    public void Secondo(int secondi)
    {
        if (!Visible || WindowState == FormWindowState.Minimized || V is null) return;
        lblOra.Text = DateTime.Now.ToString("HH:mm:ss");
        var oggiVista = V.Dati.Data == m.C.Giorno;
        var libero = g.Dgv.SelectedRows.Count <= 1 && !pnlInfo.Visible && !g.Dgv.IsCurrentCellInEditMode && (DateTime.Now - Griglia.UltimaInterazione).TotalSeconds > 4
            && Griglia.Trascinando is null && !OutlookOccupato;
        var nuova = m.C.Segmenti.Count != segmentiVisti || (m.C.Corrente is not null) != correnteVisto;
        // ricostruzione completa al massimo ogni 15 secondi
        var daUltimo = ultimoAggiornamento is DateTime u ? (DateTime.Now - u).TotalSeconds : 999;
        if (oggiVista && libero && ((nuova && daUltimo >= 15) || daUltimo >= 60)) Aggiorna();
        else if (oggiVista && secondi % 5 == 0) InCorso();
    }

    // ------------------------------------------------------------------ selezione e modifiche

    List<string> IdSelezionati()
    {
        var ids = new List<string>();
        foreach (DataGridViewRow row in g.Dgv.SelectedRows) ids.Add(IdRiga(row));
        if (ids.Count == 0 && g.Dgv.CurrentRow is { } cr) ids.Add(IdRiga(cr));
        return ids;
    }

    void SalvaDati() => m.Archivio.SalvaOperatore(V!.Dati);

    void ClicCella(DataGridViewCellEventArgs e)
    {
        var s = g.Dgv;
        if (e.RowIndex < 0 || e.ColumnIndex < 0) return;
        if (Griglia.TrascinoFatto) { Griglia.TrascinoFatto = false; return; }
        var nome = s.Columns[e.ColumnIndex].Name;
        var id = IdRiga(s.Rows[e.RowIndex]);
        if (nome == "Scegli")
        {
            // spunta per l'invio delle attività scelte al gestionale
            var dr = ((DataRowView)s.Rows[e.RowIndex].DataBoundItem!).Row;
            if (!selezionate.Remove(id)) selezionate.Add(id);
            dr["Scegli"] = selezionate.Contains(id);
            lblScelte.Text = "Attività scelte: " + selezionate.Count;
            return;
        }
        if (nome == "Priorità")
        {
            if (SceltaPriorita.Copiata != "")
            {
                var att = Convert.ToString(((DataRowView)s.Rows[e.RowIndex].DataBoundItem!).Row["Priorità"]);
                PrioritaRighe([id], att == SceltaPriorita.Copiata ? "" : SceltaPriorita.Copiata);
            }
            else Stato("Clic prima su una lettera A-E (si seleziona), poi sulla cella Priorità. Oppure scrivere la lettera.", ArancioChiaro);
            return;
        }
        if (nome is "Icona" or "Tipo attività") { s.ClearSelection(); s.Rows[e.RowIndex].Selected = true; SceltaTipo(); return; }
        if (!s.Columns[e.ColumnIndex].ReadOnly && ModifierKeys == Keys.None) { s.CurrentCell = s.Rows[e.RowIndex].Cells[e.ColumnIndex]; s.BeginEdit(true); }
    }

    void SceglieTutte()
    {
        // clic sull'intestazione Scegli: tutte le attività visibili (escluse pause e pianificate) oppure nessuna
        var righe = g.Dgv.Rows.Cast<DataGridViewRow>().Select(r => ((DataRowView)r.DataBoundItem!).Row)
            .Where(dr => !Catalogo.NonLavoro(Convert.ToString(dr["Tipo"])) && Convert.ToString(dr["Tipo"]) != "Pianificata").ToList();
        var tutte = righe.All(dr => selezionate.Contains(Convert.ToString(dr["Id"])!));
        foreach (var dr in righe)
        {
            var i = Convert.ToString(dr["Id"])!;
            if (tutte) selezionate.Remove(i); else selezionate.Add(i);
            dr["Scegli"] = !tutte;
        }
        lblScelte.Text = "Attività scelte: " + selezionate.Count;
    }

    /// <summary>Esito di una modifica: avviso, memoria delle aziende e cartelle imparate.</summary>
    bool Esito(EsitoModifica e)
    {
        if (e.Avviso is { } a) Sicuro.Info(a, e.Avvertenza ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        if (e.Azienda is { } az) m.Archivio.AggiungiAzienda(az, DateTime.Today);
        if (e.AppresaPercorsi is { } pp && e.Azienda is { } rs) { m.Archivio.AggiungiAppresa(m.Regole, pp, rs); m.AzzeraInterpretazioni(); }
        return e.Cambiato;
    }

    /// <summary>Apply-Modifica (dalla cella modificata).</summary>
    void ApplicaModifica(string id, string col, string valore)
    {
        if (Esito(V!.Modifica(id, col, valore))) SalvaDati();
        Aggiorna();
    }

    void Avvisi(List<string> avvisi)
    {
        foreach (var a in avvisi.Distinct()) Sicuro.Info(a, MessageBoxIcon.Warning);
    }

    void CopiaPriorita(string lettera)
    {
        var l = SceltaPriorita.Copia(lettera);
        var ids = g.Dgv.SelectedRows.Cast<DataGridViewRow>().Select(IdRiga).ToList();
        if (ids.Count > 0) { PrioritaRighe(ids, l); return; }
        Stato(l != "" ? "Priorità " + lettera + " selezionata: clic sulle celle Priorità per assegnarla (di nuovo clic sulla lettera per deselezionarla)." : "Priorità deselezionata.", ArancioChiaro);
    }

    /// <summary>Set-PrioritaRighe: la riga va subito al suo posto (A in alto).</summary>
    void PrioritaRighe(List<string> ids, string lettera)
    {
        ids = ids.Where(x => x != "").ToList();
        if (ids.Count == 0) return;
        Avvisi(V!.ImpostaPriorita(ids, lettera));
        g.AzzeraOrdine = true;
        SalvaDati(); Aggiorna();
        Stato("Priorità " + (lettera != "" ? lettera : "tolta") + " salvata: righe riordinate A, B, C, D, E.", Verdino);
    }

    void SceltaTipo()
    {
        var ids = IdSelezionati();
        if (ids.Count == 0) { Sicuro.Info("Selezionare prima una o più righe."); return; }
        if (Dialoghi.SceltaTipo(ids.Count, this) is not { } tipo) return;
        Avvisi(V!.ImpostaTipo(ids, tipo));
        SalvaDati(); Aggiorna();
    }

    void Approva()
    {
        var righe = V!.RigheLavoro(IdSelezionati());
        if (righe.Count == 0) { Sicuro.Info("Selezionare le righe rosse da approvare."); return; }
        Avvisi(V.Approva(righe));
        SalvaDati(); Aggiorna();
        var n = daVerificare.Count;
        Stato(n > 0 ? "Righe ancora da verificare: " + n : "Tutte le righe sono verificate: si può inviare il report.", n > 0 ? ArancioChiaro : Verdino);
    }

    /// <summary>Remove-RigheSelezionate: il tempo eliminato diventa pausa; le pianificate restano come "Eliminata".</summary>
    void Elimina(List<string>? idsDati, bool senzaConferma)
    {
        var ids = idsDati ?? IdSelezionati();
        if (ids.Count > 0) g.Dgv.ClearSelection();
        var piani = ids.Where(i => i.StartsWith('Q')).ToList();
        string Domanda(int n) => n == 1 ? "Sei sicuro di eliminare questa riga?" : "Sei sicuro di eliminare queste " + n + " righe?";
        if (piani.Count > 0)
        {
            if (MessageBox.Show(this, Domanda(piani.Count), App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            V!.EliminaPiani(piani);
            SalvaDati(); Aggiorna();
            ids = ids.Except(piani).ToList();
            if (ids.Count == 0) return;
        }
        var righe = V!.RigheEliminabili(ids);
        if (righe.Count == 0) { Sicuro.Info("Selezionare una o più righe di attività (le pause non si eliminano)."); return; }
        if (!senzaConferma && MessageBox.Show(this, Domanda(righe.Count) + "\n\nIl tempo eliminato diventa pausa.", App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        V.Elimina(righe);
        SalvaDati();
        if (personaliSelezionate) { personaliSelezionate = false; btnPers.Text = "Seleziona le attività personali"; LarghezzaTasto(btnPers, 18); }
        Aggiorna();
    }

    /// <summary>Show-DialogoRiga: con orari = attività svolta; senza orari = pianificata.</summary>
    void DialogoRiga(Dialoghi.RigaScritta? prefill)
    {
        Riga? sel = null;
        var ids = IdSelezionati();
        if (ids.Count > 0 && prefill is null) sel = V!.Riga(ids[0]);
        var r = Dialoghi.Riga(V!.Dati.Data, sel, prefill, m.AziendeSuggerite(), this);
        if (r is null) return;
        if (r.Scelte.Count == 0) { Sicuro.Info("Scegliere l'attività con un clic sul tasto del tipo.", MessageBoxIcon.Warning); return; }
        var desc = string.Join(" + ", r.Scelte);
        var rs = r.RS.Trim(); if (rs != "") m.Archivio.AggiungiAzienda(rs, DateTime.Today);
        var tipo = r.Scelte[0];
        var luogo = r.Luogo.Trim();
        var att = desc + (luogo != "" ? " - Luogo: " + luogo : "");
        g.AzzeraOrdine = true;
        if (r.Inizio.Trim() == "" && r.Fine.Trim() == "")
        {
            if (Testo.Minuti(r.Presunto) is not int min) { Sicuro.Info("Tempo previsto: scrivere HH:MM oppure minuti (es. 01:30 o 90).", MessageBoxIcon.Warning); return; }
            V.Pianifica(r.Priorita, rs, att, min, tipo);
            SalvaDati(); Aggiorna();
            Stato("Attività pianificata: " + att, Verdino);
            return;
        }
        if (Testo.OraTesto(r.Inizio) is not TimeSpan ti || Testo.OraTesto(r.Fine) is not TimeSpan tf)
        { Sicuro.Info("Orari non validi: scrivere HH:MM (es. 08:30), oppure lasciarli vuoti per pianificare.", MessageBoxIcon.Warning); return; }
        DateTime i = V.Dati.Data.Add(ti), fi = V.Dati.Data.Add(tf);
        if (fi <= i) { Sicuro.Info("L'ora di fine deve essere successiva all'ora di inizio.", MessageBoxIcon.Warning); return; }
        var sovr = V.Sovrapposte(i, fi);
        var togli = false;
        if (sovr.Count > 0)
        {
            var el = string.Join("\n", sovr.Select(x => "- " + x.Inizio.ToString("HH:mm") + "-" + x.Fine.ToString("HH:mm") + " " + x.Attivita));
            var scelta = Dialoghi.SceltaTre("Le ore inserite si sovrappongono a righe inserite in precedenza:\n" + el,
                ["Aggiungi comunque - vale quello che ho scritto, riduci il tempo delle altre attività", "Modifica gli orari", "Annulla"], this);
            if (scelta == 1) { DialogoRiga(r); return; }
            if (scelta != 0) return;
            togli = true;
        }
        V.Aggiungi(i, fi, rs, att, r.Appunti.Trim(), tipo, r.Priorita, luogo, togli);
        SalvaDati(); Aggiorna();
        Stato("Attività aggiunta: " + i.ToString("HH:mm") + "-" + fi.ToString("HH:mm") + " " + att, Verdino);
    }

    void DialogoPiano()
    {
        if (Dialoghi.Piano(this) is not { } p) return;
        V!.Pianifica(p.Priorita, p.RS, p.Attivita, p.Minuti, "");
        g.AzzeraOrdine = true;
        SalvaDati(); Aggiorna();
    }

    void CollegaPiano()
    {
        var righe = V!.RigheSvolte(IdSelezionati());
        if (righe.Count == 0) { Sicuro.Info("Selezionare le righe svolte (con orario) da collegare a un'attività pianificata."); return; }
        var attivi = V.Piani.Where(p => p.Stato is not ("Eliminata" or "Rimandata")).ToList();
        if (attivi.Count == 0) { Sicuro.Info("Nessuna attività pianificata per questo giorno: usare prima \"Pianifica attività\"."); return; }
        if (Dialoghi.CollegaPiano(righe.Count, attivi, this) is not { } idPiano) return;
        Avvisi(V.Collega(righe, idPiano));
        SalvaDati(); Aggiorna();
    }

    void StatoPiano()
    {
        var ids = IdSelezionati().Where(i => i.StartsWith('Q')).ToList();
        if (ids.Count == 0) { Sicuro.Info("Selezionare una o più attività pianificate."); return; }
        V!.CambiaStatoPiani(ids);
        SalvaDati(); Aggiorna();
    }

    void PianiADomani()
    {
        var ids = IdSelezionati().Where(i => i.StartsWith('Q')).ToList();
        if (ids.Count == 0) { Sicuro.Info("Selezionare le attività pianificate da riportare al giorno dopo."); return; }
        var domani = m.Dati(V!.Dati.Data.AddDays(1));
        var n = V.RiportaADomani(ids, domani);
        m.Archivio.SalvaOperatore(domani); SalvaDati(); Aggiorna();
        Sicuro.Info(n + " attività riportate a " + domani.Data.ToString("dd/MM/yyyy") + ".");
    }

    void SelezionaPersonali()
    {
        var dgv = g.Dgv;
        if (personaliSelezionate)
        {
            dgv.ClearSelection(); personaliSelezionate = false;
            btnPers.Text = "Seleziona le attività personali"; LarghezzaTasto(btnPers, 18);
            Stato("Selezione tolta.", ArancioChiaro);
            return;
        }
        dgv.ClearSelection();
        int n = 0, prima = -1;
        foreach (DataGridViewRow row in dgv.Rows)
            if (daVerificare.ContainsKey(IdRiga(row))) { row.Selected = true; n++; if (prima < 0) prima = row.Index; }
        if (n == 0) { Sicuro.Info("Nessuna attività personale individuata nel giorno visualizzato."); return; }
        try { dgv.FirstDisplayedScrollingRowIndex = prima; } catch { }
        personaliSelezionate = true;
        btnPers.Text = "Deseleziona le attività personali"; LarghezzaTasto(btnPers, 18);
        Stato("Attività personali selezionate: " + n + ". Premere \"Elimina riga\" per toglierle, oppure \"Approva riga\" se sono lavoro.", RossoChiaro);
    }

    /// <summary>Select-RigheId: seleziona le righe e apre la modifica della prima.</summary>
    void SelezionaRighe(IReadOnlyCollection<string> ids)
    {
        var dgv = g.Dgv;
        foreach (var tb in g.Filtri.Values) if (tb.Text != "") tb.Text = "";
        dgv.ClearSelection();
        DataGridViewRow? prima = null;
        foreach (DataGridViewRow row in dgv.Rows) if (ids.Contains(IdRiga(row))) { row.Selected = true; prima ??= row; }
        if (prima is not null)
        {
            try { dgv.FirstDisplayedScrollingRowIndex = prima.Index; } catch { }
            var col = dgv.Columns["Miei appunti"]!.Visible ? "Miei appunti" : "Ragione sociale";
            dgv.CurrentCell = prima.Cells[col]; prima.Selected = true;
            dgv.BeginEdit(true);
        }
        Activate();
    }

    void CambiaGiorno()
    {
        if (Dialoghi.CambiaGiorno(V!.Dati.Data, m.Archivio.GiorniDir, this) is not DateTime d) return;
        Mostra(d);
        var inv = Esportazione.InvioGiorno(m.Archivio.Tabella("log_invii.csv", Esportazione.ColLogInvii), d, m.Imp.UltimoInvioGiorno, m.Imp.UltimoInvio);
        if (inv != "") Sicuro.Info("Il Diario del " + d.ToString("dd/MM/yyyy") + " è già stato inviato (" + inv.Replace("T", " ore ") + ").\nSi può comunque modificare e inviare di nuovo.");
    }

    void Soglie()
    {
        var v = Dialoghi.Chiedi("Soglie in % sulle ore lavorate, separate da ;\nrosso sotto la prima, arancione fino alla seconda (obiettivo), verde dalla seconda in su.\nEsempio: 65;75",
            m.Imp.SogliaRossa.ToString(System.Globalization.CultureInfo.InvariantCulture) + ";" + m.Imp.SogliaVerde.ToString(System.Globalization.CultureInfo.InvariantCulture), this);
        var x = System.Text.RegularExpressions.Regex.Match(v ?? "", @"^\s*(\d{1,3})\s*;\s*(\d{1,3})\s*$");
        if (x.Success && int.Parse(x.Groups[1].Value) < int.Parse(x.Groups[2].Value) && int.Parse(x.Groups[2].Value) <= 100)
        { m.Imp.SogliaRossa = int.Parse(x.Groups[1].Value); m.Imp.SogliaVerde = int.Parse(x.Groups[2].Value); m.SalvaImpostazioni(); Statistiche(); }
        else if (!string.IsNullOrEmpty(v)) Sicuro.Info("Scrivere due numeri crescenti separati da ; (es. 65;75).", MessageBoxIcon.Warning);
    }

    void EditorRegole(string titolo, string file, string intestazione2, string nota)
    {
        var nuove = Dialoghi.EditorRegole(titolo, m.Archivio.TabellaRegole(file), intestazione2, nota, this);
        if (nuove is null) return;
        m.Archivio.SalvaRegole(file, nuove);
        m.RicaricaRegole();
        if (Visible) Aggiorna();
    }

    void ConfermaInfo() => Sicuro.Esegui(() =>
    {
        pnlInfo.Visible = false; btnMail.Enabled = !OutlookOccupato;
        if (invioDopoConferma) { invioDopoConferma = false; Esporta(null, true); }
        var col = new[] { "DataOra", "Utente", "Operatore" };
        var l = m.Archivio.Tabella("conferme_lettura.csv", col);
        l.Add(new Dictionary<string, string>
        {
            ["DataOra"] = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss"), ["Utente"] = Environment.UserName,
            ["Operatore"] = m.Imp.NomeOperatore + " - accordo di riservatezza e informativa accettati, rev." + App.Versione,
        });
        m.Archivio.SalvaTabella("conferme_lettura.csv", col, l);
    }, "Conferma lettura");

    // ------------------------------------------------------------------ Diario

    void Stop()
    {
        if (m.C.Monitoraggio) { m.Sospendi(false); Aggiorna(); }
        else RiavvioAssistenza(false);
    }

    void SpegniConConferma()
    {
        var msg = "Spegnere il Diario del giorno?\n\nIl Diario si ferma finché non si riapre il programma.\nI dati nella tabella NON si azzerano: alla riapertura si ritrovano.";
        if (MessageBox.Show(this, msg, App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes) spegni();
    }

    void ResetDati()
    {
        var d = V!.Dati.Data; var n = V.Report.Righe.Count;
        if (MessageBox.Show(this, "Reset dati: cancellare tutte le attività del " + d.ToString("dd/MM/yyyy") + " (" + n + " righe, comprese pianificazione e correzioni)?",
            App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        if (MessageBox.Show(this, "CONFERMA DEFINITIVA\n\nI dati del " + d.ToString("dd/MM/yyyy") + " verranno cancellati dal report e non saranno più visibili.\nGli Excel già esportati e il registro restano invariati.\n\nProcedere con il reset?",
            App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
        m.Reset(d);
        App.Log("Reset dati del giorno " + d.ToString("yyyy-MM-dd") + " eseguito dall'operatore");
        Mostra(d);
        Stato("Reset eseguito: dati del " + d.ToString("dd/MM/yyyy") + " cancellati.", Verdino);
    }

    /// <summary>Show-RiavvioAssistenza: tre scelte (e basta) per riavviare il Diario.</summary>
    public void RiavvioAssistenza(bool avvio)
    {
        var oggi = m.C.Giorno;
        var g0 = m.Archivio.GiornoDaChiudere(oggi, m.C.Segmenti.Count);
        if (g0 is not DateTime gd) { if (!m.C.Monitoraggio) m.Sospendi(true); if (Visible) Aggiorna(); return; }
        var gs = gd.ToString("yyyy-MM-dd");
        var inviato = m.Imp.UltimoInvioGiorno == gs;
        var haQuando = DateTime.TryParse(m.Imp.UltimoInvio, out var quando);
        if (avvio)
        {
            // all'avvio la domanda serve solo per un giorno precedente da chiudere o un invio di oggi di almeno 6 ore fa
            var serve = (gd < oggi && !inviato) || (gd == oggi && inviato && haQuando && (DateTime.Now - quando).TotalHours >= 6);
            if (!serve) return;
        }
        var nome = gd == oggi ? "di oggi" : gd == oggi.AddDays(-1) ? "di ieri" : "del " + gd.ToString("dd/MM/yyyy");
        var stato = inviato && haQuando ? "report inviato il " + quando.ToString("dd/MM/yyyy") + " alle " + quando.ToString("HH:mm") : "report non ancora inviato";
        var scelta = Dialoghi.Riavvio("Attività " + nome + " (" + gd.ToString("dd/MM/yyyy") + "): " + stato + ".", nome, inviato,
            inviato && haQuando ? " (inviate il " + quando.ToString("dd/MM/yyyy") + " alle " + quando.ToString("HH:mm") + ")" : " (non ancora inviate)");
        App.Log("Avvia Diario: scelta " + scelta + " per il giorno " + gs);
        switch (scelta)
        {
            case 2:
                m.Sospendi(true);
                Mostra(gd);
                // dopo la conferma dell'informativa si apre subito la preparazione della mail
                invioDopoConferma = true;
                Stato("Confermare la lettura dell'informativa: poi si prepara la mail con le attività " + nome + ".", ArancioChiaro);
                break;
            case 3:
                if (gd == oggi) m.NuovoGiornoDiLavoro(V is not null && V.Dati.Data == oggi ? V.Report : null);
                m.Sospendi(true);
                Mostra(DateTime.Now);
                break;
            default:
                m.Sospendi(true);
                if (Visible) Aggiorna();
                break;
        }
    }

    void SceltaCasella(bool sempre)
    {
        Dialoghi.SceltaCasella(m, sempre, Visible ? this : null);
        lblCasella.Text = m.Imp.CasellaMail != "" ? m.Imp.CasellaMail : "(da scegliere)";
    }

    void ApriCartella()
    {
        var c = txtCartella.Text.Trim();
        Directory.CreateDirectory(c);
        System.Diagnostics.Process.Start("explorer.exe", "\"" + c + "\"");
    }

    void Segnalazione() => Dialoghi.Segnalazione(m, txtCartella.Text.Trim(), this, AvviaOutlook);
}
