using Diario.Core;
using static Diario.Grafica;

namespace Diario;

/// <summary>Finestra che compare sopra le altre senza togliere il fuoco a chi sta scrivendo.</summary>
class PannelloSenzaFuoco : Form
{
    protected override bool ShowWithoutActivation => true;
    protected override CreateParams CreateParams
    {
        get { var cp = base.CreateParams; cp.ExStyle |= 0x08 | 0x80; return cp; } // WS_EX_TOPMOST | WS_EX_TOOLWINDOW
    }
}

/// <summary>New-PannelloOrologio: scheda bianca con testata arancione e X, sopra la palette sul monitor di lavoro.</summary>
sealed class PannelloOrologio : PannelloSenzaFuoco
{
    public Panel Corpo { get; }
    public Label Chiudi { get; }

    public PannelloOrologio(string titolo, int altezza)
    {
        FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = true; StartPosition = FormStartPosition.Manual;
        BackColor = Bianco; Font = F(10);
        AutoScaleDimensions = new SizeF(96, 96); AutoScaleMode = AutoScaleMode.Dpi;
        var wa = Schermo.Lavoro().WorkingArea;
        Size = new Size(440, altezza);
        Location = new Point(wa.Right - 452, wa.Bottom - altezza - 12 - 74);
        Load += (_, _) =>
        {
            var w = Schermo.Lavoro().WorkingArea;
            var ph = Palette.Corrente?.Height ?? 66;
            Location = new Point(w.Right - Width - 12, Math.Max(w.Top, w.Bottom - Height - ph - 20));
        };
        var testa = new Panel { Dock = DockStyle.Top, Height = 34, BackColor = Arancio };
        var lt = new Label { Text = titolo, ForeColor = Bianco, Font = F(10, FontStyle.Bold), AutoSize = false, TextAlign = ContentAlignment.MiddleLeft };
        lt.SetBounds(10, 0, 380, 34);
        Chiudi = new Label { Text = "X", ForeColor = Bianco, Font = F(11, FontStyle.Bold), TextAlign = ContentAlignment.MiddleCenter, Cursor = Cursors.Hand };
        Chiudi.SetBounds(408, 0, 30, 34);
        testa.Controls.AddRange([lt, Chiudi]);
        Controls.Add(testa);
        Corpo = new Panel { Dock = DockStyle.Fill, Padding = new Padding(12, 10, 12, 10), BackColor = Bianco };
        Controls.Add(Corpo); Corpo.BringToFront();
        Paint += (_, e) => { using var pn = new Pen(Grigio, 2); e.Graphics.DrawRectangle(pn, 1, 1, Width - 2, Height - 2); };
    }
}

/// <summary>Get-SchermoLavoro: monitor della finestra in primo piano (esclusi i pannelli del Diario).</summary>
static class Schermo
{
    static Screen? ultimo;
    public static readonly HashSet<Form> Miei = [];

    public static Screen Lavoro()
    {
        try
        {
            var h = Win32.FinestraAttiva();
            if (h != IntPtr.Zero && !Miei.Any(f => !f.IsDisposed && f.IsHandleCreated && f.Handle == h)) ultimo = Screen.FromHandle(h);
        }
        catch { }
        return ultimo ??= Screen.FromPoint(Cursor.Position);
    }
}

/// <summary>New-PannelloCategorie: tasti con icona e nome del tipo di attività (uno solo, oppure più con Multipla).</summary>
sealed class SceltaCategorie
{
    public FlowLayoutPanel Panel { get; }
    public string? Scelta { get; private set; }
    public List<string> Scelte { get; } = [];
    public Action<string?>? AlCambio { get; set; }
    readonly List<CheckBox> tasti = [];
    readonly bool multipla;
    bool blocco;

    public SceltaCategorie(IReadOnlyCollection<string>? nomi, string? scelta, bool gruppi = true, int larghezza = 860, bool multipla = false)
    {
        this.multipla = multipla;
        Scelta = scelta;
        if (!string.IsNullOrEmpty(scelta)) Scelte.Add(scelta);
        Panel = new FlowLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = true, MaximumSize = new Size(larghezza, 0) };
        Control? ultimo = null; var gruppo = "";
        foreach (var c in Catalogo.Categorie)
        {
            if (nomi is not null && !nomi.Contains(c.Nome)) continue;
            if (gruppi && c.Gruppo != gruppo)
            {
                if (ultimo is not null) Panel.SetFlowBreak(ultimo, true);
                var lg = new Label { Text = c.Gruppo, AutoSize = true, ForeColor = Arancio, Font = F(9, FontStyle.Bold), Margin = new Padding(3, 8, 3, 2) };
                Panel.Controls.Add(lg); Panel.SetFlowBreak(lg, true); gruppo = c.Gruppo;
            }
            var b = new CheckBox
            {
                Appearance = Appearance.Button, AutoSize = true, FlatStyle = FlatStyle.Flat, TextAlign = ContentAlignment.MiddleLeft,
                Text = c.Nome, Font = F(9), ImageAlign = ContentAlignment.MiddleLeft, TextImageRelation = TextImageRelation.ImageBeforeText,
                Margin = new Padding(2), Padding = new Padding(2, 0, 2, 0), BackColor = Bianco, Cursor = Cursors.Hand, Tag = c,
            };
            b.FlatAppearance.BorderColor = Color.Silver; b.FlatAppearance.CheckedBackColor = Arancio;
            b.Image = Grafica.Icona(c.Icona, 18, ColoreIcona(c.Icona));
            LarghezzaTasto(b, 18);
            b.Checked = c.Nome == scelta;
            Colora(b);
            b.CheckedChanged += (_, _) => Cambiato(b);
            tasti.Add(b); Panel.Controls.Add(b); ultimo = b;
        }
    }

    static void Colora(CheckBox b)
    {
        var c = (Categoria)b.Tag!;
        b.ForeColor = b.Checked ? Bianco : Color.Black;
        b.Image = Grafica.Icona(c.Icona, 18, b.Checked ? Bianco : ColoreIcona(c.Icona));
    }

    void Cambiato(CheckBox s)
    {
        if (blocco) return;
        blocco = true;
        var nome = ((Categoria)s.Tag!).Nome;
        if (multipla)
        {
            if (s.Checked) Scelte.Add(nome); else Scelte.Remove(nome);
            Colora(s);
            Scelta = Scelte.Count > 0 ? Scelte[0] : null;
        }
        else if (s.Checked)
        {
            foreach (var t in tasti) if (t != s) { t.Checked = false; Colora(t); }
            Colora(s); Scelta = nome;
        }
        else s.Checked = true;
        blocco = false;
        AlCambio?.Invoke(Scelta);
    }
}

/// <summary>Lettera di priorità "copiata" nel pannello principale e tasti A-E delle finestre (New-SceltaPriorita).</summary>
sealed class SceltaPriorita
{
    public static readonly Dictionary<string, string> Testi = new()
    {
        ["A"] = "urgente: se non la faccio avrò/creo problemi", ["B"] = "urgente: se non la faccio avrò/creo problemi",
        ["C"] = "importante: fare, ma posso rimandare", ["D"] = "non ho tempo e posso delegarla", ["E"] = "eliminare",
    };
    public static string Copiata { get; private set; } = "";
    static readonly List<SceltaPriorita> aperte = [];
    /// <summary>Tasti A-E del pannello principale (bordo spesso sulla lettera scelta).</summary>
    public static Dictionary<string, Button> TastiPrincipali { get; } = [];

    public string Valore { get; private set; }
    public List<CheckBox> Tasti { get; } = [];
    public Label Etichetta { get; }

    public SceltaPriorita(Control dove, int x, int y)
    {
        Valore = Copiata;
        aperte.RemoveAll(s => s.Tasti.Any(t => t.IsDisposed));
        aperte.Add(this);
        foreach (var k in new[] { "A", "B", "C", "D", "E" })
        {
            var b = new CheckBox
            {
                Appearance = Appearance.Button, FlatStyle = FlatStyle.Flat, Text = k, TextAlign = ContentAlignment.MiddleCenter, Font = F(12, FontStyle.Bold),
                BackColor = ColoriPriorita[k], ForeColor = k == "C" ? Color.Black : Bianco, Tag = k,
            };
            b.SetBounds(x, y, 44, 34);
            b.FlatAppearance.CheckedBackColor = ColoriPriorita[k]; b.FlatAppearance.BorderSize = 1; b.FlatAppearance.BorderColor = Color.Black;
            if (k == Valore) { b.Checked = true; b.FlatAppearance.BorderSize = 2; }
            b.Click += (_, _) =>
            {
                Copia(k);
                Etichetta!.Text = Copiata != "" ? Testi[Copiata] : "(facoltativa)";
            };
            Tasti.Add(b); dove.Controls.Add(b); x += 50;
        }
        Etichetta = new Label { Text = "(facoltativa)", ForeColor = Grigio };
        Etichetta.SetBounds(x + 8, y + 6, 330, 22);
        dove.Controls.Add(Etichetta);
    }

    /// <summary>Clic sulla lettera: si seleziona; di nuovo clic: si deseleziona. Ritorna la lettera ora copiata.</summary>
    public static string Copia(string lettera)
    {
        Copiata = Copiata == lettera ? "" : lettera;
        foreach (var (k, b) in TastiPrincipali) { b.FlatAppearance.BorderSize = k == Copiata ? 4 : 0; b.FlatAppearance.BorderColor = Color.Black; }
        foreach (var s in aperte)
        {
            foreach (var t in s.Tasti)
            {
                if (t.IsDisposed) continue;
                var k = (string)t.Tag!; var sel = k == Copiata;
                t.Checked = sel; t.FlatAppearance.BorderSize = sel ? 2 : 1; t.Text = sel ? "✓" + k : k;
            }
            s.Valore = Copiata;
        }
        return Copiata;
    }
}

/// <summary>Palette sempre visibile: telefonate in arrivo e in uscita, riunione, apri/chiudi il report.</summary>
sealed class Palette : PannelloSenzaFuoco
{
    public static Palette? Corrente { get; private set; }
    sealed record Voce(string Tipo, int Icona, string Testo);
    static readonly Voce[] Voci =
    [
        new("Telefonata ricevuta", 0x1F4F2, "In arrivo"), new("Telefonata fatta", 0x1F4DE, "In uscita"),
        new("Riunione / call", 0x1F465, "Riunione"), new("Apri", 0, "Apri app"),
    ];

    readonly Motore m;
    readonly Label lbl;
    readonly Dictionary<string, Button> tasti = [];
    readonly Func<bool> reportVisibile;
    readonly Action apriChiudi;
    (Point Cursore, Point Form, bool Mosso)? trascina;
    bool spostata;
    public string? Tipo { get; private set; }
    public DateTime Inizio { get; private set; }
    string chiamante = "";

    public Palette(Motore m, Func<bool> reportVisibile, Action apriChiudi)
    {
        this.m = m; this.reportVisibile = reportVisibile; this.apriChiudi = apriChiudi;
        FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = true; StartPosition = FormStartPosition.Manual;
        AutoScaleDimensions = new SizeF(96, 96); AutoScaleMode = AutoScaleMode.Dpi;
        BackColor = Color.FromArgb(50, 50, 50); Size = new Size(4 + 56 * Voci.Length, 60);
        lbl = new Label { Dock = DockStyle.Top, Height = 16, TextAlign = ContentAlignment.MiddleCenter, Font = F(7.5f, FontStyle.Bold), ForeColor = Bianco, Text = "Diario attivo", Cursor = Cursors.SizeAll };
        Controls.Add(lbl);
        lbl.MouseDown += (_, e) => { if (e.Button == MouseButtons.Left) trascina = (Cursor.Position, Location, false); };
        lbl.MouseMove += (_, e) =>
        {
            if (trascina is not { } d || e.Button != MouseButtons.Left) return;
            int dx = Cursor.Position.X - d.Cursore.X, dy = Cursor.Position.Y - d.Cursore.Y;
            if (Math.Abs(dx) > 2 || Math.Abs(dy) > 2) { trascina = d with { Mosso = true }; Location = new Point(d.Form.X + dx, d.Form.Y + dy); }
        };
        lbl.MouseUp += (_, _) =>
        {
            var d = trascina; trascina = null;
            if (d is { Mosso: true }) { spostata = true; m.Imp.PaletteX = Left; m.Imp.PaletteY = Top; m.SalvaImpostazioni(); }
        };
        var wa = Schermo.Lavoro().WorkingArea;
        Location = new Point(wa.Right - Width - 12, wa.Bottom - Height - 8);
        Load += (_, _) =>
        {
            if (m.Imp.PaletteX is int px && m.Imp.PaletteY is int py) { Location = new Point(px, py); spostata = true; }
            else Posiziona();
        };
        var tt = new ToolTip();
        int x = 2;
        foreach (var v in Voci)
        {
            var b = new Button
            {
                FlatStyle = FlatStyle.Flat, BackColor = Color.FromArgb(128, 128, 128), ForeColor = Bianco, Font = F(6.5f, FontStyle.Bold),
                Text = v.Testo, TextAlign = ContentAlignment.BottomCenter, ImageAlign = ContentAlignment.TopCenter, Cursor = Cursors.Hand, Padding = new Padding(0),
                Image = v.Icona != 0 ? Grafica.Icona(Ico(v.Icona), 20, Arancio) : Grafica.IconaApp(20),
            };
            b.FlatAppearance.BorderSize = 1; b.FlatAppearance.BorderColor = Color.FromArgb(90, 90, 90);
            b.SetBounds(x, 18, 54, 40);
            b.Click += (_, _) => Sicuro.Esegui(() => { if (v.Tipo == "Apri") { apriChiudi(); Aggiorna(); } else Cambia(v.Tipo); }, v.Tipo == "Apri" ? "Apri app" : "Palette");
            tt.SetToolTip(b, (v.Tipo == "Apri" ? "Apre o chiude il report delle attività" : "Clic per iniziare, clic di nuovo per terminare: " + v.Tipo) + ". Per spostare la palette trascinare la barra in alto.");
            Controls.Add(b); tasti[v.Tipo] = b; x += 56;
        }
        Schermo.Miei.Add(this);
        Corrente = this;
    }

    public void Posiziona()
    {
        if (spostata || IsDisposed) return;
        var wa = Schermo.Lavoro().WorkingArea;
        var p = new Point(wa.Right - Width - 12, wa.Bottom - Height - 8);
        if (Location != p) Location = p;
    }

    /// <summary>Update-Palette: cambia solo ciò che è cambiato.</summary>
    public void Aggiorna()
    {
        var attiva = m.C.Monitoraggio;
        var baseC = attiva ? Color.FromArgb(0, 140, 60) : Color.FromArgb(128, 128, 128);
        var tl = attiva ? "Diario attivo" : "Diario in pausa";
        if (lbl.Text != tl) { lbl.Text = tl; lbl.BackColor = attiva ? Color.FromArgb(0, 110, 45) : Color.FromArgb(90, 90, 90); }
        foreach (var v in Voci)
        {
            var b = tasti[v.Tipo]; var col = baseC; var tx = v.Testo;
            if (v.Tipo == "Apri") tx = reportVisibile() ? "Chiudi app" : "Apri app";
            else if (Tipo == v.Tipo) { col = Color.FromArgb(192, 0, 0); tx = "FINE " + Testo.Durata3((DateTime.Now - Inizio).TotalSeconds)[3..]; }
            if (b.BackColor.ToArgb() != col.ToArgb()) b.BackColor = col;
            if (b.Text != tx) b.Text = tx;
        }
        if (!Visible) Show();
    }

    /// <summary>Switch-Palette: primo clic inizia, secondo clic (o un'altra voce) termina e chiede i dettagli.</summary>
    public void Cambia(string tipo)
    {
        var ora = DateTime.Now; ora = ora.AddMilliseconds(-ora.Millisecond);
        var prec = Tipo; var ini = Inizio;
        Tipo = null;
        if (prec is not null) Ferma(prec, ini, ora);
        if (prec != tipo)
        {
            Tipo = tipo; Inizio = ora; App.Log("Palette: inizio " + tipo);
            chiamante = tipo.StartsWith("Telefonata") ? NomeChiChiama() : "";
        }
        Aggiorna();
    }

    void Ferma(string tipo, DateTime inizio, DateTime fine)
    {
        if ((fine - inizio).TotalSeconds < 1) fine = inizio.AddSeconds(1);
        App.Log("Palette: fine " + tipo + " " + inizio.ToString("HH:mm:ss") + "-" + fine.ToString("HH:mm:ss"));
        PannelliAttivita.Telefonata(m, tipo, inizio, fine, chiamante);
    }

    /// <summary>Get-NomeChiChiama: nome del chiamante dal titolo della finestra di un programma tipo "ChiChiama".</summary>
    public static string NomeChiChiama()
    {
        try
        {
            foreach (var p in System.Diagnostics.Process.GetProcesses())
            {
                using (p)
                {
                    string t;
                    try { if (!Ps.Match(p.ProcessName, "(?i)chi.?chiama|callerid|caller")) continue; t = p.MainWindowTitle; } catch { continue; }
                    var n = Testo.NomeChiamante(t);
                    if (n.Length >= 3) return n;
                }
            }
        }
        catch { }
        return "";
    }

    protected override void OnFormClosed(FormClosedEventArgs e) { Schermo.Miei.Remove(this); if (Corrente == this) Corrente = null; base.OnFormClosed(e); }
}

/// <summary>Schede che chiedono cosa si è fatto: assenza dal PC, fine telefonata/riunione, promemoria serale.</summary>
static class PannelliAttivita
{
    static readonly string[] TipiPausa = ["Telefonata fatta", "Telefonata ricevuta", "Pausa", "Sopralluogo dal cliente", "Ricevimento clienti", "Riunione / call", "Coordinamento interno", "Emergenze / problemi / imprevisti", "Trasferta", "Varie"];
    public static PannelloOrologio? Pausa { get; private set; }
    static Label? lblPausa;

    static string NuovoId() => "T" + Guid.NewGuid().ToString("N")[..8];
    static Riga Riga(DateTime i, DateTime f, string rs, string att, string tipo, string prio) =>
        new() { Id = NuovoId(), Inizio = i, Fine = f, RS = rs, Attivita = att, Tipo = tipo, Capo = "NO", Priorita = prio };

    static TextBox CampoCliente(Motore m)
    {
        var tb = new TextBox { AutoCompleteMode = AutoCompleteMode.SuggestAppend, AutoCompleteSource = AutoCompleteSource.CustomSource };
        tb.AutoCompleteCustomSource.AddRange([.. m.AziendeSuggerite()]);
        return tb;
    }

    public static bool PausaAperta => Pausa is { IsDisposed: false, Visible: true };

    /// <summary>La scheda aperta si allunga se arriva un altro pezzo della stessa assenza.</summary>
    public static void AggiornaTestoPausa(Intervallo p)
    {
        if (lblPausa is { IsDisposed: false }) lblPausa.Text = "Dalle " + p.Inizio.ToString("HH:mm") + " alle " + p.Fine.ToString("HH:mm") + " (" + Testo.Durata3((p.Fine - p.Inizio).TotalSeconds) + "). Cosa hai fatto? Clic sul tasto:";
    }

    /// <summary>Show-PannelloPausa.</summary>
    public static void MostraPausa(Motore m, Intervallo p0)
    {
        var pn = new PannelloOrologio("Bentornato: eri lontano dal PC", 540);
        var c = pn.Corpo;
        m.Assenze.InCorso = p0;
        var l = new Label { AutoSize = false }; l.SetBounds(12, 6, 410, 40);
        lblPausa = l; AggiornaTestoPausa(p0);
        var cat = new SceltaCategorie(TipiPausa, "Pausa", false, 410);
        cat.Panel.Location = new Point(8, 48);
        var lc = new Label { Text = "Nome del cliente (ragione sociale):" }; lc.SetBounds(12, 276, 410, 20);
        var tb = CampoCliente(m); tb.SetBounds(14, 298, 400, 26);
        var ld = new Label { Text = "Attività svolta (descrizione):" }; ld.SetBounds(12, 330, 410, 20);
        var td = new TextBox(); td.SetBounds(14, 352, 400, 26);
        var lpr = new Label { Text = "Priorità:" }; lpr.SetBounds(12, 394, 70, 22);
        c.Controls.AddRange([ld, td, lpr]);
        var spr = new SceltaPriorita(c, 84, 388);
        var ok = Pulsante(Ico(0x2714) + "  Registra", true); ok.Location = new Point(280, 436);
        var campi = new List<Control> { lc, tb, ld, td, lpr, spr.Etichetta }; campi.AddRange(spr.Tasti);
        cat.AlCambio = nome => { foreach (var k in campi) k.Visible = nome is not null && nome != "Pausa"; };
        foreach (var k in campi) k.Visible = false;
        void Chiusa() { var p = m.Assenze.InCorso ?? p0; m.Assenze.UltimaChiesta = p; m.Assenze.InCorso = null; pn.Close(); }
        ok.Click += (_, _) => Sicuro.Esegui(() =>
        {
            var p = m.Assenze.InCorso ?? p0;
            var tipo = cat.Scelta ?? "";
            if (tipo != "" && tipo != "Pausa")
            {
                var chi = tb.Text.Trim(); var desc = td.Text.Trim();
                if (chi == "") { Sicuro.Info("Scrivere il nome del cliente (oppure SAFETIA per attività interne).", MessageBoxIcon.Warning); return; }
                if (desc == "") { Sicuro.Info("Scrivere la descrizione dell'attività svolta.", MessageBoxIcon.Warning); return; }
                var att = tipo switch { "Telefonata fatta" => "Telefonata fatta: " + desc, "Telefonata ricevuta" => "Telefonata ricevuta: " + desc, _ => tipo + ": " + desc };
                m.Registra(Riga(p.Inizio, p.Fine, chi, att, tipo, spr.Valore));
            }
            Chiusa();
        }, "Registrazione pausa");
        pn.Chiudi.Click += (_, _) => Chiusa();
        c.Controls.AddRange([l, cat.Panel, lc, tb, ok]);
        pn.FormClosed += (_, _) => { Schermo.Miei.Remove(pn); if (m.Assenze.InCorso is { } p) { m.Assenze.UltimaChiesta = p; m.Assenze.InCorso = null; } };
        Schermo.Miei.Add(pn);
        Pausa = pn;
        pn.Show();
    }

    /// <summary>Show-PannelloTelefonata (anche per la riunione).</summary>
    public static void Telefonata(Motore m, string tipo, DateTime inizio, DateTime fine, string chiamante)
    {
        var titolo = tipo switch { "Telefonata ricevuta" => "Fine telefonata in arrivo", "Telefonata fatta" => "Fine telefonata in uscita", _ => "Fine riunione" };
        var pn = new PannelloOrologio(titolo, 340);
        var c = pn.Corpo;
        var l = new Label { AutoSize = false, Text = "Dalle " + inizio.ToString("HH:mm:ss") + " alle " + fine.ToString("HH:mm:ss") + " (" + Testo.Durata3((fine - inizio).TotalSeconds) + ")" };
        l.SetBounds(12, 6, 410, 22);
        var lc = new Label { Text = "Nome del cliente (ragione sociale):" }; lc.SetBounds(12, 32, 410, 20);
        var tb = CampoCliente(m); tb.SetBounds(14, 54, 400, 26);
        var ld = new Label { Text = tipo.StartsWith("Telefonata") ? "Attività svolta (descrizione della telefonata):" : "Attività svolta (descrizione della riunione):" };
        ld.SetBounds(12, 86, 410, 20);
        var td = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical }; td.SetBounds(14, 108, 400, 50);
        tb.Text = chiamante != "" ? chiamante : Palette.NomeChiChiama();
        var lp = new Label { Text = "Priorità:" }; lp.SetBounds(12, 174, 70, 22);
        c.Controls.AddRange([l, lc, tb, ld, td, lp]);
        var sp = new SceltaPriorita(c, 84, 168);
        var ok = Pulsante(Ico(0x2714) + "  Registra", true); ok.Location = new Point(280, 218);
        ok.Click += (_, _) => Sicuro.Esegui(() =>
        {
            var chi = tb.Text.Trim(); var desc = System.Text.RegularExpressions.Regex.Replace(td.Text.Trim(), @"\s*\r?\n\s*", " ");
            if (chi == "") { Sicuro.Info("Scrivere il nome del cliente (oppure SAFETIA per le riunioni interne).", MessageBoxIcon.Warning); return; }
            if (desc == "") { Sicuro.Info("Scrivere la descrizione dell'attività svolta.", MessageBoxIcon.Warning); return; }
            var att = (tipo switch { "Telefonata ricevuta" => "Telefonata ricevuta: ", "Telefonata fatta" => "Telefonata fatta: ", _ => "Riunione: " }) + desc;
            m.Registra(Riga(inizio, fine, chi, att, tipo, sp.Valore));
            pn.Close();
        }, "Registrazione telefonata");
        c.Controls.Add(ok);
        var np = Pulsante("Non registrare, sarà segnata come pausa"); np.Location = new Point(14, 260);
        np.Click += (_, _) => { Sicuro.Esegui(() => m.Registra(Riga(inizio, fine, "", "Pausa", "Pausa", "")), "Telefonata come pausa"); pn.Close(); };
        c.Controls.Add(np);
        pn.Chiudi.Click += (_, _) => { App.Log("Telefonata non registrata (pannello chiuso): " + inizio.ToString("HH:mm:ss")); pn.Close(); };
        pn.FormClosed += (_, _) => Schermo.Miei.Remove(pn);
        Schermo.Miei.Add(pn);
        pn.Show();
    }

    /// <summary>Show-Promemoria: dopo l'ora scelta, una volta al giorno.</summary>
    public static void Promemoria(Motore m, NotifyIcon tray, Action apriReport)
    {
        var pn = new PannelloOrologio("Diario del giorno", 150);
        var b = new Label
        {
            Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter, Cursor = Cursors.Hand, Text = "Clicca qui per aprire l'assistente attività svolte",
            Font = F(13, FontStyle.Bold), ForeColor = Arancio,
        };
        b.Click += (_, _) => { pn.Close(); Sicuro.Esegui(apriReport, "Apertura report"); };
        pn.Corpo.Controls.Add(b);
        pn.Chiudi.Click += (_, _) => pn.Close();
        pn.FormClosed += (_, _) => Schermo.Miei.Remove(pn);
        Schermo.Miei.Add(pn);
        pn.Show();
        m.Imp.UltimoPromemoria = DateTime.Now.ToString("yyyy-MM-dd"); m.SalvaImpostazioni();
        try { tray.ShowBalloonTip(8000, App.Nome, "Clicca qui per aprire l'assistente attività svolte", ToolTipIcon.Info); } catch { }
    }
}
