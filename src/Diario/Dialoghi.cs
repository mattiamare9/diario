using System.Data;
using System.Globalization;
using Diario.Core;
using static Diario.Grafica;

namespace Diario;

/// <summary>Le finestre di dialogo del report (Show-DialogoRiga, Show-SceltaTipo, Show-Legenda...).</summary>
static class Dialoghi
{
    public sealed record RigaScritta(string Inizio, string Fine, string Presunto, string RS, string Luogo, string Appunti, string Priorita, List<string> Scelte);

    static Form Nuova(string titolo, Size? dim = null, float font = 9.5f, bool fissa = true)
    {
        var f = new Form
        {
            AutoScaleDimensions = new SizeF(96, 96), AutoScaleMode = AutoScaleMode.Dpi, Text = titolo, StartPosition = FormStartPosition.CenterParent, Font = F(font),
            Icon = Diario.Icona.DaBitmap(Diario.Icona.Disegna(32, false)),
        };
        if (fissa) { f.FormBorderStyle = FormBorderStyle.FixedDialog; f.MaximizeBox = false; f.MinimizeBox = false; }
        if (dim is { } d) f.Size = d;
        return f;
    }

    /// <summary>Al posto di InputBox: null se annullato.</summary>
    public static string? Chiedi(string testo, string? predefinito, IWin32Window? owner)
    {
        using var f = Nuova(App.Nome, null, 10);
        f.AutoSize = true; f.AutoSizeMode = AutoSizeMode.GrowAndShrink; f.Padding = new Padding(12);
        var fl = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false };
        fl.Controls.Add(new Label { Text = testo, AutoSize = true, MaximumSize = new Size(520, 0), Margin = new Padding(3, 3, 3, 8) });
        var tb = new TextBox { Width = 520, Text = predefinito ?? "" };
        fl.Controls.Add(tb);
        var pb = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Width = 526, Margin = new Padding(0, 10, 0, 0) };
        var an = Pulsante("Annulla"); an.DialogResult = DialogResult.Cancel;
        var ok = Pulsante("OK", true); ok.DialogResult = DialogResult.OK;
        pb.Controls.AddRange([an, ok]);
        fl.Controls.Add(pb);
        f.Controls.Add(fl); f.AcceptButton = ok; f.CancelButton = an;
        if (owner is null) f.StartPosition = FormStartPosition.CenterScreen;
        return f.ShowDialog(owner) == DialogResult.OK ? tb.Text : null;
    }

    /// <summary>Set-NomeOperatore: al primo avvio (o dal menu) il Cognome e Nome per l'oggetto della mail.</summary>
    public static void NomeOperatore(Motore m, bool chiediSempre, IWin32Window? owner)
    {
        if (m.Imp.NomeOperatore != "" && !chiediSempre) return;
        var pred = m.Imp.NomeOperatore;
        if (pred == "")
        {
            // dalla mail dell'operatore (file del vecchio programma), "nome.cognome@" → "Cognome Nome"
            var fe = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SAFETIA", "eplan_operatore.txt");
            try
            {
                var em = File.Exists(fe) ? File.ReadAllText(fe).Trim() : "";
                if (em != "")
                {
                    var parti = em.Split('@')[0].Split('.', '_').Where(x => x != "").Select(x => char.ToUpper(x[0]) + x[1..]).Reverse();
                    pred = string.Join(" ", parti);
                }
            }
            catch { }
        }
        var v = Chiedi("Inserisci Cognome e Nome", pred, owner);
        if (!string.IsNullOrWhiteSpace(v)) { m.Imp.NomeOperatore = v.Trim(); m.SalvaImpostazioni(); }
    }

    /// <summary>Show-Destinatari: report giornaliero e segnalazioni.</summary>
    public static void Destinatari(Motore m, IWin32Window? owner)
    {
        using var f = Nuova("Destinatari delle mail", new Size(640, 300), 10);
        f.StartPosition = FormStartPosition.CenterScreen; f.TopMost = true;
        var l0 = new Label { Text = "Indirizzi a cui inviare le mail (più indirizzi separati da ;). Si possono cambiare in Impostazioni." }; l0.SetBounds(14, 12, 600, 40);
        var l1 = new Label { Text = "Report attività del giorno (es. il proprio responsabile):" }; l1.SetBounds(14, 58, 600, 22);
        var t1 = new TextBox { Text = m.Imp.Destinatario }; t1.SetBounds(14, 82, 596, 26);
        var l2 = new Label { Text = "Segnalazioni per migliorare questo software (chi cura il programma):" }; l2.SetBounds(14, 118, 600, 22);
        var t2 = new TextBox { Text = m.Imp.DestSegnalazioni }; t2.SetBounds(14, 142, 596, 26);
        var ok = Pulsante(Ico(0x2714) + "  Salva", true); ok.Location = new Point(400, 196); ok.DialogResult = DialogResult.OK;
        var an = Pulsante("Più tardi"); an.Location = new Point(520, 196); an.DialogResult = DialogResult.Cancel;
        f.AcceptButton = ok; f.CancelButton = an;
        f.Controls.AddRange([l0, l1, t1, l2, t2, ok, an]);
        while (f.ShowDialog(owner) == DialogResult.OK)
        {
            var c1 = Esportazione.ControllaDestinatari(t1.Text); var c2 = Esportazione.ControllaDestinatari(t2.Text);
            var err = c1.Scartati.Concat(c2.Scartati).ToList();
            if (err.Count > 0) { Sicuro.Info("Indirizzi non validi:\n" + string.Join("\n", err), MessageBoxIcon.Warning); continue; }
            m.Imp.Destinatario = string.Join("; ", c1.Validi); m.Imp.DestSegnalazioni = string.Join("; ", c2.Validi); m.SalvaImpostazioni();
            App.Log("Destinatari delle mail aggiornati");
            break;
        }
    }

    /// <summary>Select-CasellaOutlook: la casella resta memorizzata su questo PC. "" se nessuna.</summary>
    public static string SceltaCasella(Motore m, bool chiediSempre, IWin32Window? owner)
    {
        if (m.Imp.CasellaMail != "" && !chiediSempre) return m.Imp.CasellaMail;
        var caselle = Outlook.Caselle();
        if (caselle.Count == 0) { Sicuro.Info("In Outlook non risulta nessuna casella di posta configurata.", MessageBoxIcon.Warning); return ""; }
        using var f = Nuova("Casella di posta per l'invio del report", new Size(560, Math.Min(600, 150 + 46 * caselle.Count)), 10);
        f.StartPosition = FormStartPosition.CenterScreen; f.TopMost = true;
        var l = new Label { Text = "Scegliere la casella di Outlook da cui inviare il report:" }; l.SetBounds(14, 12, 520, 22);
        f.Controls.Add(l);
        string? scelta = null; int y = 42;
        foreach (var c in caselle)
        {
            var b = Pulsante(Ico(0x2709) + "  " + c, c == m.Imp.CasellaMail);
            b.TextAlign = ContentAlignment.MiddleLeft; b.Location = new Point(14, y); b.MinimumSize = new Size(516, 38);
            b.Click += (_, _) => { scelta = c; f.DialogResult = DialogResult.OK; f.Close(); };
            f.Controls.Add(b); y += 46;
        }
        var an = Pulsante("Annulla"); an.DialogResult = DialogResult.Cancel; an.Location = new Point(440, y + 4); f.CancelButton = an; f.Controls.Add(an);
        if (f.ShowDialog(owner) == DialogResult.OK && scelta is not null)
        {
            m.Imp.CasellaMail = scelta; m.SalvaImpostazioni();
            App.Log("Casella mail di invio: " + scelta);
        }
        return m.Imp.CasellaMail;
    }

    public static string? TestoMail(string testo, IWin32Window owner)
    {
        using var f = Nuova("Testo della mail", new Size(640, 380), 10, false);
        var t = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill, Text = testo, AcceptsReturn = true };
        var l = new Label { Dock = DockStyle.Bottom, Height = 22, ForeColor = Grigio, Text = "Segnaposto ammessi: {Nome} {Data} {Righe} {Tabella}. Senza {Tabella} la tabella va in fondo al testo." };
        var pb = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 44, FlowDirection = FlowDirection.RightToLeft };
        var an = Pulsante("Annulla"); an.DialogResult = DialogResult.Cancel; var ok = Pulsante("OK", true); ok.DialogResult = DialogResult.OK;
        pb.Controls.AddRange([an, ok]);
        f.Controls.Add(t); f.Controls.Add(l); f.Controls.Add(pb);
        return f.ShowDialog(owner) == DialogResult.OK ? t.Text : null;
    }

    /// <summary>Show-SceltaTipo: un clic sul tasto del tipo chiude la finestra.</summary>
    public static string? SceltaTipo(int n, IWin32Window owner)
    {
        using var f = Nuova("Tipo di attività per " + n + " righe", new Size(760, 480), 9);
        var cat = new SceltaCategorie(null, "", true, 720);
        cat.Panel.Location = new Point(12, 8);
        cat.AlCambio = _ => { f.DialogResult = DialogResult.OK; f.Close(); };
        var an = Pulsante("Annulla"); an.DialogResult = DialogResult.Cancel; f.CancelButton = an;
        f.Controls.AddRange([cat.Panel, an]);
        f.Shown += (_, _) => { an.Location = new Point(f.ClientSize.Width - an.Width - 24, cat.Panel.Bottom + 12); f.ClientSize = new Size(f.ClientSize.Width, cat.Panel.Bottom + 60); };
        return f.ShowDialog(owner) == DialogResult.OK ? cat.Scelta : null;
    }

    /// <summary>Show-DialogoRiga: Aggiungi / Pianifica.</summary>
    public static RigaScritta? Riga(DateTime giorno, Riga? sel, RigaScritta? prefill, List<string> aziende, IWin32Window owner)
    {
        using var f = Nuova("Aggiungi / Pianifica attività", new Size(760, 600), 9);
        f.AutoScroll = true;
        var nota = new Label
        {
            ForeColor = Grigio,
            Text = "Giorno " + giorno.ToString("dd/MM/yyyy") + ". CON gli orari = attività svolta (anche a PC spento, es. sopralluogo). SENZA orari = attività pianificata: va in alto e si collega da sola alle attività dello stesso cliente. L'attività è il tasto scelto qui sotto.",
        };
        nota.SetBounds(10, 6, 730, 30);
        f.Controls.Add(nota);
        var campi = new Dictionary<string, TextBox>();
        int y = 38;
        void Campo(string etichetta, string chiave, int x, int w, int lx)
        {
            var l = new Label { Text = etichetta }; l.SetBounds(lx, y + 3, x - lx - 4, 20);
            var t = new TextBox(); t.SetBounds(x, y, w, 22);
            f.Controls.AddRange([l, t]); campi[chiave] = t;
        }
        Campo("Ora inizio", "Inizio", 110, 70, 10); Campo("Ora fine", "Fine", 270, 70, 200); Campo("Tempo previsto", "Pres", 450, 70, 350);
        y += 28; Campo("Azienda", "RS", 110, 630, 10);
        y += 28; Campo("Luogo", "Luogo", 110, 630, 10);
        y += 28; Campo("Miei appunti", "Doc", 110, 630, 10);
        campi["RS"].AutoCompleteMode = AutoCompleteMode.SuggestAppend; campi["RS"].AutoCompleteSource = AutoCompleteSource.CustomSource;
        campi["RS"].AutoCompleteCustomSource.AddRange([.. aziende]);
        if (sel is not null) { campi["Inizio"].Text = sel.Inizio.ToString("HH:mm"); campi["Fine"].Text = sel.Fine.ToString("HH:mm"); }
        if (prefill is not null)
        {
            campi["Inizio"].Text = prefill.Inizio; campi["Fine"].Text = prefill.Fine; campi["Pres"].Text = prefill.Presunto;
            campi["RS"].Text = prefill.RS; campi["Luogo"].Text = prefill.Luogo; campi["Doc"].Text = prefill.Appunti;
        }
        y += 30;
        var lpr = new Label { Text = "Priorità" }; lpr.SetBounds(10, y + 6, 96, 20); f.Controls.Add(lpr);
        var sp = new SceltaPriorita(f, 110, y);
        for (int i = 0; i < sp.Tasti.Count; i++) { var t = sp.Tasti[i]; t.Size = new Size(40, 28); t.Left = 110 + 44 * i; t.Font = F(10, FontStyle.Bold); }
        sp.Etichetta.Left = 110 + 44 * 5 + 6;
        y += 32;
        var lt = new Label { Text = "Tipo di attività (clic sul tasto):", Font = F(9, FontStyle.Bold) }; lt.SetBounds(10, y, 400, 18);
        f.Controls.Add(lt);
        var cat = new SceltaCategorie(null, "", true, 720, multipla: true);
        cat.Panel.Location = new Point(8, y + 18);
        f.Controls.Add(cat.Panel);
        var avv = new Label { AutoSize = true, ForeColor = Color.FromArgb(192, 0, 0), Font = F(9, FontStyle.Bold), Text = "Se possibile sarebbe meglio dividere le attività", Visible = false, Location = new Point(300, y) };
        f.Controls.Add(avv);
        cat.AlCambio = _ => avv.Visible = cat.Scelte.Count > 1;
        if (prefill is not null)
            foreach (var cb in cat.Panel.Controls.OfType<CheckBox>()) if (cb.Tag is Categoria c && prefill.Scelte.Contains(c.Nome)) cb.Checked = true;
        var ok = Pulsante(Ico(0x2795) + "  Aggiungi", true); var an = Pulsante("Annulla");
        ok.DialogResult = DialogResult.OK; an.DialogResult = DialogResult.Cancel;
        f.AcceptButton = ok; f.CancelButton = an;
        f.Controls.AddRange([ok, an]);
        f.Shown += (_, _) =>
        {
            var yy = cat.Panel.Bottom + 8;
            an.Location = new Point(f.ClientSize.Width - an.Width - 16, yy);
            ok.Location = new Point(an.Left - ok.Width - 8, yy);
            f.ClientSize = new Size(f.ClientSize.Width, Math.Min(yy + ok.Height + 12, Screen.FromControl(f).WorkingArea.Height - 40));
        };
        if (f.ShowDialog(owner) != DialogResult.OK) return null;
        return new RigaScritta(campi["Inizio"].Text, campi["Fine"].Text, campi["Pres"].Text, campi["RS"].Text, campi["Luogo"].Text, campi["Doc"].Text, sp.Valore, [.. cat.Scelte]);
    }

    /// <summary>Show-DialogoPiano.</summary>
    public static (string Priorita, string RS, string Attivita, int Minuti)? Piano(IWin32Window owner)
    {
        using var f = Nuova("Pianifica attività da fare", new Size(760, 330), 10);
        var lp = new Label { Text = "Priorità" }; lp.SetBounds(14, 16, 140, 22); f.Controls.Add(lp);
        var sp = new SceltaPriorita(f, 160, 10);
        var campi = new Dictionary<string, TextBox>(); int y = 56;
        foreach (var (t0, k) in new[] { ("Ragione sociale", "RS"), ("Che cosa", "Att"), ("Tempo presunto (HH:MM)", "Pres") })
        {
            var l = new Label { Text = t0 }; l.SetBounds(14, y + 3, 145, 22);
            var t = new TextBox(); t.SetBounds(160, y, 560, 26);
            f.Controls.AddRange([l, t]); campi[k] = t; y += 36;
        }
        var nota = new Label { Text = "Durante la giornata selezionare le righe svolte e premere \"Collega a pianificata\": il tempo consuntivo si calcola da solo.", ForeColor = Grigio };
        nota.SetBounds(14, y + 2, 710, 40); f.Controls.Add(nota);
        var ok = Pulsante(Ico(0x2795) + "  Pianifica", true); ok.Location = new Point(480, 236); ok.DialogResult = DialogResult.OK;
        var an = Pulsante("Annulla"); an.Location = new Point(626, 236); an.DialogResult = DialogResult.Cancel;
        f.AcceptButton = ok; f.CancelButton = an; f.Controls.AddRange([ok, an]);
        if (f.ShowDialog(owner) != DialogResult.OK) return null;
        if (campi["Att"].Text.Trim() == "") { Sicuro.Info("Scrivere che cosa c'è da fare.", MessageBoxIcon.Warning); return null; }
        if (Testo.Minuti(campi["Pres"].Text) is not int min) { Sicuro.Info("Tempo presunto: scrivere HH:MM oppure minuti (es. 01:30 o 90).", MessageBoxIcon.Warning); return null; }
        return (sp.Valore, campi["RS"].Text.Trim(), campi["Att"].Text.Trim(), min);
    }

    /// <summary>Show-CollegaPiano: un tasto per ogni attività pianificata attiva.</summary>
    public static string? CollegaPiano(int n, List<PianoCalcolato> attivi, IWin32Window owner)
    {
        using var f = Nuova("Collega " + n + " righe a un'attività pianificata", new Size(760, 460), 10, false);
        var fl = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, WrapContents = false, AutoScroll = true, Padding = new Padding(8) };
        string? scelta = null;
        foreach (var p in attivi.OrderBy(p => Testo.Rango(p.Priorita)))
        {
            var b = new Button
            {
                FlatStyle = FlatStyle.Flat, AutoSize = true, MinimumSize = new Size(700, 40), TextAlign = ContentAlignment.MiddleLeft, BackColor = Bianco,
                Text = "  " + (Ps.Si(p.Priorita) ? p.Priorita : "-") + "   " + (Ps.Si(p.RS) ? p.RS + " - " : "") + p.Attivita + "   (presunto " + Testo.FormatMinuti(p.Presunto) + ")",
            };
            if (ColoriPriorita.TryGetValue(p.Priorita ?? "", out var cp)) { b.FlatAppearance.BorderColor = cp; b.FlatAppearance.BorderSize = 3; }
            b.Click += (_, _) => { scelta = p.Id; f.DialogResult = DialogResult.OK; f.Close(); };
            fl.Controls.Add(b);
        }
        f.Controls.Add(fl);
        return f.ShowDialog(owner) == DialogResult.OK ? scelta : null;
    }

    /// <summary>Show-CambiaGiorno: calendario con i giorni che hanno attività in grassetto.</summary>
    public static DateTime? CambiaGiorno(DateTime attuale, string giorniDir, IWin32Window owner)
    {
        using var f = Nuova("Cambia giorno", null, 10);
        f.AutoSize = true; f.AutoSizeMode = AutoSizeMode.GrowAndShrink; f.Padding = new Padding(10);
        var cal = new MonthCalendar { MaxSelectionCount = 1, MaxDate = DateTime.Today.AddDays(30), Location = new Point(10, 10) };
        cal.SetDate(attuale);
        var giorni = new List<DateTime>();
        if (Directory.Exists(giorniDir))
            foreach (var d in Directory.GetDirectories(giorniDir))
                if (DateTime.TryParseExact(Path.GetFileName(d), "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var g)) giorni.Add(g);
        cal.BoldedDates = [.. giorni];
        var ok = Pulsante("Apri il giorno", true); ok.DialogResult = DialogResult.OK;
        var an = Pulsante("Annulla"); an.DialogResult = DialogResult.Cancel;
        var pb = new FlowLayoutPanel { AutoSize = true, Location = new Point(10, 200) }; pb.Controls.AddRange([ok, an]);
        f.Controls.AddRange([cal, pb]); f.AcceptButton = ok; f.CancelButton = an;
        f.Shown += (_, _) => pb.Top = cal.Bottom + 8;
        return f.ShowDialog(owner) == DialogResult.OK ? cal.SelectionStart.Date : null;
    }

    /// <summary>Show-SceltaTre: un tasto per ogni scelta; -1 se chiusa.</summary>
    public static int SceltaTre(string testo, string[] scelte, IWin32Window owner)
    {
        using var f = Nuova(App.Nome, null, 9.5f);
        f.AutoSize = true; f.AutoSizeMode = AutoSizeMode.GrowAndShrink; f.Padding = new Padding(12);
        var fl = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false };
        fl.Controls.Add(new Label { AutoSize = true, MaximumSize = new Size(560, 0), Text = testo, Margin = new Padding(3, 3, 3, 10) });
        int n = -1;
        for (int k = 0; k < scelte.Length; k++)
        {
            var i = k;
            var b = Pulsante(scelte[k], k == 0); b.MinimumSize = new Size(560, 30); b.Width = Math.Max(560, b.Width); b.TextAlign = ContentAlignment.MiddleLeft;
            b.Click += (_, _) => { n = i; f.Close(); };
            fl.Controls.Add(b);
        }
        f.Controls.Add(fl);
        f.ShowDialog(owner);
        return n;
    }

    /// <summary>Show-RiavvioAssistenza: le tre scelte (1 ricomincia, 2 invia, 3 nuovo giorno da tabella vuota).</summary>
    public static int Riavvio(string testo, string nome, bool inviato, string quando)
    {
        using var f = Nuova("Avvia Diario", null, 11);
        f.ControlBox = false; f.StartPosition = FormStartPosition.CenterScreen; f.TopMost = true;
        f.AutoSize = true; f.AutoSizeMode = AutoSizeMode.GrowAndShrink; f.Padding = new Padding(14);
        var fl = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false };
        fl.Controls.Add(new Label { AutoSize = true, MaximumSize = new Size(720, 0), Margin = new Padding(3, 3, 3, 12), Text = testo });
        int scelta = 0;
        var voci = new (int N, string Ico, string Testo, bool Attivo)[]
        {
            (1, Ico(0x25B6), "Ricomincia da dove aveva sospeso - stesso giorno di lavoro", true),
            (2, Ico(0x2709), "E' un nuovo giorno di lavoro - invia le attività " + nome + " non ancora inviate", true),
            (3, Ico(0x1F5D1), "E' un nuovo giorno di lavoro - cancella le attività " + nome + " già inviate e riparti da tabella vuota" + quando, inviato),
        };
        foreach (var v in voci)
        {
            var b = Pulsante(v.Ico + "  " + v.Testo, v.N == 1);
            b.Font = F(11, v.N == 1 ? FontStyle.Bold : FontStyle.Regular); LarghezzaTasto(b, 22);
            b.MinimumSize = new Size(720, 48); b.Height = 48; b.Width = Math.Max(720, b.Width); b.TextAlign = ContentAlignment.MiddleLeft; b.Margin = new Padding(3, 4, 3, 4);
            b.Enabled = v.Attivo;
            b.Click += (_, _) => { scelta = v.N; f.Close(); };
            fl.Controls.Add(b);
        }
        f.Controls.Add(fl);
        f.ShowDialog();
        return scelta;
    }

    /// <summary>Show-ControlloPersonali: righe spuntabili (già spuntate), "Modifica testi" o "Elimina e poi invia".</summary>
    public static (string Scelta, List<string> Scelti, List<string> NonScelti) ControlloPersonali(List<DaVerificare> dv, IWin32Window owner)
    {
        using var f = Nuova("Controllo prima dell'invio - attività che sembrano personali", new Size(1000, 560), 10, false);
        f.MinimizeBox = false;
        var l = new Label
        {
            Dock = DockStyle.Top, Height = 64, Padding = new Padding(10, 8, 10, 0),
            Text = "Queste " + dv.Count + " attività sembrano non relative al lavoro per SAFETIA. Le righe spuntate:\n" +
                "- con \"Elimina e poi invia\" vengono eliminate (il tempo diventa pausa) e si prosegue con l'invio; le righe non spuntate sono considerate lavoro e inviate;\n" +
                "- con \"Modifica testi\" si torna alla tabella con le righe selezionate per correggerle.",
        };
        var g = new DataGridView
        {
            Dock = DockStyle.Fill, AllowUserToAddRows = false, AllowUserToDeleteRows = false, RowHeadersVisible = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, BackgroundColor = Color.White, EditMode = DataGridViewEditMode.EditOnEnter,
        };
        g.Columns.Add(new DataGridViewCheckBoxColumn { HeaderText = "Scegli", FillWeight = 8 });
        foreach (var (h, w) in new[] { ("Orario", 14f), ("Motivo", 26f), ("Attività svolta", 52f) }) g.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = h, FillWeight = w, ReadOnly = true });
        foreach (var x in dv)
        {
            var i = g.Rows.Add(true, x.Inizio.ToString("HH:mm") + " - " + x.Fine.ToString("HH:mm"), x.Motivo, x.Attivita);
            g.Rows[i].Tag = x.Id;
            g.Rows[i].DefaultCellStyle.BackColor = Color.FromArgb(255, 205, 205);
        }
        g.CurrentCellDirtyStateChanged += (_, _) => { if (g.IsCurrentCellDirty) g.CommitEdit(DataGridViewDataErrorContexts.CurrentCellChange); };
        var pb = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 56, FlowDirection = FlowDirection.RightToLeft, BackColor = Grigio, Padding = new Padding(6, 8, 6, 6) };
        var bInv = Pulsante(Ico(0x1F5D1) + "  Elimina e poi invia", true);
        var bMod = Pulsante(Ico(0x1F4DD) + "  Modifica testi");
        var bTutte = Pulsante("Spunta / togli tutte");
        pb.Controls.AddRange([bInv, bMod, bTutte]);
        string scelta = ""; var scelti = new List<string>(); var non = new List<string>();
        void Leggi()
        {
            scelti.Clear(); non.Clear();
            foreach (DataGridViewRow r in g.Rows) (r.Cells[0].Value is true ? scelti : non).Add((string)r.Tag!);
        }
        bTutte.Click += (_, _) =>
        {
            var tutte = g.Rows.Cast<DataGridViewRow>().All(r => r.Cells[0].Value is true);
            foreach (DataGridViewRow r in g.Rows) r.Cells[0].Value = !tutte;
        };
        bMod.Click += (_, _) => { Leggi(); scelta = "modifica"; f.Close(); };
        bInv.Click += (_, _) =>
        {
            Leggi();
            var n = scelti.Count;
            var dom = n == 0 ? "Nessuna riga spuntata: tutte le righe sono considerate lavoro e inviate. Proseguire?"
                : n == 1 ? "Sei sicuro di eliminare questa riga e poi inviare?" : "Sei sicuro di eliminare queste " + n + " righe e poi inviare?";
            if (MessageBox.Show(f, dom, App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes) { scelta = "elimina"; f.Close(); }
        };
        f.Controls.Add(g); f.Controls.Add(l); f.Controls.Add(pb);
        f.ShowDialog(owner);
        return (scelta, scelti, non);
    }

    /// <summary>Show-EditorRegole: null se annullato.</summary>
    public static List<Regola>? EditorRegole(string titolo, List<Regola> regole, string intestazione2, string nota, IWin32Window owner)
    {
        using var f = Nuova(titolo, new Size(720, 520), 9.5f, false);
        var info = new Label { Dock = DockStyle.Top, Height = 48, Text = nota, Padding = new Padding(6) };
        var g = new DataGridView { Dock = DockStyle.Fill, AllowUserToAddRows = true, AllowUserToDeleteRows = true, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill };
        g.Columns.Add("Parola", "Parola chiave (nel nome file, cartella o finestra)"); g.Columns.Add("Valore", intestazione2);
        foreach (var r in regole) g.Rows.Add(r.Parola, r.Valore);
        var pb = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 44, FlowDirection = FlowDirection.RightToLeft };
        var an = Pulsante("Annulla"); an.DialogResult = DialogResult.Cancel;
        var ok = Pulsante("Salva", true); ok.DialogResult = DialogResult.OK;
        var del = Pulsante(Ico(0x1F5D1) + "  Elimina riga");
        bool Conferma() => MessageBox.Show(f, "Sei sicuro di eliminare questa riga?", App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
        del.Click += (_, _) =>
        {
            var r = g.CurrentRow;
            if (r is null || r.IsNewRow) { Sicuro.Info("Selezionare la riga da eliminare."); return; }
            if (Conferma()) g.Rows.Remove(r);
        };
        g.UserDeletingRow += (_, e) => { if (!Conferma()) e.Cancel = true; };
        pb.Controls.AddRange([an, ok, del]);
        f.Controls.Add(g); f.Controls.Add(info); f.Controls.Add(pb);
        if (f.ShowDialog(owner) != DialogResult.OK) return null;
        var nuove = new List<Regola>();
        foreach (DataGridViewRow row in g.Rows)
        {
            if (row.IsNewRow) continue;
            var p = Convert.ToString(row.Cells[0].Value) ?? ""; var v = Convert.ToString(row.Cells[1].Value) ?? "";
            if (p.Trim() != "" && v.Trim() != "") nuove.Add(new Regola(p.Trim(), v.Trim()));
        }
        return nuove;
    }

    /// <summary>Show-Legenda con esportazione in Excel.</summary>
    public static void Legenda(IWin32Window owner, string cartella)
    {
        using var f = Nuova("SAFETIA - Diario del giorno - Legenda tasti - Revisione: " + App.Versione + " " + App.DataRev, new Size(1150, 760), 10, false);
        var t = new DataTable("Legenda");
        foreach (var c in new[] { "Gruppo", "Icona", "Tasto", "Descrizione", "Simbolo" }) t.Columns.Add(c, typeof(string));
        foreach (var r in Core.Legenda.Tasti())
        {
            var n = t.NewRow(); n["Gruppo"] = r.Gruppo; n["Tasto"] = r.Tasto; n["Descrizione"] = r.Descrizione; n["Simbolo"] = r.Icona; n["Icona"] = r.Icona;
            t.Rows.Add(n);
        }
        var ctx = new Griglia("Legenda") { Nascoste = ["Simbolo"], Pesi = new() { ["Gruppo"] = 18, ["Icona"] = 5, ["Tasto"] = 22, ["Descrizione"] = 55 } };
        ctx.Dgv.ScrollBars = ScrollBars.Vertical;
        ctx.Dgv.CellPainting += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0 || ctx.Dgv.Columns[e.ColumnIndex].Name != "Icona") return;
            var sel = (e.State & DataGridViewElementStates.Selected) != 0;
            e.PaintBackground(e.CellBounds, sel);
            var ic = e.Value as string ?? "";
            Bitmap? img = ic.Length == 1 && "ABCDE".Contains(ic) ? Lettera(ic, 24) : ic != "" && ic != "-" ? Grafica.Icona(ic, 24, ColoreIcona(ic)) : null;
            if (img is not null) e.Graphics!.DrawImage(img, e.CellBounds.X + (e.CellBounds.Width - img.Width) / 2, e.CellBounds.Y + 3, img.Width, img.Width);
            e.Handled = true;
        };
        var grassetto = F(10, FontStyle.Bold); var corsivo = F(10, FontStyle.Italic);
        ctx.Dgv.CellFormatting += (_, e) =>
        {
            if (e.RowIndex < 0 || ctx.Dgv.Columns[e.ColumnIndex].Name != "Tasto" || e.CellStyle is null) return;
            e.CellStyle.Font = grassetto;
            switch (Convert.ToString(e.Value))
            {
                case "Riga grigia": e.CellStyle.BackColor = GrigioPausa; break;
                case "Riga azzurra": e.CellStyle.BackColor = AzzurroTel; break;
                case "Riga gialla": e.CellStyle.BackColor = Color.FromArgb(255, 248, 225); break;
                case "Testo in corsivo": e.CellStyle.Font = corsivo; break;
            }
        };
        var pb = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 46, FlowDirection = FlowDirection.RightToLeft, BackColor = Grigio };
        var bc = Pulsante("Chiudi"); bc.DialogResult = DialogResult.Cancel;
        var bx = Pulsante(Ico(0x1F4CA) + "  Esporta in Excel", true);
        bx.Click += (_, _) => Sicuro.Esegui(() => EsportaLegenda(ctx.Filtrata, cartella), "Esporta legenda in Excel");
        pb.Controls.AddRange([bc, bx]);
        f.Controls.Add(ctx.Dgv); f.Controls.Add(pb); f.CancelButton = bc;
        ctx.Sorgente = t;
        f.Shown += (_, _) => ctx.AggiornaFiltri();
        f.ShowDialog(owner);
    }

    static void EsportaLegenda(DataTable? tabella, string cartella)
    {
        if (tabella is null || tabella.Rows.Count == 0) { Sicuro.Info("Nessuna riga da esportare."); return; }
        Directory.CreateDirectory(cartella);
        var ora = DateTime.Now;
        var perc = Path.Combine(cartella, "Diario - legenda tasti (" + ora.ToString("yyyy-MM-dd_HH-mm") + ").xlsx");
        var fr = new List<IReadOnlyList<Cella?>?>
        {
            new[] { Xlsx.C("SAFETIA - Diario del giorno - Legenda tasti", "Titolo") },
            new[] { Xlsx.C("Revisione: " + App.Versione + " " + App.DataRev, "Grigio") },
            new[] { Xlsx.C("Ultimo export: " + ora.ToString("yyyy-MM-ddTHH:mm"), "Grigio") },
            null,
            new[] { Xlsx.C("Gruppo", "Intestazione"), Xlsx.C("Icona", "Intestazione"), Xlsx.C("Tasto", "Intestazione"), Xlsx.C("Descrizione", "Intestazione") },
        };
        foreach (DataRow x in tabella.Rows)
        {
            var sim = Convert.ToString(x["Simbolo"]) ?? "";
            fr.Add(new[] { Xlsx.C(Convert.ToString(x["Gruppo"]), "Testo"), Xlsx.C(sim, sim.Length == 1 && "ABCDE".Contains(sim) ? "P" + sim : "Testo"), Xlsx.C(Convert.ToString(x["Tasto"]), "Testo"), Xlsx.C(Convert.ToString(x["Descrizione"]), "Testo") });
        }
        var imp = new List<IReadOnlyList<Cella?>?>
        {
            new[] { Xlsx.C("Impostazioni", "Titolo") }, null,
            new[] { Xlsx.C("Cartella di salvataggio", "Grassetto"), Xlsx.C(cartella) },
            new[] { Xlsx.C("Ultimo export:", "Grassetto"), Xlsx.C(ora.ToString("yyyy-MM-ddTHH:mm")) },
        };
        Xlsx.Scrivi(perc, [new Foglio("Legenda tasti", fr, [30, 8, 34, 90]), new Foglio("Impostazioni", imp, [26, 70])]);
        App.Log("Legenda esportata: " + perc);
        if (MessageBox.Show("Legenda esportata:\n" + perc + "\n\nAprire la cartella?", App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
            System.Diagnostics.Process.Start("explorer.exe", "/select,\"" + perc + "\"");
    }

    /// <summary>Show-Segnalazione: testo, immagini dagli appunti, allegati e trascinamento; la mail si apre come bozza.</summary>
    public static void Segnalazione(Motore m, string cartellaExport, IWin32Window owner, Action<ParametriOutlook, string> avvia)
    {
        var ora = DateTime.Now;
        var cart = Path.Combine(cartellaExport, "Segnalazioni", ora.ToString("yyyy-MM-dd_HH-mm-ss"));
        using var f = Nuova("Segnalazione per migliorare questo software", new Size(900, 680), 10, false);
        f.AllowDrop = true; f.KeyPreview = true;
        var allegati = new List<string>(); int nImg = 0;
        var l1 = new Label { Text = "Descrivi il problema o il miglioramento (cosa fai, cosa succede, cosa ti aspetti):" }; l1.SetBounds(14, 10, 860, 22);
        var tx = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical, AcceptsReturn = true }; tx.SetBounds(14, 34, 856, 200);
        var l2 = new Label { ForeColor = Grigio, Text = "Immagini e file: Ctrl+V per incollare dagli appunti (es. dopo Win+Maiusc+S), tasto \"Carica allegati\", oppure trascina qui i file o le immagini." };
        l2.SetBounds(14, 242, 860, 40);
        var lst = new ListBox(); lst.SetBounds(14, 284, 420, 250);
        var pic = new PictureBox { SizeMode = PictureBoxSizeMode.Zoom, BorderStyle = BorderStyle.FixedSingle }; pic.SetBounds(446, 284, 424, 250);
        var bInc = Pulsante(Ico(0x1F4CB) + "  Incolla dagli appunti"); bInc.Location = new Point(14, 542);
        var bCar = Pulsante(Ico(0x1F4CE) + "  Carica allegati"); bCar.Location = new Point(210, 542);
        var bTog = Pulsante(Ico(0x1F5D1) + "  Elimina allegato"); bTog.Location = new Point(380, 542);
        var chkLog = new CheckBox { Text = "Allega il file di log del programma (solo errori tecnici)", Checked = true }; chkLog.SetBounds(560, 546, 320, 24);
        var lDa = new Label { ForeColor = Grigio, Text = "Da: " + (m.Imp.CasellaMail != "" ? m.Imp.CasellaMail + " (casella di invio definita)" : "casella di invio da scegliere al primo invio") }; lDa.SetBounds(14, 620, 540, 22);
        var lA = new Label { Text = "A:" }; lA.SetBounds(14, 592, 24, 22);
        var tA = new TextBox { Text = m.Imp.DestSegnalazioni }; tA.SetBounds(40, 588, 300, 26);
        var bInv = Pulsante(Ico(0x2709) + "  Prepara la mail (bozza)", true); bInv.Location = new Point(560, 584);
        var bAn = Pulsante("Annulla"); bAn.Location = new Point(780, 584); bAn.DialogResult = DialogResult.Cancel;
        f.Controls.AddRange([l1, tx, l2, lst, pic, bInc, bCar, bTog, chkLog, lDa, lA, tA, bInv, bAn]); f.CancelButton = bAn;
        void AggiungiFile(string p)
        {
            if (!File.Exists(p)) return;
            allegati.Add(p); lst.Items.Add(Path.GetFileName(p)); lst.SelectedIndex = lst.Items.Count - 1;
        }
        void AggiungiImmagine(Image img)
        {
            Directory.CreateDirectory(cart);
            nImg++;
            var p = Path.Combine(cart, "immagine " + nImg + ".png");
            img.Save(p, System.Drawing.Imaging.ImageFormat.Png);
            allegati.Add(p); lst.Items.Add(Path.GetFileName(p)); lst.SelectedIndex = lst.Items.Count - 1;
        }
        bool Incolla()
        {
            if (Clipboard.ContainsImage() && Clipboard.GetImage() is { } im) { AggiungiImmagine(im); return true; }
            if (Clipboard.ContainsFileDropList()) { foreach (var x in Clipboard.GetFileDropList()) if (x is not null) AggiungiFile(x); return true; }
            return false;
        }
        lst.SelectedIndexChanged += (_, _) =>
        {
            pic.Image?.Dispose(); pic.Image = null;
            var i = lst.SelectedIndex;
            if (i >= 0 && Ps.Match(allegati[i], @"(?i)\.(png|jpe?g|bmp|gif)$"))
                try { pic.Image = Image.FromStream(new MemoryStream(File.ReadAllBytes(allegati[i]))); } catch { }
        };
        f.KeyDown += (_, e) => { if (e.Control && e.KeyCode == Keys.V && Incolla()) { e.SuppressKeyPress = true; e.Handled = true; } };
        void Trascina(Control c)
        {
            c.AllowDrop = true;
            c.DragEnter += (_, e) => { if (e.Data!.GetDataPresent(DataFormats.FileDrop) || e.Data.GetDataPresent(DataFormats.Bitmap)) e.Effect = DragDropEffects.Copy; };
            c.DragDrop += (_, e) =>
            {
                if (e.Data!.GetDataPresent(DataFormats.FileDrop)) { foreach (var x in (string[])e.Data.GetData(DataFormats.FileDrop)!) AggiungiFile(x); }
                else if (e.Data.GetData(DataFormats.Bitmap) is Image im) AggiungiImmagine(im);
            };
        }
        foreach (var c in new Control[] { f, tx, lst, pic }) Trascina(c);
        bInc.Click += (_, _) => { if (!Incolla()) Sicuro.Info("Negli appunti non ci sono immagini o file."); };
        bCar.Click += (_, _) =>
        {
            using var d = new OpenFileDialog { Multiselect = true, Title = "Allegati della segnalazione" };
            if (d.ShowDialog(f) == DialogResult.OK) foreach (var x in d.FileNames) AggiungiFile(x);
        };
        bTog.Click += (_, _) =>
        {
            var i = lst.SelectedIndex;
            if (i < 0) { Sicuro.Info("Selezionare l'allegato da eliminare."); return; }
            if (MessageBox.Show(f, "Sei sicuro di eliminare questa riga?", App.Nome, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) == DialogResult.Yes)
            { allegati.RemoveAt(i); lst.Items.RemoveAt(i); }
        };
        bInv.Click += (_, _) => Sicuro.Esegui(() =>
        {
            if (tx.Text.Trim() == "") { Sicuro.Info("Scrivere la descrizione della segnalazione.", MessageBoxIcon.Warning); return; }
            var chk = Esportazione.ControllaDestinatari(tA.Text);
            if (chk.Validi.Count == 0 || chk.Scartati.Count > 0) { Sicuro.Info("Indirizzo del destinatario non valido.", MessageBoxIcon.Warning); return; }
            var casella = SceltaCasella(m, false, f);
            if (casella == "") return;
            Directory.CreateDirectory(cart);
            File.WriteAllText(Path.Combine(cart, "segnalazione.txt"), tx.Text, new System.Text.UTF8Encoding(true));
            var all = new List<string>(allegati);
            if (chkLog.Checked && File.Exists(App.FileLog)) { var cp = Path.Combine(cart, Path.GetFileName(App.FileLog)); File.Copy(App.FileLog, cp, true); all.Add(cp); }
            m.Imp.DestSegnalazioni = tA.Text.Trim(); m.SalvaImpostazioni();
            var nome = m.NomeOperatore;
            var corpo = "<div style=\"font-family:Segoe UI,Arial,sans-serif;font-size:10pt\"><p><b>Segnalazione per migliorare Diario del giorno</b></p><p>" +
                System.Text.RegularExpressions.Regex.Replace(Esportazione.Html(tx.Text), "\r?\n", "<br>") + "</p>" +
                "<p style=\"color:#777777;font-size:8pt\">Operatore: " + Esportazione.Html(nome) + " - PC: " + Environment.MachineName + " - Revisione: " + App.Versione + " " + App.DataRev +
                " - Windows " + Environment.OSVersion.Version + " - Allegati: " + all.Count + "</p></div><br>";
            avvia(new ParametriOutlook(casella, string.Join("; ", chk.Validi), DateTime.Now.ToString("yyyy-MM-dd") + " Segnalazione per migliorare Diario del giorno - " + nome, corpo, all, ""), "Segnalazione");
            f.DialogResult = DialogResult.OK; f.Close();
        }, "Invia segnalazione");
        f.ShowDialog(owner);
        pic.Image?.Dispose();
    }
}
