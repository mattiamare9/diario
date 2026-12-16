using System.ComponentModel;
using System.Data;
using System.Reflection;
using Diario.Core;
using static Diario.Grafica;

namespace Diario;

/// <summary>
/// New-GrigliaFiltrata: tabella con caselle filtro sotto l'intestazione, elenco valori come in Excel,
/// trascinamento con la manina al posto delle barre di scorrimento.
/// </summary>
sealed class Griglia
{
    public string Nome { get; }
    public DataGridView Dgv { get; } = new();
    public DataTable? Sorgente { get; set; }
    public DataTable? Filtrata { get; private set; }
    public Dictionary<string, TextBox> Filtri { get; } = new(StringComparer.OrdinalIgnoreCase);
    public string[] Numeriche { get; init; } = [];
    public Dictionary<string, string> Formati { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    public string[] Nascoste { get; init; } = [];
    public string[] ColonneLarghe { get; init; } = [];
    public string[] Modificabili { get; init; } = [];
    public TabPage? Tab { get; set; }
    public Dictionary<string, float>? Pesi { get; set; }
    public Dictionary<string, string>? Intestazioni { get; set; }
    public bool AzzeraOrdine { get; set; }
    public bool SenzaTrascina { get; set; }
    /// <summary>Ultimo tasto o clic nella tabella (l'aggiornamento automatico aspetta che l'operatore si fermi).</summary>
    public static DateTime UltimaInterazione { get; set; } = DateTime.MinValue;
    /// <summary>Vero se l'ultimo clic era un trascinamento (il clic non va considerato).</summary>
    public static bool TrascinoFatto { get; set; }
    public static Griglia? Trascinando => trascina?.G;

    readonly System.Windows.Forms.Timer timerFiltro = new() { Interval = 450 };
    record Trascina(Griglia G, int X, int Y, int Riga, int H) { public bool Attivo { get; set; } }
    static Trascina? trascina;

    public Griglia(string nome, IEnumerable<string>? modificabili = null)
    {
        Nome = nome;
        Modificabili = modificabili?.ToArray() ?? [];
        var d = Dgv;
        d.Dock = DockStyle.Fill;
        d.ReadOnly = Modificabili.Length == 0;
        d.EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;
        d.AllowUserToAddRows = false; d.AllowUserToDeleteRows = false; d.AllowUserToResizeRows = false;
        d.SelectionMode = DataGridViewSelectionMode.FullRowSelect; d.MultiSelect = true;
        d.RowHeadersVisible = false;
        d.BackgroundColor = Color.White; d.BorderStyle = BorderStyle.None;
        d.EnableHeadersVisualStyles = false;
        d.ColumnHeadersDefaultCellStyle.BackColor = Grigio;
        d.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
        d.ColumnHeadersDefaultCellStyle.Font = F(9, FontStyle.Bold);
        d.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.TopCenter;
        d.ColumnHeadersDefaultCellStyle.Padding = new Padding(0, 3, 0, 0);
        d.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
        // intestazione su due righe di testo più la casella del filtro
        d.ColumnHeadersHeight = S(60);
        d.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
        d.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(246, 246, 246);
        d.DefaultCellStyle.SelectionBackColor = Color.FromArgb(255, 200, 175);
        d.DefaultCellStyle.SelectionForeColor = Color.Black;
        d.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None; d.RowTemplate.Height = S(26);
        d.AutoGenerateColumns = true;
        typeof(DataGridView).GetProperty("DoubleBuffered", BindingFlags.NonPublic | BindingFlags.Instance)!.SetValue(d, true);
        d.Tag = this;

        d.DataBindingComplete += (_, _) => Sicuro.Esegui(Colonne, "Impaginazione tabella");
        d.ColumnWidthChanged += (_, _) => PosizioneFiltri();
        d.Scroll += (_, _) => PosizioneFiltri();
        d.Resize += (_, _) => PosizioneFiltri();
        d.KeyDown += (_, _) => UltimaInterazione = DateTime.Now;
        d.CellDoubleClick += (_, e) => { if (e.RowIndex >= 0 && e.ColumnIndex >= 0 && !d.Columns[e.ColumnIndex].ReadOnly) d.BeginEdit(true); };
        d.MouseDown += (_, e) =>
        {
            UltimaInterazione = DateTime.Now;
            if (e.Button != MouseButtons.Left) return;
            var hit = d.HitTest(e.X, e.Y);
            if (hit.Type != DataGridViewHitTestType.Cell || d.IsCurrentCellInEditMode || SenzaTrascina) return;
            trascina = new Trascina(this, e.X, e.Y, Math.Max(0, d.FirstDisplayedScrollingRowIndex), d.HorizontalScrollingOffset);
            d.Cursor = Cursors.Hand;
        };
        d.MouseMove += (_, e) =>
        {
            var t = trascina;
            if (t is null || t.G != this || e.Button != MouseButtons.Left) return;
            int dx = e.X - t.X, dy = e.Y - t.Y;
            if (!t.Attivo && (Math.Abs(dx) > 8 || Math.Abs(dy) > 8)) t.Attivo = true;
            if (!t.Attivo) return;
            try
            {
                if (d.RowCount > 0)
                {
                    var h = Math.Max(1, d.RowTemplate.Height);
                    d.FirstDisplayedScrollingRowIndex = Math.Clamp(t.Riga - dy / h, 0, d.RowCount - 1);
                }
                d.HorizontalScrollingOffset = Math.Max(0, t.H - dx);
            }
            catch { }
        };
        d.MouseUp += (_, _) => { if (trascina is { Attivo: true }) TrascinoFatto = true; trascina = null; d.Cursor = Cursors.Default; };
        timerFiltro.Tick += (_, _) => { timerFiltro.Stop(); Sicuro.Esegui(AggiornaFiltri, "Filtro"); };
    }

    void Colonne()
    {
        var tab = Dgv.DataSource as DataTable;
        foreach (DataGridViewColumn col in Dgv.Columns)
        {
            var n = col.Name;
            col.SortMode = DataGridViewColumnSortMode.Automatic;
            if (Ps.In(n, Nascoste)) { col.Visible = false; continue; }
            col.DefaultCellStyle.FormatProvider = It;
            if (Formati.TryGetValue(n, out var fmt)) col.DefaultCellStyle.Format = fmt;
            if (Ps.In(n, Numeriche))
            {
                col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                // 2 decimali solo se presenti, altrimenti nessuno
                var conDecimali = false;
                if (tab is not null && tab.Columns[n]!.DataType == typeof(double))
                    foreach (DataRow r in tab.Rows)
                        if (r[n] is double v && Math.Round(v, 2) != Math.Floor(v)) { conDecimali = true; break; }
                col.DefaultCellStyle.Format = conDecimali ? "#,##0.00" : "#,##0";
            }
            col.ReadOnly = !Ps.In(n, Modificabili);
            if (col is DataGridViewImageColumn ic) { ic.ImageLayout = DataGridViewImageCellLayout.Zoom; ic.DefaultCellStyle.NullValue = null; ic.SortMode = DataGridViewColumnSortMode.NotSortable; }
            if (Pesi is not null && Pesi.TryGetValue(n, out var peso))
            {
                col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill; col.FillWeight = peso; col.MinimumWidth = 28;
                col.DefaultCellStyle.WrapMode = DataGridViewTriState.False;
            }
            else if (Ps.In(n, ColonneLarghe))
            {
                col.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                col.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
                col.Width = n == "Rilevato dal PC" ? 300 : 360;
            }
            else { col.AutoSizeMode = DataGridViewAutoSizeColumnMode.DisplayedCells; col.MinimumWidth = 70; }
            if (n == "Scegli") { col.SortMode = DataGridViewColumnSortMode.NotSortable; col.HeaderText = "Scegli"; }
            if (Intestazioni is not null && Intestazioni.TryGetValue(n, out var h)) col.HeaderText = h;
            if (!Filtri.ContainsKey(n) && col is not DataGridViewImageColumn && n != "Icona" && n != "Scegli")
            {
                var tb = new TextBox { BorderStyle = BorderStyle.FixedSingle, Font = F(8.5f), Tag = n };
                new ToolTip().SetToolTip(tb, "Filtro: scrivere testo oppure 'sotto i 100', 'sopra 30', 'da 50 a 100', 'fino a 250000', 'almeno 3', '>=10'.\nDoppio clic o tasto destro: elenco valori come in Excel.");
                tb.TextChanged += (_, _) => { timerFiltro.Stop(); timerFiltro.Start(); };
                tb.DoubleClick += (_, _) => Sicuro.Esegui(() => ElencoValori(tb), "Elenco valori filtro");
                tb.MouseUp += (_, e) => { if (e.Button == MouseButtons.Right) Sicuro.Esegui(() => ElencoValori(tb), "Elenco valori filtro"); };
                Dgv.Controls.Add(tb);
                Filtri[n] = tb;
            }
        }
        PosizioneFiltri();
    }

    public void PosizioneFiltri()
    {
        foreach (var (n, tb) in Filtri)
        {
            var col = Dgv.Columns.Contains(n) ? Dgv.Columns[n] : null;
            if (col is null || !col.Visible) { tb.Visible = false; continue; }
            var rect = Dgv.GetColumnDisplayRectangle(col.Index, false);
            if (rect.Width <= 6) { tb.Visible = false; continue; }
            var hf = S(21);
            tb.SetBounds(rect.X + 2, Dgv.ColumnHeadersHeight - hf - 3, rect.Width - 4, hf);
            tb.Visible = true;
            tb.BringToFront();
        }
    }

    /// <summary>Update-Filtri: applica i filtri alla sorgente mantenendo ordinamento e scorrimento.</summary>
    public void AggiornaFiltri()
    {
        if (Sorgente is null) return;
        var cond = new List<(string Col, Condizione C, bool Num, string? Fmt)>();
        foreach (var (n, tb) in Filtri)
            if (Filtro.Condizione(tb.Text) is { } c) cond.Add((n, c, Ps.In(n, Numeriche), Formati.GetValueOrDefault(n)));
        DataTable dst;
        if (cond.Count == 0) dst = Sorgente;
        else
        {
            dst = Sorgente.Clone();
            foreach (DataRow r in Sorgente.Rows)
            {
                var ok = true;
                foreach (var f in cond)
                {
                    var v = r[f.Col];
                    double? num = f.Num && v is not DBNull ? Convert.ToDouble(v) : null;
                    if (!Filtro.Prova(ValoreCella(v, f.Fmt), num, f.C)) { ok = false; break; }
                }
                if (ok) dst.ImportRow(r);
            }
        }
        var prima = Dgv.FirstDisplayedScrollingRowIndex;
        string? ordCol = null; var ordDir = SortOrder.None;
        if (Dgv.SortedColumn is not null && !AzzeraOrdine) { ordCol = Dgv.SortedColumn.Name; ordDir = Dgv.SortOrder; }
        Filtrata = dst;
        Dgv.SuspendLayout();
        Dgv.DataSource = dst;
        Dgv.ResumeLayout();
        if (ordCol is not null && Dgv.Columns.Contains(ordCol))
            Dgv.Sort(Dgv.Columns[ordCol]!, ordDir == SortOrder.Descending ? ListSortDirection.Descending : ListSortDirection.Ascending);
        if (prima >= 0 && prima < Dgv.RowCount) try { Dgv.FirstDisplayedScrollingRowIndex = prima; } catch { }
        AzzeraOrdine = false;
        if (Tab is not null) Tab.Text = Nome + " (" + dst.Rows.Count.ToString("#,##0", It) + ")";
    }

    /// <summary>Elenco valori come il filtro di Excel: clic fuori dalla finestra = conferma.</summary>
    void ElencoValori(TextBox tb)
    {
        if (Sorgente is null) return;
        var col = (string)tb.Tag!;
        var valori = new SortedSet<string>(StringComparer.Ordinal);
        foreach (DataRow r in Sorgente.Rows) valori.Add(ValoreCella(r[col], Formati.GetValueOrDefault(col)));
        var selez = new HashSet<string>();
        var tutti = true;
        if (tb.Text.StartsWith('=')) { tutti = false; foreach (var v in tb.Text[1..].Split('|')) selez.Add(v.Trim().ToLower()); }
        var f = new Form
        {
            AutoScaleDimensions = new SizeF(96, 96), AutoScaleMode = AutoScaleMode.Dpi, FormBorderStyle = FormBorderStyle.FixedToolWindow,
            Text = "Filtro: " + col, StartPosition = FormStartPosition.Manual, ShowInTaskbar = false, Size = new Size(280, 340),
            Location = tb.PointToScreen(new Point(0, tb.Height)),
        };
        var clb = new CheckedListBox { Dock = DockStyle.Fill, CheckOnClick = true, IntegralHeight = false };
        clb.Items.Add("(Seleziona tutto)", tutti);
        foreach (var v in valori)
        {
            var vis = v == "" ? "(vuoto)" : v;
            clb.Items.Add(vis, tutti || selez.Contains(vis.ToLower()));
        }
        var blocco = false;
        clb.ItemCheck += (_, e) =>
        {
            if (blocco || e.Index != 0) return;
            blocco = true;
            for (int i = 1; i < clb.Items.Count; i++) clb.SetItemChecked(i, e.NewValue == CheckState.Checked);
            blocco = false;
        };
        var lbl = new Label { Dock = DockStyle.Bottom, Height = 20, Text = "Clic fuori dalla finestra = conferma", ForeColor = Grigio };
        f.Controls.Add(clb); f.Controls.Add(lbl);
        var chiuso = false;
        f.Deactivate += (_, _) =>
        {
            if (chiuso) return;
            chiuso = true;
            var scelti = new List<string>();
            for (int i = 1; i < clb.Items.Count; i++) if (clb.GetItemChecked(i)) scelti.Add((string)clb.Items[i]);
            var tot = clb.Items.Count - 1;
            tb.Text = scelti.Count == 0 || scelti.Count == tot ? "" : scelti.Count == 1 ? "=" + scelti[0] + "|" : "=" + string.Join("|", scelti);
            f.Close();
        };
        f.Show(Dgv.FindForm());
    }
}

/// <summary>Invoke-Sicuro: un errore si registra e si mostra, il programma resta aperto.</summary>
static class Sicuro
{
    public static void Info(string t, MessageBoxIcon icona = MessageBoxIcon.Information) => MessageBox.Show(t, App.Nome, MessageBoxButtons.OK, icona);

    public static void Esegui(Action a, string dove)
    {
        try { a(); }
        catch (Exception e)
        {
            App.Log("ERRORE " + dove + ": " + e);
            MessageBox.Show("Operazione: " + dove + "\n\n" + e.Message + "\n\nDettaglio nel file di log:\n" + App.FileLog,
                App.Nome, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
