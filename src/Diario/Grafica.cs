using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Globalization;
using Diario.Core;

namespace Diario;

/// <summary>Colori, caratteri, icone disegnate e pulsanti come nello script.</summary>
static class Grafica
{
    public const string NomeFont = "Segoe UI";
    public static readonly CultureInfo It = CultureInfo.GetCultureInfo("it-IT");
    public static readonly Color Arancio = Color.FromArgb(233, 78, 27);
    public static readonly Color Grigio = Color.FromArgb(74, 74, 73);
    public static readonly Color ArancioChiaro = Color.FromArgb(253, 226, 214);
    public static readonly Color Verdino = Color.FromArgb(218, 242, 218);
    public static readonly Color RossoChiaro = Color.FromArgb(250, 205, 205);
    public static readonly Color GrigioPausa = Color.FromArgb(236, 236, 236);
    public static readonly Color AzzurroTel = Color.FromArgb(226, 238, 251);
    public static readonly Color Bianco = Color.White;

    public static readonly Dictionary<string, Color> ColoriPriorita = new()
    {
        ["A"] = Color.FromArgb(192, 0, 0), ["B"] = Arancio, ["C"] = Color.FromArgb(242, 194, 0), ["D"] = Color.FromArgb(47, 117, 181), ["E"] = Color.FromArgb(128, 128, 128),
    };

    /// <summary>Zoom di Windows (il programma disegna alla risoluzione reale, come lo script con SetProcessDPIAware).</summary>
    public static readonly double ScalaDpi = CalcolaScala();
    static double CalcolaScala()
    {
        try { using var g = Graphics.FromHwnd(IntPtr.Zero); return Math.Max(1.0, g.DpiX / 96.0); } catch { return 1.0; }
    }
    public static int S(double px) => (int)Math.Round(px * ScalaDpi);

    public static Font F(float pt, FontStyle st = FontStyle.Regular) => new(NomeFont, pt, st);
    public static string Ico(int c) => char.ConvertFromUtf32(c);
    public static Bitmap IconaApp(int lato) => Diario.Icona.Disegna(S(lato), false);

    static readonly Dictionary<string, Bitmap> cache = [];

    /// <summary>Icona (emoji) disegnata come immagine: nei tasti di Windows le emoji scritte come testo non si vedono.</summary>
    public static Bitmap? Icona(string? icona, int lato = 22, Color? colore = null)
    {
        if (string.IsNullOrEmpty(icona)) return null;
        var c = colore ?? Grigio;
        lato = S(lato);
        var k = icona + "|" + lato + "|" + c.ToArgb();
        if (cache.TryGetValue(k, out var b)) return b;
        b = new Bitmap(lato, lato);
        using (var g = Graphics.FromImage(b))
        using (var font = new Font("Segoe UI Emoji", (float)(lato * 0.62), FontStyle.Regular, GraphicsUnit.Pixel))
        using (var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
        using (var br = new SolidBrush(c))
        {
            g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            g.DrawString(icona, font, br, new RectangleF(0, 0, lato, lato), sf);
        }
        return cache[k] = b;
    }

    /// <summary>Simboli disegnati: "play" (triangolo), "stop" (quadrato), "spegni" (cerchio con linea).</summary>
    public static Bitmap Forma(string forma, int lato = 22, Color? colore = null)
    {
        var c = colore ?? Color.White;
        lato = S(lato);
        var k = "F" + forma + "|" + lato + "|" + c.ToArgb();
        if (cache.TryGetValue(k, out var b)) return b;
        b = new Bitmap(lato, lato);
        using var g = Graphics.FromImage(b);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        using var br = new SolidBrush(c);
        float m = (float)(lato * 0.18);
        switch (forma)
        {
            case "play": g.FillPolygon(br, [new PointF(m + 1, m), new PointF(lato - m, lato / 2f), new PointF(m + 1, lato - m)]); break;
            case "stop": g.FillRectangle(br, m, m, lato - 2 * m, lato - 2 * m); break;
            case "spegni":
                using (var pen = new Pen(c, (float)Math.Max(2, lato * 0.11)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                {
                    g.DrawArc(pen, m, m + 1, lato - 2 * m, lato - 2 * m, -60, 300);
                    g.DrawLine(pen, lato / 2f, m - 1, lato / 2f, lato / 2f);
                }
                break;
        }
        return cache[k] = b;
    }

    /// <summary>Quadrato colorato con la lettera di priorità.</summary>
    public static Bitmap Lettera(string lettera, int lato = 22)
    {
        lato = S(lato);
        var k = "L" + lettera + "|" + lato;
        if (cache.TryGetValue(k, out var b)) return b;
        b = new Bitmap(lato, lato);
        using var g = Graphics.FromImage(b);
        g.SmoothingMode = SmoothingMode.AntiAlias; g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
        using var b1 = new SolidBrush(ColoriPriorita.GetValueOrDefault(lettera, Color.Silver));
        g.FillRectangle(b1, 0, 0, lato, lato);
        using var font = new Font(NomeFont, (float)(lato * 0.6), FontStyle.Bold, GraphicsUnit.Pixel);
        using var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
        using var b2 = new SolidBrush(lettera == "C" ? Color.Black : Color.White);
        g.DrawString(lettera, font, b2, new RectangleF(0, 0, lato, lato), sf);
        return cache[k] = b;
    }

    static Dictionary<string, Color>? coloriIcone;
    /// <summary>Icone colorate: colore del gruppo del tipo di attività, altrimenti arancione Safetia.</summary>
    public static Color ColoreIcona(string icona)
    {
        if (coloriIcone is null)
        {
            coloriIcone = [];
            var cg = new Dictionary<string, Color>
            {
                ["Tecnico e commesse"] = Color.FromArgb(0, 112, 192), ["Formazione"] = Color.FromArgb(0, 140, 60),
                ["Comunicazione"] = Color.FromArgb(112, 48, 160), ["Altro"] = Color.FromArgb(150, 110, 0),
            };
            foreach (var c in Catalogo.Categorie)
                if (!coloriIcone.ContainsKey(c.Icona) && cg.TryGetValue(c.Gruppo, out var col)) coloriIcone[c.Icona] = col;
            coloriIcone[Ico(0x1F5D1)] = Color.FromArgb(192, 0, 0);
            coloriIcone[Ico(0x2795)] = Color.FromArgb(0, 140, 60);
            coloriIcone[Ico(0x2714)] = Color.FromArgb(0, 140, 60);
            coloriIcone[Ico(0x1F4BE)] = Color.FromArgb(0, 112, 192);
            coloriIcone[Ico(0x1F4CA)] = Color.FromArgb(0, 140, 60);
            coloriIcone[Ico(0x23F9)] = Color.FromArgb(192, 0, 0);
            coloriIcone[Ico(0x25B6)] = Color.FromArgb(0, 140, 60);
        }
        return coloriIcone.TryGetValue(icona, out var r) ? r : Arancio;
    }

    /// <summary>Larghezza calcolata sul testo: il testo dei tasti non viene mai tagliato.</summary>
    public static void LarghezzaTasto(ButtonBase b, int immagine = 0)
    {
        var fm = b.FindForm();
        double sc = fm is { Created: true } ? 1.0 : ScalaDpi;
        double wt = TextRenderer.MeasureText(b.Text ?? "", b.Font).Width / sc;
        double ht = TextRenderer.MeasureText("Ag", b.Font).Height / sc;
        double k = sc == 1.0 ? ScalaDpi : 1.0;
        double w = wt + (immagine > 0 ? (immagine + 10) * k : 0) + 20 * k;
        double h = Math.Max(26 * k, ht + 10 * k);
        b.AutoSize = false;
        b.Size = new Size((int)Math.Max(48 * k, w), (int)h);
    }

    /// <summary>"&lt;emoji&gt;  Testo" → (emoji, testo); senza emoji → ("", testo).</summary>
    public static (string Icona, string Testo) DividiIcona(string t)
    {
        if (t is { Length: >= 3 })
        {
            var i = t.IndexOf("  ", StringComparison.Ordinal);
            if (i is >= 1 and <= 2 && t[0] >= 0x2190) return (t[..i], t[(i + 2)..]);
        }
        return ("", t);
    }

    public static Button Pulsante(string testo, bool arancio = false)
    {
        var (ico, txt) = DividiIcona(testo);
        var b = new Button
        {
            Text = txt, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, MinimumSize = new Size(0, 30), AutoEllipsis = false,
            FlatStyle = FlatStyle.Flat, Margin = new Padding(3), UseMnemonic = false,
        };
        if (arancio) { b.BackColor = Arancio; b.ForeColor = Color.White; b.FlatAppearance.BorderColor = Arancio; b.Font = F(10, FontStyle.Bold); }
        else { b.BackColor = Color.White; b.ForeColor = Grigio; b.FlatAppearance.BorderColor = Color.Silver; b.Font = F(10); }
        if (ico != "")
        {
            b.Image = Icona(ico, 22, arancio ? Color.White : ColoreIcona(ico));
            b.ImageAlign = ContentAlignment.MiddleLeft; b.TextImageRelation = TextImageRelation.ImageBeforeText; b.Padding = new Padding(4, 2, 6, 2);
        }
        LarghezzaTasto(b, ico != "" ? 22 : 0);
        return b;
    }

    /// <summary>Format-ValoreCella: come appare un valore nella tabella (per i filtri).</summary>
    public static string ValoreCella(object? v, string? fmt) => v switch
    {
        null or DBNull or Image => "",
        DateTime d => d.ToString(string.IsNullOrEmpty(fmt) ? "dd/MM/yyyy" : fmt, It),
        double x => x.ToString("#,##0.##", It),
        int i => i.ToString("#,##0", It),
        _ => v.ToString() ?? "",
    };
}
