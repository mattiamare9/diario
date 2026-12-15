using System.Drawing.Drawing2D;

namespace Diario;

/// <summary>L'icona del Diario, disegnata come New-BitmapIcona dello script (grigia quando è in pausa).</summary>
public static class Icona
{
    public static readonly Color Arancio = Color.FromArgb(233, 78, 27);

    public static Bitmap Disegna(int lato, bool fermo)
    {
        var bmp = new Bitmap(lato, lato);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        int r = (int)(lato * 0.2), d = 2 * r;
        using (var path = new GraphicsPath())
        using (var fondo = new SolidBrush(fermo ? Color.FromArgb(140, 140, 140) : Arancio))
        {
            path.AddArc(0, 0, d, d, 180, 90);
            path.AddArc(lato - d - 1, 0, d, d, 270, 90);
            path.AddArc(lato - d - 1, lato - d - 1, d, d, 0, 90);
            path.AddArc(0, lato - d - 1, d, d, 90, 90);
            path.CloseFigure();
            g.FillPath(fondo, path);
        }
        using var pen = new Pen(Color.White, Math.Max(1.5f, lato * 0.075f)) { StartCap = LineCap.Round, EndCap = LineCap.Round };
        float x0 = lato * 0.16f, y0 = lato * 0.22f;
        for (int k = 0; k < 3; k++)
        {
            float y = y0 + k * lato * 0.18f;
            g.DrawLine(pen, x0, y, x0 + lato * 0.3f, y);
        }
        float m = lato * 0.42f, dc = lato * 0.44f, c = m + dc / 2, cy = lato * 0.4f + dc / 2;
        g.DrawEllipse(pen, m, lato * 0.4f, dc, dc);
        g.DrawLine(pen, c, cy, c, cy - dc * 0.3f);
        g.DrawLine(pen, c, cy, c + dc * 0.25f, cy);
        return bmp;
    }

    public static Icon DaBitmap(Bitmap b) => Icon.FromHandle(b.GetHicon());
}
