using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using Diario.Core;
using Windows.Graphics.Imaging;
using Windows.Media.Ocr;

namespace Diario;

/// <summary>
/// Nome del cliente letto dallo schermo con l'OCR incluso in Windows 10/11.
/// L'immagine resta in memoria e non viene salvata; si conserva solo il nome trovato.
/// </summary>
sealed class LetturaSchermo
{
    readonly OcrEngine? motore;
    readonly SemaphoreSlim uno = new(1, 1);

    public LetturaSchermo()
    {
        try { motore = OcrEngine.TryCreateFromUserProfileLanguages(); } catch (Exception e) { App.Log("Lettura dallo schermo non disponibile: " + e.Message); }
        if (motore is null) App.Log("Lettura dallo schermo non disponibile: lingua OCR non disponibile in Windows");
    }

    /// <summary>Fotografa la parte alta dello schermo della finestra; il risultato torna sul thread dell'interfaccia.</summary>
    public async void Chiedi(string chiave, long hwnd, Action<string, string> trovato)
    {
        if (motore is null) return;
        try
        {
            var png = Fotografa(hwnd);
            var testo = await Task.Run(async () =>
            {
                await uno.WaitAsync();
                try
                {
                    using var ms = new MemoryStream(png);
                    var dec = await BitmapDecoder.CreateAsync(ms.AsRandomAccessStream());
                    using var bmp = await dec.GetSoftwareBitmapAsync();
                    var r = await motore.RecognizeAsync(bmp);
                    return string.Join("\n", r.Lines.Select(l => l.Text));
                }
                finally { uno.Release(); }
            });
            var cli = Interprete.RagioneSocialeDaTesto(testo);
            if (cli != "") trovato(chiave, cli);
        }
        catch (Exception e) { App.Log("OCR: " + e.Message); }
    }

    static byte[] Fotografa(long hwnd)
    {
        var scr = Screen.FromHandle(new IntPtr(hwnd)).Bounds;
        var h = (int)Math.Max(240, scr.Height * 0.45);
        Bitmap bmp = new(scr.Width, h);
        using (var g = Graphics.FromImage(bmp)) g.CopyFromScreen(scr.X, scr.Y, 0, 0, new Size(scr.Width, h));
        if (bmp.Width > 1400)
        {
            var r = 1400.0 / bmp.Width;
            var piccola = new Bitmap(1400, (int)(bmp.Height * r));
            using (var gp = Graphics.FromImage(piccola)) { gp.InterpolationMode = InterpolationMode.HighQualityBilinear; gp.DrawImage(bmp, 0, 0, piccola.Width, piccola.Height); }
            bmp.Dispose(); bmp = piccola;
        }
        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        bmp.Dispose();
        return ms.ToArray();
    }
}
