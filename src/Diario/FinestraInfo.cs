namespace Diario;

/// <summary>Segnaposto del report finché non arriva la fase 4.</summary>
public sealed class FinestraInfo : Form
{
    public FinestraInfo()
    {
        Text = "SAFETIA " + App.Nome;
        Icon = Icona.DaBitmap(Icona.Disegna(32, false));
        Font = new Font("Segoe UI", 10f);
        AutoScaleMode = AutoScaleMode.Dpi;
        StartPosition = FormStartPosition.CenterScreen;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Padding = new Padding(24);

        var testo = new Label
        {
            AutoSize = true,
            Text = $"SAFETIA {App.Nome}\nVersione {App.Versione}\n\nCartella dati:\n{App.DataDir}\n\n" +
                   "Fase 1: il Diario vero arriva con le prossime versioni.",
        };
        Controls.Add(testo);
    }
}
