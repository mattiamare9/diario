#nullable disable
namespace Safetia;

public static partial class ArgoLogin
{
    // --- Avvio: true se il programma può partire ---

    /// <summary>Da chiamare in Main prima di aprire la finestra. Mostra i messaggi e, se serve, apre il login nel browser.</summary>
    public static bool Ensure(string app)
    {
        while (true)
        {
            var (verdict, detail) = Check(app, interactive: false);
            if (verdict == Outcome.Login)
            {
                var r = MessageBox.Show("Per usare " + app + " accedi con il tuo account aziendale (passkey).\n\nSi aprirà il browser.",
                    app + " – accesso", MessageBoxButtons.OKCancel, MessageBoxIcon.Information);
                if (r != DialogResult.OK) return false;
                (verdict, detail) = Check(app, interactive: true);
            }
            if (verdict == Outcome.Ok) return true;
            var text = verdict switch
            {
                Outcome.Denied => "Il tuo permesso per " + app + " è stato tolto. Se pensi sia un errore, chiedi a chi gestisce gli accessi.",
                Outcome.Offline => "Collegati a internet: " + app + " deve verificare il tuo accesso (almeno una volta ogni " + MaxOffline.Days + " giorni).",
                _ => "Accesso non completato." + (detail is null ? "" : "\n\n" + detail),
            };
            if (MessageBox.Show(text, app + " – accesso", MessageBoxButtons.RetryCancel, MessageBoxIcon.Warning) != DialogResult.Retry) return false;
        }
    }
}
