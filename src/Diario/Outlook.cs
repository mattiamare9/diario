using System.Reflection;
using System.Runtime.InteropServices;
using Diario.Core;

namespace Diario;

sealed record ParametriOutlook(string Mittente, string Destinatari, string Oggetto, string Corpo, IReadOnlyList<string> Allegati, string Righe,
    bool Report = false, string Giorno = "", bool Calendario = false, IReadOnlyList<Appuntamento>? Appuntamenti = null, DateTime GiornoCalendario = default);

sealed class StatoOutlook
{
    volatile int perc; volatile string testo = "Preparazione...";
    public int Perc { get => perc; set => perc = value; }
    public string Testo { get => testo; set => testo = value; }
    public string? Mail { get; set; }
    public string? Errore { get; set; }
    public string? Dettaglio { get; set; }
}

/// <summary>
/// Outlook classico via COM (senza librerie di interop). Le mail si aprono SEMPRE come bozza: l'operatore controlla e preme Invia.
/// Il lavoro gira su un thread STA a parte, come il runspace dello script.
/// </summary>
static class Outlook
{
    static dynamic Apri(string errore)
    {
        var t = Type.GetTypeFromProgID("Outlook.Application") ?? throw new InvalidOperationException(errore);
        try { return Activator.CreateInstance(t)!; } catch { throw new InvalidOperationException(errore); }
    }

    static void Rilascia(List<object> com)
    {
        for (int i = com.Count - 1; i >= 0; i--) try { if (com[i] is not null && Marshal.IsComObject(com[i])) Marshal.ReleaseComObject(com[i]); } catch { }
        com.Clear(); GC.Collect(); GC.WaitForPendingFinalizers();
    }

    public static Task Esegui(Action<ParametriOutlook, StatoOutlook> lavoro, ParametriOutlook p, StatoOutlook st)
    {
        var tcs = new TaskCompletionSource();
        var th = new Thread(() =>
        {
            try { lavoro(p, st); }
            catch (Exception e) { st.Errore = e.Message; st.Dettaglio = e.GetType().Name + " " + e.TargetSite?.Name; }
            finally { tcs.SetResult(); }
        }) { IsBackground = true, Name = "Outlook" };
        th.SetApartmentState(ApartmentState.STA);
        th.Start();
        return tcs.Task;
    }

    /// <summary>Caselle configurate nell'Outlook classico di questo PC (solo lettura, sul thread della finestra).</summary>
    public static List<string> Caselle()
    {
        var l = new List<string>(); var com = new List<object>();
        try
        {
            dynamic ol = Apri("Outlook classico non risponde su questo PC: impossibile leggere le caselle di posta."); com.Add(ol);
            dynamic ses = ol.Session; com.Add(ses);
            dynamic acc = ses.Accounts; com.Add(acc);
            int n = acc.Count;
            for (int i = 1; i <= n; i++)
            {
                try { dynamic a = acc.Item(i); com.Add(a); string mm = a.SmtpAddress; if (!string.IsNullOrEmpty(mm) && !l.Contains(mm)) l.Add(mm); } catch { }
            }
        }
        finally { Rilascia(com); }
        return l;
    }

    static dynamic? Account(dynamic ses, string mittente, List<object> com)
    {
        dynamic accs = ses.Accounts; com.Add(accs);
        int n = accs.Count;
        object? trovato = null;
        for (int i = 1; i <= n; i++)
        {
            dynamic a = accs.Item(i); com.Add(a);
            string mm = a.SmtpAddress;
            if (string.Equals(mm, mittente, StringComparison.OrdinalIgnoreCase)) trovato = a;
        }
        return trovato;
    }

    /// <summary>Bozza della mail con firma, allegati e casella scelta.</summary>
    public static void Mail(ParametriOutlook p, StatoOutlook st)
    {
        var com = new List<object>();
        try
        {
            st.Testo = "Preparazione della mail in Outlook (può richiedere qualche secondo)..."; st.Perc = 30;
            dynamic ol = Apri("Outlook non risponde: serve Outlook classico installato sul PC (il nuovo Outlook e Outlook web non sono pilotabili)."); com.Add(ol);
            dynamic mail = ol.CreateItem(0); com.Add(mail);
            dynamic ses = ol.Session; com.Add(ses);
            object? acc = Account(ses, p.Mittente, com);
            if (acc is null) throw new InvalidOperationException("La casella " + p.Mittente + " non risulta in Outlook: sceglierne un'altra con il tasto Cambia casella.");
            object mo = mail;
            mo.GetType().InvokeMember("SendUsingAccount", BindingFlags.SetProperty, null, mo, [acc]);
            mail.To = p.Destinatari;
            mail.Subject = p.Oggetto;
            dynamic insp = mail.GetInspector; com.Add(insp); // carica la firma
            string firma = mail.HTMLBody;
            mail.HTMLBody = p.Corpo + firma;
            st.Perc = 60;
            foreach (var al in p.Allegati)
            {
                if (al == "") continue;
                dynamic atts = mail.Attachments; com.Add(atts);
                com.Add(atts.Add(al));
            }
            mail.Save();
            mail.Display();
            st.Mail = "Bozza aperta";
            st.Perc = 100; st.Testo = "Completato";
        }
        finally { Rilascia(com); }
    }

    /// <summary>Copia nel calendario della casella scelta (gli appuntamenti già copiati non si duplicano).</summary>
    public static void Calendario(ParametriOutlook p, StatoOutlook st)
    {
        var com = new List<object>();
        try
        {
            st.Testo = "Apertura del calendario di Outlook..."; st.Perc = 20;
            dynamic ol = Apri("Outlook non risponde: serve Outlook classico installato sul PC."); com.Add(ol);
            dynamic ses = ol.Session; com.Add(ses);
            object? calObj = null;
            try
            {
                object? acc = Account(ses, p.Mittente, com);
                if (acc is not null) { dynamic a = acc; dynamic sto = a.DeliveryStore; com.Add(sto); calObj = sto.GetDefaultFolder(9); com.Add(calObj!); }
            }
            catch { }
            if (calObj is null) { calObj = ses.GetDefaultFolder(9); com.Add(calObj!); }
            dynamic cal = calObj!;
            dynamic items = cal.Items; com.Add(items);
            string da = p.GiornoCalendario.ToString("g"), a2 = p.GiornoCalendario.AddDays(1).ToString("g");
            var esistenti = new HashSet<string>();
            try
            {
                dynamic f = items.Restrict("[Start] >= '" + da + "' AND [Start] < '" + a2 + "'"); com.Add(f);
                int n = f.Count;
                for (int i = 1; i <= n; i++) { dynamic it = f.Item(i); com.Add(it); string sub = it.Subject; DateTime s0 = it.Start; esistenti.Add(sub + "|" + s0.ToString("HH:mm")); }
            }
            catch { }
            int nuovi = 0, saltati = 0, k = 0;
            var ap = p.Appuntamenti ?? [];
            foreach (var x in ap)
            {
                k++; st.Perc = 20 + 75 * k / Math.Max(1, ap.Count);
                if (esistenti.Contains(x.Oggetto + "|" + x.Inizio.ToString("HH:mm"))) { saltati++; continue; }
                dynamic a = items.Add(1); com.Add(a);
                a.Subject = x.Oggetto; a.Start = x.Inizio; a.End = x.Fine;
                a.Body = x.Corpo; a.ReminderSet = false; a.Categories = "Diario del giorno"; a.BusyStatus = 2;
                a.Save(); nuovi++;
            }
            st.Mail = nuovi + " appuntamenti copiati" + (saltati > 0 ? ", " + saltati + " già presenti" : "");
            st.Perc = 100; st.Testo = "Completato";
        }
        finally { Rilascia(com); }
    }
}
