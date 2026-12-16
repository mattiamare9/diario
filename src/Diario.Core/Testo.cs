using System.Globalization;
using System.Text.RegularExpressions;

namespace Diario.Core;

/// <summary>Conversioni di testo, numeri, orari e priorità (Convert-NumeroIt, Format-Durata3, ConvertTo-Minuti...).</summary>
public static class Testo
{
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

    public static double? NumeroIt(string? s)
    {
        if (s is null) return null;
        var t = Regex.Replace(s.Trim(), @"\s", "");
        if (Regex.IsMatch(t, @"^-?\d{1,3}(\.\d{3})+(,\d+)?$")) t = t.Replace(".", "");
        t = t.Replace(',', '.');
        return double.TryParse(t, NumberStyles.Float, Inv, out var n) ? n : null;
    }

    /// <summary>Secondi in HH:MM:SS.</summary>
    public static string Durata3(double secondi)
    {
        if (secondi < 0) secondi = 0;
        var s = (int)Math.Round(secondi);
        return $"{s / 3600:00}:{s % 3600 / 60:00}:{s % 60:00}";
    }

    /// <summary>"9", "9:5", "09:05:30", "9.05" in un orario, oppure null.</summary>
    public static TimeSpan? OraTesto(string? t)
    {
        if (t is null) return null;
        var m = Regex.Match(t.Trim().Replace('.', ':'), @"^(\d{1,2})(?::(\d{1,2}))?(?::(\d{1,2}))?$");
        if (!m.Success) return null;
        int h = int.Parse(m.Groups[1].Value), mi = Ps.Si(m.Groups[2].Value) ? int.Parse(m.Groups[2].Value) : 0,
            se = Ps.Si(m.Groups[3].Value) ? int.Parse(m.Groups[3].Value) : 0;
        if (h > 23 || mi > 59 || se > 59) return null;
        return new TimeSpan(h, mi, se);
    }

    /// <summary>"1:30", "90", "1,5h", "45'" in minuti; vuoto = 0; null se non valido.</summary>
    public static int? Minuti(string? t)
    {
        var x = (t ?? "").Trim().ToLower().Replace("'", "").Replace("’", "").Replace(" ", "");
        if (x == "") return 0;
        var m = Regex.Match(x, @"^(\d{1,2}):(\d{1,2})$");
        if (m.Success) return int.Parse(m.Groups[1].Value) * 60 + int.Parse(m.Groups[2].Value);
        m = Regex.Match(x, @"^(\d+(?:[.,]\d+)?)h$");
        if (m.Success) return (int)Math.Round(double.Parse(m.Groups[1].Value.Replace(',', '.'), Inv) * 60);
        if (Regex.IsMatch(x, @"^\d+$") && int.TryParse(x, out var n)) return n;
        return null;
    }

    /// <summary>Priorità scritta dall'operatore: "A".."E", "" (nessuna) oppure null (non valida).</summary>
    public static string? Priorita(string? t)
    {
        var x = (t ?? "").Trim().ToUpper();
        if (x is "" or "-") return "";
        if (x.Length == 1 && "ABCDE".Contains(x)) return x;
        return null;
    }

    /// <summary>A=1 … E=5, nessuna = 9 (per ordinare).</summary>
    public static int Rango(string? p)
    {
        var t = (p ?? "").Trim().ToUpper();
        var i = "ABCDE".IndexOf(t, StringComparison.Ordinal);
        return Ps.Si(p) && t.Length == 1 && i >= 0 ? i + 1 : 9;
    }

    public static string OreMinuti(double sec)
    {
        var m = (int)Math.Floor(sec / 60);
        return $"{m / 60:00}:{m % 60:00}";
    }

    public static string FormatMinuti(int m) => m <= 0 ? "" : $"{m / 60:00}:{m % 60:00}";

    /// <summary>"09:15:42" in ("09:15", ":42"): ore e minuti in grassetto, secondi normali.</summary>
    public static (string, string) OraGrassetto(string t)
    {
        var m = Regex.Match(t, @"^(\d{1,3}:\d{2})(:\d{2})$");
        return m.Success ? (m.Groups[1].Value, m.Groups[2].Value) : (t, "");
    }

    /// <summary>Nome cliente semplificato per il confronto: minuscolo, senza punteggiatura e forma societaria.</summary>
    public static string NomeConfronto(string? t)
    {
        var x = Ps.Replace((t ?? "").ToLower(), @"[^\p{L}\p{N} ]", " ");
        x = Ps.Replace(x, @"\b(s ?r ?l ?s?|s ?p ?a|s ?n ?c|s ?a ?s|s ?s|soc|societ[aà]|agricola|cooperativa|coop|onlus|di|e)\b", " ");
        return Regex.Replace(x, @"\s+", " ").Trim();
    }

    public static bool StessoCliente(string? a, string? b)
    {
        string x = NomeConfronto(a), y = NomeConfronto(b);
        if (x.Length < 3 || y.Length < 3) return false;
        if (x == y) return true;
        if (x.Length >= 4 && y.Contains(x, StringComparison.Ordinal)) return true;
        return y.Length >= 4 && x.Contains(y, StringComparison.Ordinal);
    }

    /// <summary>Ultima parte di un percorso Windows, anche fuori da Windows.</summary>
    public static string NomeFile(string? p)
    {
        if (!Ps.Si(p)) return "";
        var parti = p!.TrimEnd('\\').Split('\\');
        return parti[^1];
    }

    public static string SenzaEstensione(string n)
    {
        var s = Ps.Replace(n, @"\.[A-Za-z0-9]{1,5}$", "");
        return s == "" ? n : s;
    }

    /// <summary>Get-NomeChiChiama: dal titolo della finestra di un programma che mostra chi chiama, solo il nome.</summary>
    public static string NomeChiamante(string? titolo)
    {
        var t = Regex.Replace(titolo ?? "", "(?i)chi ?chiama", "");
        t = Regex.Replace(t, @"(?i)(chiamata|in arrivo|da|ricevuta|telefonata|numero)\s*[:\-]?", " ");
        t = Regex.Replace(t, @"[\+\d\s\-\(\)\./]{6,}", " ");
        return Regex.Replace(t, @"\s+", " ").Trim(' ', '-', ':', '|');
    }
}
