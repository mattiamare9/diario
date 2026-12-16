using System.Text.RegularExpressions;

namespace Diario.Core;

/// <summary>Condizione scritta nella casella filtro di una colonna (Get-CondizioneFiltro).</summary>
public sealed class Condizione
{
    public string Tipo { get; init; } = "";
    public string Originale { get; init; } = "";
    public List<string>? Valori { get; init; }
    public double? Min { get; init; }
    public double? Max { get; init; }
    public string? Op { get; init; }
    public double? Valore { get; init; }
    public string? Testo { get; init; }
}

public static class Filtro
{
    const string N = @"(-?[\d][\d\.,]*)";
    static readonly (string Re, string Op)[] Regole =
    [
        ($"^fino (?:a|al|ai) {N}$", "<="),
        ($"^al massimo {N}$", "<="),
        ($"^almeno {N}$", ">="),
        ($"^(?:sotto|meno)(?: (?:i|a|al|ai|di|del|dei))? {N}$", "<"),
        ($"^(?:sopra|pi[uù])(?: (?:i|a|al|ai|di|del|dei))? {N}$", ">"),
    ];

    /// <summary>Elenco (=a|b), intervallo (da 5 a 10, 3-8), operatore (fino a 4, &gt;= 4, 7) o testo libero.</summary>
    public static Condizione? Condizione(string? filtro)
    {
        if (filtro is null) return null;
        var f = filtro.Trim();
        if (f == "") return null;
        if (f.StartsWith('=') && f.Contains('|'))
            return new Condizione { Tipo = "lista", Valori = f[1..].Split('|').Select(v => v.Trim()).Where(v => v != "").ToList(), Originale = f };
        var l = Regex.Replace(f.ToLower(), @"\s+", " ");
        foreach (var re in new[] { $"^(?:da|tra) {N} (?:a|e) {N}$", $"^{N} ?- ?{N}$" })
        {
            var m = Ps.M(l, re);
            if (!m.Success) continue;
            double? a = Testo.NumeroIt(m.Groups[1].Value), b = Testo.NumeroIt(m.Groups[2].Value);
            if (a is not null && b is not null)
                return new Condizione { Tipo = "range", Min = Math.Min(a.Value, b.Value), Max = Math.Max(a.Value, b.Value), Originale = f };
        }
        foreach (var (re, op) in Regole)
        {
            var m = Ps.M(l, re);
            if (!m.Success) continue;
            var v = Testo.NumeroIt(m.Groups[1].Value);
            if (v is not null) return new Condizione { Tipo = "op", Op = op, Valore = v, Originale = f };
        }
        var mo = Ps.M(l, $"^(>=|<=|<>|>|<|=) ?{N}$");
        if (mo.Success && Testo.NumeroIt(mo.Groups[2].Value) is double vo)
            return new Condizione { Tipo = "op", Op = mo.Groups[1].Value, Valore = vo, Originale = f };
        var mn = Ps.M(l, $"^{N}$");
        if (mn.Success && Testo.NumeroIt(mn.Groups[1].Value) is double vn)
            return new Condizione { Tipo = "op", Op = "=", Valore = vn, Originale = f };
        return new Condizione { Tipo = "testo", Testo = f, Originale = f };
    }

    /// <summary>testo = valore della cella come appare; numero = valore numerico (solo colonne numeriche).</summary>
    public static bool Prova(string? testo, double? numero, Condizione? c)
    {
        if (c is null) return true;
        testo ??= "";
        static bool Contiene(string t, string s) => t.Contains(s, StringComparison.OrdinalIgnoreCase);
        switch (c.Tipo)
        {
            case "lista":
                return c.Valori!.Any(v => string.Equals(Ps.Eq(v, "(vuoto)") ? "" : v, testo, StringComparison.OrdinalIgnoreCase));
            case "testo":
                return Contiene(testo, c.Testo!);
            case "range":
                return numero is null ? Contiene(testo, c.Originale) : numero >= c.Min && numero <= c.Max;
            case "op":
                if (numero is null) return Contiene(testo, c.Originale.TrimStart('=', '<', '>', ' '));
                return c.Op switch
                {
                    "<" => numero < c.Valore,
                    "<=" => numero <= c.Valore,
                    ">" => numero > c.Valore,
                    ">=" => numero >= c.Valore,
                    "<>" => numero != c.Valore,
                    _ => numero == c.Valore,
                };
        }
        return true;
    }
}
