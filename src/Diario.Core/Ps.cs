using System.Text.RegularExpressions;

namespace Diario.Core;

/// <summary>
/// Gli operatori di PowerShell usati dallo script, con la stessa semantica:
/// -match, -replace e -split non distinguono maiuscole e minuscole, -eq sulle stringhe nemmeno.
/// </summary>
public static class Ps
{
    const RegexOptions I = RegexOptions.IgnoreCase;
    public static readonly StringComparer Ci = StringComparer.OrdinalIgnoreCase;

    public static bool Match(string? s, string re) => Regex.IsMatch(s ?? "", re, I);
    public static Match M(string? s, string re) => Regex.Match(s ?? "", re, I);
    public static string Replace(string? s, string re, string con) => Regex.Replace(s ?? "", re, con, I);
    public static string[] Split(string? s, string re) => Regex.Split(s ?? "", re, I);
    public static bool Eq(string? a, string? b) => string.Equals(a ?? "", b ?? "", StringComparison.OrdinalIgnoreCase);
    public static bool In(string? s, params string[] l) => l.Any(x => Eq(s, x));
    /// <summary>Verità di PowerShell per le stringhe: vuota o null = falso.</summary>
    public static bool Si(string? s) => !string.IsNullOrEmpty(s);
}
