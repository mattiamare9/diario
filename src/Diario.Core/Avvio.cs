namespace Diario.Core;

/// <summary>Argomenti della riga di comando: "nascosto" = avvio di Windows.</summary>
public sealed record Avvio(bool Nascosto)
{
    public static Avvio Da(string[] args) =>
        new(args.Any(a => string.Equals(a, "nascosto", StringComparison.OrdinalIgnoreCase)));
}
