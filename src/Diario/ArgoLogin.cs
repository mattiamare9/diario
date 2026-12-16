#nullable disable
using System.Diagnostics;
using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Safetia;

/// <summary>
/// Accesso ai programmi interni con il login Argo (passkey nel browser), regole del titolare:
/// - ogni giorno il programma chiede ad Argo se la persona può ancora usarlo;
/// - due "no" di fila (accesso tolto o ruolo cambiato) → programma bloccato;
/// - offline si lavora, ma al massimo MaxOffline giorni dall'ultimo controllo riuscito;
/// - mai controllato su questo PC → serve un primo collegamento.
/// Il permesso è il gruppo Keycloak "app-&lt;nome&gt;" che Argo assegna in base al ruolo.
/// Non è una protezione contro chi modifica il programma: ferma chi ha perso il permesso.
/// Si copia uguale negli altri .exe insieme ad ArgoLogin.Windows.cs (le finestre).
/// </summary>
public static partial class ArgoLogin
{
    public static string Issuer = "https://login.safetia.it/realms/argo";
    const string ClientId = "argo-desktop";
    public static readonly TimeSpan CheckEvery = TimeSpan.FromHours(24);
    public static readonly TimeSpan MaxOffline = TimeSpan.FromDays(7);
    public const int DenialsToLock = 2;

    /// <summary>Ok = nel gruppo; Denied = account vivo ma senza il gruppo; Login = serve accedere; Offline = Argo non raggiungibile.</summary>
    public enum Outcome { Ok, Denied, Login, Offline }

    public sealed record State(DateTimeOffset? LastOk, int Denials, string RefreshToken);

    // --- Regole (uguali a pev-app/src/accessGuard.ts) ---

    public static (State State, Outcome Verdict) Decide(State s, Outcome outcome, DateTimeOffset now)
    {
        if (outcome == Outcome.Ok) return (s with { LastOk = now, Denials = 0 }, Outcome.Ok);
        if (outcome == Outcome.Denied)
        {
            var next = s with { Denials = s.Denials + 1 };
            return (next, next.Denials >= DenialsToLock ? Outcome.Denied : Stale(next, now) ? Outcome.Offline : Outcome.Ok);
        }
        if (s.Denials >= DenialsToLock) return (s, Outcome.Denied);
        if (outcome == Outcome.Login) return (s, Outcome.Login);
        return (s, Stale(s, now) ? Outcome.Offline : Outcome.Ok);
    }

    public static bool Due(State s, DateTimeOffset now) => s.LastOk is null || s.Denials > 0 || now - s.LastOk >= CheckEvery;
    static bool Stale(State s, DateTimeOffset now) => s.LastOk is null || now - s.LastOk > MaxOffline;

    /// <summary>Un giro di controllo: legge lo stato salvato, chiede ad Argo se è il momento, salva e decide.</summary>
    public static (Outcome Verdict, string Detail) Check(string app, bool interactive)
    {
        var path = StatePath(app);
        var s = Load(path);
        var now = DateTimeOffset.UtcNow;
        Outcome outcome;
        string detail = null;
        if (!interactive && !Due(s, now)) outcome = Outcome.Offline; // niente da chiedere: vale lo stato salvato
        else
        {
            try
            {
                var tokens = interactive ? LoginInBrowser(TimeSpan.FromMinutes(5))
                    : s.RefreshToken is null ? null : Refresh(s.RefreshToken);
                if (tokens is null) outcome = Outcome.Login;
                else
                {
                    s = s with { RefreshToken = (string)tokens["refresh_token"] ?? s.RefreshToken };
                    outcome = Groups((string)tokens["id_token"] ?? (string)tokens["access_token"]).Contains("app-" + app.ToLowerInvariant())
                        ? Outcome.Ok : Outcome.Denied;
                }
            }
            catch (LoginRefused e) { outcome = Outcome.Login; detail = e.Message; s = s with { RefreshToken = null }; }
            catch (Exception e) when (e is HttpRequestException or TaskCanceledException or SocketException or IOException)
            {
                outcome = Outcome.Offline;
                detail = e.Message;
            }
        }
        var (next, verdict) = Decide(s, outcome, now);
        Save(path, next);
        return (verdict, detail);
    }

    /// <summary>
    /// Token per il ponte delle chiavi: https://accessi.safetia.it/api/relay/&lt;app&gt;/claude/... con
    /// "Authorization: Bearer " + AccessToken("App"). Da usare dopo Ensure. Valido 5 minuti.
    /// </summary>
    // shortcut: un rinnovo a ogni chiamata; se un programma ne fa molte, tenerlo 4 minuti in memoria.
    public static string AccessToken(string app)
    {
        var path = StatePath(app);
        var s = Load(path);
        if (s.RefreshToken is null) throw new InvalidOperationException("Accesso Argo mancante: chiamare prima Ensure");
        var tokens = Refresh(s.RefreshToken);
        Save(path, s with { RefreshToken = (string)tokens["refresh_token"] ?? s.RefreshToken });
        return (string)tokens["access_token"];
    }

    // --- OAuth: codice con PKCE, ritorno su 127.0.0.1 a porta libera (RFC 8252) ---

    sealed class LoginRefused(string message) : Exception(message);

    static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(20) };

    static JsonObject Refresh(string refreshToken) => Token(new()
    {
        ["grant_type"] = "refresh_token",
        ["refresh_token"] = refreshToken,
        ["client_id"] = ClientId,
    });

    static JsonObject LoginInBrowser(TimeSpan timeout)
    {
        var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        using var cts = new CancellationTokenSource(timeout);
        try
        {
            var redirect = $"http://127.0.0.1:{((IPEndPoint)listener.LocalEndpoint).Port}/";
            var verifier = Base64Url(RandomNumberGenerator.GetBytes(32));
            var challenge = Base64Url(SHA256.HashData(Encoding.ASCII.GetBytes(verifier)));
            var state = Base64Url(RandomNumberGenerator.GetBytes(16));
            var url = $"{Issuer}/protocol/openid-connect/auth?client_id={ClientId}&response_type=code"
                + $"&scope={Uri.EscapeDataString("openid offline_access")}&redirect_uri={Uri.EscapeDataString(redirect)}"
                + $"&code_challenge={challenge}&code_challenge_method=S256&state={state}";
            OpenBrowser(url);

            while (true)
            {
                using var client = listener.AcceptTcpClientAsync(cts.Token).AsTask().GetAwaiter().GetResult();
                using var stream = client.GetStream();
                var line = new StreamReader(stream, Encoding.ASCII).ReadLine() ?? ""; // "GET /?code=…&state=… HTTP/1.1"
                var query = ParseQuery(line.Split(' ').ElementAtOrDefault(1) ?? "");
                if (!query.ContainsKey("code") && !query.ContainsKey("error")) { Reply(stream, 404, ""); continue; } // es. favicon
                var ok = query.GetValueOrDefault("state") == state && query.ContainsKey("code");
                Reply(stream, 200, ok ? "Accesso fatto: puoi chiudere questa scheda e tornare al programma."
                                      : "Accesso non completato: torna al programma e riprova.");
                if (!ok) throw new LoginRefused(query.GetValueOrDefault("error_description") ?? query.GetValueOrDefault("error") ?? "Risposta non valida");
                return Token(new()
                {
                    ["grant_type"] = "authorization_code",
                    ["code"] = query["code"],
                    ["redirect_uri"] = redirect,
                    ["code_verifier"] = verifier,
                    ["client_id"] = ClientId,
                });
            }
        }
        catch (OperationCanceledException) when (cts.IsCancellationRequested) { throw new LoginRefused("Tempo scaduto: il login nel browser non è stato completato."); }
        finally { listener.Stop(); }
    }

    /// <summary>Il browser predefinito; sostituibile nei test.</summary>
    public static Action<string> OpenBrowser = url => Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });

    static JsonObject Token(Dictionary<string, string> form)
    {
        using var r = Http.PostAsync($"{Issuer}/protocol/openid-connect/token", new FormUrlEncodedContent(form)).GetAwaiter().GetResult();
        var body = r.Content.ReadAsStringAsync().GetAwaiter().GetResult();
        if (r.IsSuccessStatusCode) return JsonNode.Parse(body).AsObject();
        // 400 invalid_grant: sessione scaduta o revocata, account disattivato → si rifà il login.
        if ((int)r.StatusCode is 400 or 401) throw new LoginRefused("Sessione scaduta, accedi di nuovo.");
        throw new HttpRequestException($"Argo ha risposto {(int)r.StatusCode}");
    }

    // Il token arriva direttamente da Keycloak su HTTPS: basta leggerne il contenuto.
    static HashSet<string> Groups(string jwt)
    {
        var payload = jwt.Split('.')[1].Replace('-', '+').Replace('_', '/');
        payload += new string('=', (4 - payload.Length % 4) % 4);
        var groups = JsonNode.Parse(Convert.FromBase64String(payload))?["groups"]?.AsArray();
        return groups is null ? [] : groups.Select(g => (string)g).ToHashSet();
    }

    static void Reply(Stream stream, int status, string text)
    {
        var html = $"<!doctype html><meta charset=utf-8><title>Argo</title><body style=\"font:16px system-ui;margin:3rem\">{WebUtility.HtmlEncode(text)}";
        var bytes = Encoding.UTF8.GetBytes(html);
        var head = Encoding.ASCII.GetBytes($"HTTP/1.1 {status} {(status == 200 ? "OK" : "Not Found")}\r\nContent-Type: text/html; charset=utf-8\r\nContent-Length: {bytes.Length}\r\nConnection: close\r\n\r\n");
        stream.Write(head);
        stream.Write(bytes);
    }

    static Dictionary<string, string> ParseQuery(string target)
    {
        var i = target.IndexOf('?');
        return i < 0 ? [] : target[(i + 1)..].Split('&', StringSplitOptions.RemoveEmptyEntries)
            .Select(p => p.Split('=', 2))
            .GroupBy(p => Uri.UnescapeDataString(p[0]))
            .ToDictionary(g => g.Key, g => Uri.UnescapeDataString(g.First().ElementAtOrDefault(1) ?? "").Replace('+', ' '));
    }

    static string Base64Url(byte[] b) => Convert.ToBase64String(b).TrimEnd('=').Replace('+', '-').Replace('/', '_');

    // --- Stato su disco: %LOCALAPPDATA%\Safetia\Argo\<app>.json, il token cifrato per l'utente Windows ---

    static string StatePath(string app) => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Safetia", "Argo", app.ToLowerInvariant() + ".json");

    sealed record Saved(DateTimeOffset? LastOk, int Denials, string Token);

    static State Load(string path)
    {
        try
        {
            var s = JsonSerializer.Deserialize<Saved>(File.ReadAllText(path));
            return new State(s.LastOk, s.Denials, s.Token is null ? null : Unprotect(s.Token));
        }
        catch { return new State(null, 0, null); } // primo avvio o dato rovinato
    }

    static void Save(string path, State s)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        File.WriteAllText(path, JsonSerializer.Serialize(new Saved(s.LastOk, s.Denials, s.RefreshToken is null ? null : Protect(s.RefreshToken))));
    }

    // DPAPI: il token copiato su un altro PC o un altro utente non si apre.
    // shortcut: fuori da Windows (solo i test su Linux) il token resta in chiaro.
    static string Protect(string v) => OperatingSystem.IsWindows()
        ? Convert.ToBase64String(ProtectedData.Protect(Encoding.UTF8.GetBytes(v), null, DataProtectionScope.CurrentUser)) : v;
    static string Unprotect(string v) => OperatingSystem.IsWindows()
        ? Encoding.UTF8.GetString(ProtectedData.Unprotect(Convert.FromBase64String(v), null, DataProtectionScope.CurrentUser)) : v;
}
