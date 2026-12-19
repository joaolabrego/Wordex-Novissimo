using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Security.Cryptography;
using Microsoft.AspNetCore.Http.Features;

namespace Wordex.Server;

internal sealed record LocalConfig(string Root, Uri Server, string Origin, string Token, HashSet<string> AllowedOrigins)
{
    // Reads only the documented literal fields of the existing JS configuration;
    // never executes JavaScript or exposes the token in logs.
    public static LocalConfig Load(string root)
    {
        var js = File.ReadAllText(Path.Combine(root, "js", "wordex-config.js"));
        string Literal(string name) {
            var m = Regex.Match(js, @"(?m)^\s*" + name + @"\s*:\s*(['""])([^'""]+)\1");
            return m.Success ? m.Groups[2].Value : throw new InvalidDataException("Configuração inválida: " + name);
        }
        var server = new Uri(Literal("serverUrl"), UriKind.Absolute);
        if (server.Scheme != "http" || server.Host is not ("127.0.0.1" or "localhost") ||
            server.UserInfo != "" || server.AbsolutePath != "/" || server.Query != "" || server.Fragment != "")
            throw new InvalidDataException("serverUrl deve ser HTTP local (127.0.0.1 ou localhost).");
        var token = Literal("localAccessToken");
        if (!Regex.IsMatch(token, "^[a-f0-9]{64}$")) throw new InvalidDataException("Credencial local inválida.");
        var origins = Regex.Match(js, @"(?m)^\s*allowedOrigins\s*:\s*\[([^\]]*)\]");
        if (!origins.Success) throw new InvalidDataException("allowedOrigins deve ser uma lista de origens literais.");
        var raw = origins.Groups[1].Value;
        var set = new HashSet<string>(StringComparer.Ordinal);
        foreach (var item in raw.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries)) {
            var m = Regex.Match(item, @"^(['""])([^'""]+)\1$");
            if (!m.Success) throw new InvalidDataException("Origem não literal em allowedOrigins.");
            var origin = m.Groups[2].Value;
            if (!Uri.TryCreate(origin, UriKind.Absolute, out var u) || u.Scheme is not ("http" or "https") ||
                origin != u.GetLeftPart(UriPartial.Authority) || u.UserInfo != "")
                throw new InvalidDataException("Origem inválida em allowedOrigins.");
            set.Add(origin);
        }
        return new(root, server, server.GetLeftPart(UriPartial.Authority), token, set);
    }
}
internal static class JsonUtil
{
    public static JsonNode? Get(this JsonNode? node, string name) => node is JsonObject obj ? obj[name] : null;
    public static JsonNode? At(this JsonNode? node, int index) => node is JsonArray arr && index < arr.Count && index >= 0 ? arr[index] : null;
    public static string? Str(this JsonNode? node) => node is JsonValue v && v.TryGetValue<string>(out var s) ? s : null;
    public static long? Int(this JsonNode? node) => node is JsonValue v && v.TryGetValue<long>(out var x) ? x : null;
    public static double? Num(this JsonNode? node) => node is JsonValue v && v.TryGetValue<double>(out var x) && double.IsFinite(x) ? x : null;
    public static bool Date(this JsonNode? node) => DateTimeOffset.TryParse(node.Str(), out _);
    public static JsonNode? Copy(this JsonNode? node) => node?.DeepClone();
}
internal sealed class HttpFault(int status, string message) : Exception(message)
{
    public int Status { get; } = status;
}
internal static class Program
{
    public static async Task<int> Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        Console.InputEncoding = Encoding.UTF8;
        try {
            var rootIndex = Array.IndexOf(args, "--root");
            var root = Path.GetFullPath(rootIndex >= 0 && rootIndex + 1 < args.Length ? args[rootIndex + 1] : FindRoot());
            if (!File.Exists(Path.Combine(root, "wordex.html"))) throw new FileNotFoundException("Coloque wordex.html na raiz do Wordex.");
            var cfg = LocalConfig.Load(root);
            var ai = new AiService(root);
            var history = new HistoryStore(Path.Combine(root, "json", "history.json"));
            var pdf = new PdfService();
            var license = new LicenseService();
            var builder = WebApplication.CreateSlimBuilder(Array.Empty<string>());
            builder.Logging.ClearProviders();
            builder.WebHost.ConfigureKestrel(k => {
                k.AddServerHeader = false;
                k.Limits.MaxRequestBodySize = 64_000_001;
                if (cfg.Server.Host == "localhost") k.ListenLocalhost(cfg.Server.Port);
                else k.Listen(IPAddress.Loopback, cfg.Server.Port);
            });
            var app = builder.Build();
            app.Run(ctx => Handle(ctx, cfg, ai, history, pdf, license));
            await app.StartAsync();
            Console.WriteLine($"\nWORDEX — servidor C# / .NET 10 pronto.\nEndereço: {cfg.Origin}/wordex.html\nCtrl+C para encerrar.\n");
            var initialLicense = license.Status();
            Console.WriteLine(initialLicense.valid
                ? initialLicense.kind == "temporary" ? $"Licença temporária válida até {initialLicense.expiration}." : "Licença válida."
                : initialLicense.message + " Abra o Wordex para adquirir ou instalar a licença.");
            if (args.Contains("--sem-ia")) Console.WriteLine("Modo sem IA. Servidor de PDF ativo.");
            else {
                // Keep serving PDFs while the operator enters the provider/key.
                _ = Task.Run(async () => {
                    try { await ai.ConfigureAsync(); }
                    catch (Exception) { Console.WriteLine("Não foi possível configurar a IA. O servidor de PDF permanece ativo."); }
                });
            }
            await app.WaitForShutdownAsync();
            await app.DisposeAsync();
            return 0;
        } catch (Exception ex) {
            Console.Error.WriteLine("Falha ao iniciar o servidor: " + ex.Message);
            Console.Error.WriteLine("Verifique a configuração e se a porta está livre (encerre o Node.js anterior).");
            return 1;
        }
    }
    static string FindRoot() {
        foreach (var start in new[] { Directory.GetCurrentDirectory(), AppContext.BaseDirectory }) {
            for (var dir = new DirectoryInfo(start); dir is not null; dir = dir.Parent)
                if (File.Exists(Path.Combine(dir.FullName, "wordex.html")) &&
                    File.Exists(Path.Combine(dir.FullName, "js", "wordex-config.js"))) return dir.FullName;
        }
        return Directory.GetCurrentDirectory();
    }
    static readonly Dictionary<string, string> Assets = new(StringComparer.Ordinal) {
        ["/wordex.html"] = "text/html; charset=utf-8",
        ["/manifest.webmanifest"] = "application/manifest+json; charset=utf-8",
        ["/js/service-worker.js"] = "text/javascript; charset=utf-8",
        ["/js/wordex-config.js"] = "text/javascript; charset=utf-8",
        ["/images/wordex-192.png"] = "image/png",
        ["/images/wordex-512.png"] = "image/png"
    };
    static readonly HashSet<string> Api = new(StringComparer.Ordinal) { "/api/wordex", "/api/wordex/status", "/api/wordex/history", "/api/wordex/pdf", "/api/wordex/license" };
    static string Header(HttpContext ctx, string name) => ctx.Request.Headers[name].ToString();
    static async Task Json(HttpContext ctx, int status, object payload) {
        ctx.Response.StatusCode = status;
        ctx.Response.ContentType = "application/json; charset=utf-8";
        ctx.Response.Headers.CacheControl = "no-store";
        await JsonSerializer.SerializeAsync(ctx.Response.Body, payload, cancellationToken: ctx.RequestAborted);
    }
    static Task Error(HttpContext ctx, int status, string message) => Json(ctx, status, new { error = message });
    static bool IsJson(string? ct) => Regex.IsMatch(ct ?? "", @"^application/json(?:\s*;|$)", RegexOptions.IgnoreCase);
    static async Task<(JsonNode? Node, int Bytes)> ReadBody(HttpContext ctx, int max, string invalid, string tooLarge) {
        if (!IsJson(ctx.Request.ContentType)) throw new HttpFault(415, "Formato inválido.");
        if (ctx.Request.ContentLength > max) throw new HttpFault(413, tooLarge);
        using var data = new MemoryStream();
        var buf = new byte[65536];
        try {
            while (true) {
                int n = await ctx.Request.Body.ReadAsync(buf, ctx.RequestAborted);
                if (n == 0) break;
                if (data.Length + n > max) throw new HttpFault(413, tooLarge);
                data.Write(buf, 0, n);
            }
        } catch (BadHttpRequestException ex) when (ex.StatusCode == 413) { throw new HttpFault(413, tooLarge); }
        try {
            return (JsonNode.Parse(data.GetBuffer().AsSpan(0, (int)data.Length), documentOptions: new JsonDocumentOptions { MaxDepth = 256 }), (int)data.Length);
        } catch (JsonException) { throw new HttpFault(400, invalid); }
    }
    static async Task Handle(HttpContext ctx, LocalConfig cfg, AiService ai, HistoryStore history, PdfService pdf, LicenseService license) {
        try {
            var req = ctx.Request;
            var path = ctx.Features.Get<IHttpRequestFeature>()?.RawTarget ?? req.Path.ToString() + req.QueryString.ToString();
            var method = req.Method;
            if (!string.Equals(Header(ctx, "Host"), cfg.Server.Authority, StringComparison.Ordinal))
                throw new HttpFault(403, "Host não autorizado.");
            if (method == "GET" && path == "/") {
                ctx.Response.StatusCode = 302; ctx.Response.Headers.Location = "/wordex.html"; ctx.Response.Headers.CacheControl = "no-store"; return;
            }
            if (method == "GET" && path == "/wordex.html?wx-refresh=1") path = "/wordex.html";
            if (method == "GET" && Regex.IsMatch(path, @"^/(manifest\.webmanifest|images/wordex-(192|512)\.png)\?v=(351|352)$"))
                path = path.Split('?')[0];
            var origin = Header(ctx, "Origin");
            var site = Header(ctx, "Sec-Fetch-Site");
            if (method == "GET" && Assets.TryGetValue(path, out var type)) {
                if (path == "/js/wordex-config.js" && ((origin != "" && origin != cfg.Origin) || site is not ("" or "same-origin" or "none")))
                    throw new HttpFault(403, "Origem não autorizada.");
                var file = Path.Combine(cfg.Root, path[1..]);
                if (!File.Exists(file)) throw new HttpFault(404, "Recurso PWA não encontrado.");
                ctx.Response.ContentType = type;
                ctx.Response.Headers.CacheControl = path is "/wordex.html" or "/js/service-worker.js" or "/js/wordex-config.js" ? "no-store" : "no-cache";
                ctx.Response.Headers["X-Content-Type-Options"] = "nosniff";
                if (path == "/js/service-worker.js") ctx.Response.Headers["Service-Worker-Allowed"] = "/";
                if (path == "/js/wordex-config.js") ctx.Response.Headers["Cross-Origin-Resource-Policy"] = "same-origin";
                await ctx.Response.SendFileAsync(file, ctx.RequestAborted); return;
            }
            if (!Api.Contains(path)) throw new HttpFault(403, "Recurso não autorizado.");
            bool same = origin == cfg.Origin || (origin == "" && site is ("" or "same-origin" or "none"));
            bool external = origin == "null" || cfg.AllowedOrigins.Contains(origin);
            if (!same && !external) throw new HttpFault(403, "Origem não autorizada.");
            if (external && !same) {
                ctx.Response.Headers["Access-Control-Allow-Origin"] = origin;
                ctx.Response.Headers.Vary = "Origin";
                if (method == "OPTIONS") {
                    if (Header(ctx, "Access-Control-Request-Method") is not ("GET" or "POST" or "PATCH" or "DELETE")) throw new HttpFault(403, "Método não autorizado.");
                    ctx.Response.Headers["Access-Control-Allow-Methods"] = "GET, POST, PATCH, DELETE";
                    ctx.Response.Headers["Access-Control-Allow-Headers"] = "Content-Type, X-Wordex-Access";
                    if (Header(ctx, "Access-Control-Request-Private-Network") == "true") ctx.Response.Headers["Access-Control-Allow-Private-Network"] = "true";
                    ctx.Response.StatusCode = 204; ctx.Response.Headers.CacheControl = "no-store"; return;
                }
                var supplied = Encoding.UTF8.GetBytes(Header(ctx, "X-Wordex-Access"));
                var expected = Encoding.UTF8.GetBytes(cfg.Token);
                if (supplied.Length != expected.Length || !CryptographicOperations.FixedTimeEquals(supplied, expected))
                    throw new HttpFault(403, "Credencial local inválida.");
            }
            bool write = origin == cfg.Origin || (external && !same);
            if (method == "GET" && path == "/api/wordex/status") {
                var state = license.Status();
                await Json(ctx, 200, new { aiAvailable = state.valid && ai.Available, license = state }); return;
            }
            if (path == "/api/wordex/license") {
                if (method != "POST" || !write) throw new HttpFault(403, "Origem ou recurso não autorizado.");
                var (body, _) = await ReadBody(ctx, 220_000, "Chave inválida.", "Chave muito extensa.");
                var state = license.Install(body.Get("license").Str());
                await Json(ctx, state.valid ? 200 : 400, new { license = state }); return;
            }
            var currentLicense = license.Status();
            if (!currentLicense.valid) {
                await Json(ctx, 403, new { error = currentLicense.message, code = "license_required", license = currentLicense }); return;
            }
            if (path == "/api/wordex/pdf") {
                if (method != "POST" || !write) throw new HttpFault(403, "Origem ou recurso não autorizado.");
                var (body, size) = await ReadBody(ctx, 64_000_000, "Documento inválido.", "Documento muito grande.");
                var result = await pdf.RenderAsync(body, size, ctx.RequestAborted);
                ctx.Response.ContentType = "application/pdf";
                ctx.Response.Headers.CacheControl = "no-store";
                ctx.Response.Headers["X-Content-Type-Options"] = "nosniff";
                ctx.Response.ContentLength = result.Length;
                await ctx.Response.Body.WriteAsync(result, ctx.RequestAborted); return;
            }
            if (path == "/api/wordex/history") {
                if (method == "GET") { await Json(ctx, 200, history.Read()); return; }
                if (method is not ("POST" or "PATCH" or "DELETE") || !write) throw new HttpFault(403, "Origem ou recurso não autorizado.");
                var (body, _) = await ReadBody(ctx, 2_000_000, "Pedido inválido.", "Pedido muito grande.");
                await Json(ctx, 200, history.Change(method, body)); return;
            }
            if (method != "POST" || path != "/api/wordex" || !write) throw new HttpFault(403, "Origem ou recurso não autorizado.");
            var (input, _) = await ReadBody(ctx, 2_000_000, "Contexto ou pedido inválido.", "Pedido muito grande.");
            var context = input.Get("context").Str(); var prompt = input.Get("prompt").Str();
            if (string.IsNullOrWhiteSpace(context) || string.IsNullOrWhiteSpace(prompt)) throw new HttpFault(400, "Contexto ou pedido inválido.");
            var (status, reply) = await ai.GenerateAsync(context, prompt, ctx.RequestAborted);
            await Json(ctx, status, reply);
        } catch (OperationCanceledException) when (ctx.RequestAborted.IsCancellationRequested) { }
        catch (HttpFault ex) { if (!ctx.Response.HasStarted && !ctx.RequestAborted.IsCancellationRequested) await Error(ctx, ex.Status, ex.Message); }
        catch (Exception) {
            if (!ctx.Response.HasStarted && !ctx.RequestAborted.IsCancellationRequested) await Error(ctx, 500, "Falha interna do servidor Wordex.");
        }
    }
}
