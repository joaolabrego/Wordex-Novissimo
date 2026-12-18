using System.Diagnostics;
using System.Globalization;
using System.Net.WebSockets;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace Wordex.Server;

internal sealed class PdfService
{
    private sealed record Job(int Bytes, TaskCompletionSource<bool> Admission);
    private readonly object gate = new();
    private readonly LinkedList<Job> waiting = new();
    private readonly int concurrency;
    private readonly long maxPendingBytes;
    private int active;
    private long pendingBytes;
    public PdfService() {
        if (!int.TryParse(Environment.GetEnvironmentVariable("WORDEX_PDF_CONCURRENCY") ?? "2", out concurrency) || concurrency is < 1 or > 8)
            throw new InvalidDataException("WORDEX_PDF_CONCURRENCY deve estar entre 1 e 8.");
        if (!double.TryParse(Environment.GetEnvironmentVariable("WORDEX_PDF_QUEUE_MB") ?? "128", CultureInfo.InvariantCulture, out var mb) ||
            !double.IsFinite(mb) || mb <= 0 || mb * 1024 * 1024 > 9007199254740991 || mb * 1024 * 1024 != Math.Truncate(mb * 1024 * 1024))
            throw new InvalidDataException("WORDEX_PDF_QUEUE_MB deve ser um valor positivo válido em MB.");
        maxPendingBytes = (long)(mb * 1024 * 1024);
    }
    private async Task Acquire(int size, CancellationToken cancellation) {
        cancellation.ThrowIfCancellationRequested();
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
        timeout.CancelAfter(TimeSpan.FromSeconds(120));
        var job = new Job(size, new(TaskCreationOptions.RunContinuationsAsynchronously));
        LinkedListNode<Job> node;
        lock (gate) {
            if (size > maxPendingBytes - pendingBytes) throw new HttpFault(503, "Fila de PDF lotada.");
            node = waiting.AddLast(job);
            pendingBytes += size;
            Drain();
        }
        // A cancellation removes a job only while it is waiting. Once admitted,
        // RenderAsync owns the slot and releases it even if already cancelled.
        using var registration = timeout.Token.Register(() => {
            lock (gate) {
                if (node.List is null) return;
                waiting.Remove(node); pendingBytes -= size;
                job.Admission.TrySetCanceled(timeout.Token); Drain();
            }
        });
        try { await job.Admission.Task; }
        catch (OperationCanceledException) when (!cancellation.IsCancellationRequested) {
            throw new HttpFault(504, "Tempo de espera na fila excedido.");
        }
    }
    private void Drain() {
        // Called only under gate.
        while (active < concurrency && waiting.First is { } node) {
            waiting.RemoveFirst();
            pendingBytes -= node.Value.Bytes;
            active++;
            node.Value.Admission.TrySetResult(true);
        }
    }
    private void Release() { lock (gate) { active--; Drain(); } }
    private sealed record Page(double Width, double Height, string Html);
    private sealed record Document(Page[] Pages, string[] Styles, int Width, int Height);
    private static int Dimension(JsonNode? node, int fallback) {
        var n = node.Num();
        return n.HasValue ? (int)Math.Clamp(Math.Round(n.Value), 100, 8192) : fallback;
    }
    private static Document Validate(JsonNode? body) {
        if (body.Get("pages") is not JsonArray pages || pages.Count is < 1 or > 2000 ||
            body.Get("styles") is not JsonArray styles || styles.Any(x => x.Str() is null))
            throw new HttpFault(400, "Páginas inválidas.");
        var list = new List<Page>();
        foreach (var p in pages) {
            var w = p.Get("width").Num(); var h = p.Get("height").Num(); var html = p.Get("html").Str();
            if (w is null or < 10 or > 20000 || h is null or < 10 or > 20000 || html is null)
                throw new HttpFault(400, "Páginas inválidas.");
            list.Add(new(w.Value, h.Value, html));
        }
        var viewport = body.Get("viewport");
        return new(list.ToArray(), styles.Select(s => s.Str()!).ToArray(), Dimension(viewport.Get("width"), 1280), Dimension(viewport.Get("height"), 900));
    }
    public async Task<byte[]> RenderAsync(JsonNode? body, int bytes, CancellationToken cancellation) {
        var doc = Validate(body);
        await Acquire(bytes, cancellation);
        try {
            using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
            deadline.CancelAfter(TimeSpan.FromSeconds(60));
            try { return await ConvertAsync(doc, deadline.Token); }
            catch (OperationCanceledException) when (cancellation.IsCancellationRequested) { throw; }
            catch (Exception) when (deadline.IsCancellationRequested) { throw new HttpFault(504, "Tempo de conversão excedido."); }
            catch (Exception ex) {
                // Do not log report content, HTML, token, or paths from remote data.
                string detail = ex switch {
                    DevToolsFault fault => fault.Message,
                    InvalidOperationException when ex.Message is "Não foi possível iniciar o Edge." or "O Edge encerrou durante a inicialização." => ex.Message,
                    FileNotFoundException => "Executável do Edge não encontrado. Confira WORDEX_PDF_BROWSER.",
                    TimeoutException => "O Edge não disponibilizou o DevTools no prazo de inicialização.",
                    InvalidDataException when ex.Message is "A estrutura do Paginado não foi preservada." or "O Chromium alterou a quantidade de páginas." => ex.Message,
                    _ => ex.GetType().Name
                };
                Console.WriteLine($"[PDF] Conversão nativa indisponível: {detail}");
                throw new HttpFault(503, "Conversão nativa indisponível: " + detail);
            }
        } finally { Release(); }
    }
    private static string FindEdge() {
        var custom = Environment.GetEnvironmentVariable("WORDEX_PDF_BROWSER");
        if (!string.IsNullOrWhiteSpace(custom)) {
            if (File.Exists(custom)) return Path.GetFullPath(custom);
            throw new FileNotFoundException("WORDEX_PDF_BROWSER não encontrado.");
        }
        foreach (var root in new[] { Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
                                     Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                                     Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData) }) {
            if (string.IsNullOrWhiteSpace(root)) continue;
            var candidate = Path.Combine(root, "Microsoft", "Edge", "Application", "msedge.exe");
            if (File.Exists(candidate)) return candidate;
        }
        throw new FileNotFoundException("Microsoft Edge não encontrado.");
    }
    private static string BuildHtml(Document doc) {
        var text = new StringBuilder();
        text.Append("<!DOCTYPE html><html lang=\"pt-BR\"><head><meta charset=\"UTF-8\"><meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; img-src data:; font-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'; frame-src 'none'; object-src 'none'\">");
        foreach (var style in doc.Styles)
            text.Append("<style>").Append(Regex.Replace(style, "</style", _ => "<\\/style", RegexOptions.IgnoreCase)).Append("</style>\n");
        text.Append("<style>html,body{margin:0!important;padding:0!important;background:white!important;display:block!important;width:auto!important;height:auto!important;min-height:0!important;overflow:visible!important}#mergeResultBody{display:block!important;margin:0!important;padding:0!important;height:auto!important;max-height:none!important;overflow:visible!important;background:white!important}#mergeResultBody>.pagex-page{margin:0!important;box-shadow:none!important;break-inside:avoid;break-after:page;overflow:hidden!important;-webkit-print-color-adjust:exact;print-color-adjust:exact}#mergeResultBody>.pagex-page:last-child{break-after:auto}");
        for (int i = 0; i < doc.Pages.Length; i++) {
            var p = doc.Pages[i]; var w = p.Width.ToString("G", CultureInfo.InvariantCulture); var h = p.Height.ToString("G", CultureInfo.InvariantCulture);
            text.Append($"@page wx{i}{{size:{w}px {h}px;margin:0}}#mergeResultBody>.pagex-page:nth-child({i + 1}){{page:wx{i};width:{w}px!important;height:{h}px!important;}}\n");
        }
        text.Append("</style></head><body><div id=\"mergeResultBody\">");
        foreach (var p in doc.Pages) text.Append(p.Html);
        return text.Append("</div></body></html>").ToString();
    }
    private static async Task<byte[]> ConvertAsync(Document doc, CancellationToken ct) {
        ct.ThrowIfCancellationRequested();
        string profile = Path.Combine(Path.GetTempPath(), "Wordex-Pdf-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(profile);
        Process? browser = null;
        try {
            var psi = new ProcessStartInfo(FindEdge()) { UseShellExecute = false, CreateNoWindow = true,
                RedirectStandardError = true, RedirectStandardOutput = true };
            // Never use an existing personal Edge profile or disable the Chromium sandbox.
            foreach (var flag in new[] { "--headless=new", "--remote-debugging-port=0", "--remote-debugging-address=127.0.0.1",
                "--user-data-dir=" + profile, "--no-first-run", "--no-default-browser-check", "--disable-sync",
                "--disable-background-networking", "--disable-background-mode", "--disable-component-update",
                "--disable-default-apps", "--disable-extensions", "--disable-breakpad", "--disk-cache-size=1", "--no-proxy-server", "about:blank" })
                psi.ArgumentList.Add(flag);
            browser = Process.Start(psi) ?? throw new InvalidOperationException("Não foi possível iniciar o Edge.");
            browser.OutputDataReceived += (_, _) => { };
            browser.ErrorDataReceived += (_, _) => { };
            browser.BeginOutputReadLine(); browser.BeginErrorReadLine();
            var activePort = Path.Combine(profile, "DevToolsActivePort");
            string? ws = null;
            using (var startup = CancellationTokenSource.CreateLinkedTokenSource(ct)) {
                startup.CancelAfter(TimeSpan.FromSeconds(15));
                try {
                    while (ws is null) {
                        startup.Token.ThrowIfCancellationRequested();
                        if (browser.HasExited) throw new InvalidOperationException("O Edge encerrou durante a inicialização.");
                        if (File.Exists(activePort)) {
                            try {
                                var lines = await File.ReadAllLinesAsync(activePort, startup.Token);
                                if (lines.Length >= 2 && int.TryParse(lines[0], out int port) && port is > 0 and <= 65535 &&
                                    Regex.IsMatch(lines[1], @"^/devtools/browser/[a-zA-Z0-9-]+$"))
                                    ws = $"ws://127.0.0.1:{port}{lines[1]}";
                            } catch (IOException) { }
                        }
                        if (ws is null) await Task.Delay(50, startup.Token);
                    }
                } catch (OperationCanceledException) when (!ct.IsCancellationRequested) {
                    throw new TimeoutException("O Edge não disponibilizou o DevTools em 15 segundos.");
                }
            }
            using var cdp = new CdpConnection();
            await cdp.ConnectAsync(new Uri(ws), ct);
            var target = await cdp.CallAsync("Target.createTarget", new { url = "about:blank" }, null, ct);
            var targetId = target.Get("targetId").Str() ?? throw new InvalidDataException("Target inválido.");
            var attached = await cdp.CallAsync("Target.attachToTarget", new { targetId, flatten = true }, null, ct);
            var session = attached.Get("sessionId").Str() ?? throw new InvalidDataException("Sessão inválida.");
            Task<JsonNode?> Call(string method, object? args = null) => cdp.CallAsync(method, args, session, ct);
            await Call("Page.enable");
            await Call("Runtime.enable");
            await Call("Network.enable");
            await Call("Network.setCacheDisabled", new { cacheDisabled = true });
            await Call("Network.setBypassServiceWorker", new { bypass = true });
            await Call("Emulation.setScriptExecutionDisabled", new { value = true });
            await Call("Network.setBlockedURLs", new { urls = new[] {"http://*", "https://*", "file://*", "ftp://*", "ws://*", "wss://*"} });
            await Call("Fetch.enable", new { patterns = new[] { new { urlPattern = "*", requestStage = "Request" } } });
            await Call("Emulation.setDeviceMetricsOverride", new { width = doc.Width, height = doc.Height, deviceScaleFactor = 1, mobile = false });
            await Call("Emulation.setEmulatedMedia", new { media = "screen" });
            var tree = await Call("Page.getFrameTree");
            var frameId = tree.Get("frameTree").Get("frame").Get("id").Str() ?? throw new InvalidDataException("Frame inválido.");
            await Call("Page.setDocumentContent", new { frameId, html = BuildHtml(doc) });
            // CDP evaluation is browser instrumentation; document-authored scripts remain disabled.
            var evaluated = await Call("Runtime.evaluate", new {
                expression = "(async()=>{await document.fonts.ready;await Promise.all([...document.images].map(img=>img.decode()));return document.querySelectorAll('#mergeResultBody > .pagex-page').length;})()",
                awaitPromise = true, returnByValue = true
            });
            if (evaluated.Get("exceptionDetails") is not null || evaluated.Get("result").Get("value").Int() != doc.Pages.Length)
                throw new InvalidDataException("A estrutura do Paginado não foi preservada.");
            var printed = await Call("Page.printToPDF", new { printBackground = true, preferCSSPageSize = true,
                displayHeaderFooter = false, marginTop = 0, marginBottom = 0, marginLeft = 0, marginRight = 0,
                transferMode = "ReturnAsStream" });
            byte[] pdf;
            var stream = printed.Get("stream").Str();
            if (stream is not null) {
                using var output = new MemoryStream();
                try {
                    while (true) {
                        var part = await Call("IO.read", new { handle = stream, size = 1_048_576 });
                        var data = part.Get("data").Str() ?? "";
                        var isBase64 = part.Get("base64Encoded") is JsonValue v && v.TryGetValue<bool>(out var b) && b;
                        var chunk = isBase64 ? System.Convert.FromBase64String(data) : Encoding.Latin1.GetBytes(data);
                        output.Write(chunk);
                        if (part.Get("eof") is JsonValue end && end.TryGetValue<bool>(out var eof) && eof) break;
                        if (chunk.Length == 0) throw new InvalidDataException("Fluxo PDF incompleto.");
                    }
                    pdf = output.ToArray();
                } finally {
                    if (!ct.IsCancellationRequested) await Call("IO.close", new { handle = stream });
                }
            } else pdf = System.Convert.FromBase64String(printed.Get("data").Str() ?? throw new InvalidDataException("PDF vazio."));
            if (!pdf.AsSpan().StartsWith("%PDF-"u8) || Regex.Matches(Encoding.Latin1.GetString(pdf), @"/Type\s*/Page\b").Count != doc.Pages.Length)
                throw new InvalidDataException("O Chromium alterou a quantidade de páginas.");
            ct.ThrowIfCancellationRequested();
            // Graceful exit first; the finally block kills the private process if necessary.
            using var close = new CancellationTokenSource(TimeSpan.FromSeconds(2));
            try { await cdp.CallAsync("Browser.close", null, null, close.Token); } catch { }
            return pdf;
        } finally {
            if (browser is not null) {
                try {
                    if (!browser.HasExited) browser.Kill(entireProcessTree: true);
                    using var wait = new CancellationTokenSource(TimeSpan.FromSeconds(3));
                    await browser.WaitForExitAsync(wait.Token);
                } catch { }
                browser.Dispose();
            }
            for (int i = 0; i < 8; i++) {
                try { Directory.Delete(profile, true); break; }
                catch (IOException) { await Task.Delay(100); }
                catch (UnauthorizedAccessException) { await Task.Delay(100); }
            }
            if (Directory.Exists(profile)) Console.WriteLine("[PDF] Não foi possível remover um perfil temporário do Edge.");
        }
    }
}

internal sealed class DevToolsFault : InvalidOperationException
{
    public DevToolsFault(string method, long? code, string? protocolMessage)
        : base($"DevTools: {method} (código {code?.ToString(CultureInfo.InvariantCulture) ?? "?"})" +
            SafeDetail(protocolMessage)) { }

    // Only recognized generic protocol error messages are returned to clients/logs.
    // The error.data field and raw parameters are never included.
    private static string SafeDetail(string? value) {
        if (string.IsNullOrEmpty(value)) return ".";
        var known = new[] { "Invalid parameters", "Method not found", "Internal error",
            "Target closed", "Session with given id not found", "Cannot find context",
            "Script execution is disabled", "Not supported", "PrintToPDF is not implemented",
            "Printing failed", "Target crashed", "Access denied" };
        var match = known.FirstOrDefault(x => value.Contains(x, StringComparison.OrdinalIgnoreCase));
        return match is null ? "." : ": " + match + ".";
    }
}

// Minimal CDP transport; commands are sequential per isolated browser. Events
// (including blocked requests) are drained while awaiting each command.
internal sealed class CdpConnection : IDisposable
{
    private readonly ClientWebSocket socket = new();
    private int id;
    private readonly JsonSerializerOptions json = new() { Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
    public Task ConnectAsync(Uri endpoint, CancellationToken ct) {
        socket.Options.Proxy = null;
        return socket.ConnectAsync(endpoint, ct);
    }
    async Task SendAsync(int commandId, string method, object? parameters, string? session, CancellationToken ct) {
        var message = new Dictionary<string, object?> { ["id"] = commandId, ["method"] = method };
        if (parameters is not null) message["params"] = parameters;
        if (session is not null) message["sessionId"] = session;
        var bytes = JsonSerializer.SerializeToUtf8Bytes(message, json);
        await socket.SendAsync(bytes.AsMemory(), WebSocketMessageType.Text, true, ct);
    }
    async Task<JsonNode?> ReadAsync(CancellationToken ct) {
        using var buffer = new MemoryStream();
        var chunk = new byte[65536];
        while (true) {
            var part = await socket.ReceiveAsync(chunk.AsMemory(), ct);
            if (part.MessageType == WebSocketMessageType.Close) throw new IOException("Conexão DevTools encerrada.");
            buffer.Write(chunk, 0, part.Count);
            if (buffer.Length > 128 * 1024 * 1024) throw new InvalidDataException("Resposta DevTools excessiva.");
            if (part.EndOfMessage) return JsonNode.Parse(buffer.GetBuffer().AsSpan(0, (int)buffer.Length));
        }
    }
    public async Task<JsonNode?> CallAsync(string method, object? parameters, string? session, CancellationToken ct) {
        int current = ++id;
        await SendAsync(current, method, parameters, session, ct);
        while (true) {
            var message = await ReadAsync(ct);
            if (message.Get("method").Str() == "Fetch.requestPaused") {
                var p = message.Get("params"); var requestId = p.Get("requestId").Str();
                var url = p.Get("request").Get("url").Str() ?? "";
                var eventSession = message.Get("sessionId").Str() ?? session;
                if (requestId is not null) {
                    // data: resources are the only allowed embedded image/font inputs.
                    if (url.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
                        await SendAsync(++id, "Fetch.continueRequest", new { requestId }, eventSession, ct);
                    else
                        await SendAsync(++id, "Fetch.failRequest", new { requestId, errorReason = "BlockedByClient" }, eventSession, ct);
                }
                continue;
            }
            if (message.Get("id").Int() != current) continue;
            if (message.Get("error") is JsonNode error)
                throw new DevToolsFault(method, error.Get("code").Int(), error.Get("message").Str());
            return message.Get("result");
        }
    }
    public void Dispose() { socket.Abort(); socket.Dispose(); }
}
