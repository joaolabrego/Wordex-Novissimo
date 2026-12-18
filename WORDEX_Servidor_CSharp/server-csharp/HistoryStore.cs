using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text;

namespace Wordex.Server;

internal sealed class HistoryStore(string path)
{
    private readonly object gate = new();
    private JsonArray Load() {
        if (!File.Exists(path)) return new();
        var items = JsonNode.Parse(File.ReadAllText(path)) as JsonArray ?? throw new InvalidDataException();
        if (items.Any(x => x.Str() is null && !(x is JsonObject obj && obj.Get("Command").Str() is not null && obj.Get("Id").Str() is not null && obj.ContainsKey("Result"))))
            throw new InvalidDataException("Histórico inválido.");
        return items;
    }
    private void Save(JsonArray items) {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        var temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try {
            File.WriteAllText(temp, items.ToJsonString(new JsonSerializerOptions(JsonSerializerOptions.Default) { WriteIndented = true }) + "\n", new UTF8Encoding(false));
            File.Move(temp, path, true);
        } finally { if (File.Exists(temp)) File.Delete(temp); }
    }
    public object Read() {
        lock (gate) try { return new { prompts = Load() }; }
        catch { throw new HttpFault(500, "Não foi possível ler o histórico."); }
    }
    public object Change(string method, JsonNode? data) {
        lock (gate) try {
            if (data is not JsonObject) throw new HttpFault(400, "Pedido inválido.");
            if (method == "POST") {
                var prompt = data.Get("prompt").Str(); var started = data.Get("startedAt");
                if (string.IsNullOrWhiteSpace(prompt) || !started.Date()) throw new HttpFault(400, "Pedido inválido.");
                var items = Load();
                for (int i = 0; i < items.Count; i++)
                    if (items[i].Str() is string old)
                        items[i] = new JsonObject { ["Id"] = Guid.NewGuid().ToString(), ["Command"] = old, ["StartedAt"] = null, ["Result"] = null };
                var id = Guid.NewGuid().ToString();
                items.Insert(0, new JsonObject { ["Id"] = id, ["Command"] = prompt.Trim(), ["StartedAt"] = started.Copy(), ["Result"] = null });
                Save(items); return new { ok = true, id };
            }
            if (method == "PATCH") {
                var id = data.Get("id").Str(); var result = data.Get("result");
                if (id is null || !ValidResult(result)) throw new HttpFault(400, "Resultado inválido.");
                var items = Load();
                var item = items.OfType<JsonObject>().FirstOrDefault(x => x.Get("Id").Str() == id);
                if (item is null) throw new HttpFault(404, "Execução não encontrada.");
                if (item["Result"] is not null) throw new HttpFault(409, "Resultado já registrado.");
                item["Result"] = result.Copy(); Save(items); return new { ok = true };
            }
            var index = data.Get("index").Int(); var count = data.Get("count").Int(); var command = data.Get("prompt").Str();
            if (index is null or < 0 || count is null || command is null) throw new HttpFault(400, "Pedido inválido.");
            var list = Load();
            var entry = index < list.Count ? list[(int)index.Value] : null;
            bool matches = entry?.Str() is string text ? text == command && data.Get("id") is null :
                entry is JsonObject && entry.Get("Id").Str() == data.Get("id").Str() && entry.Get("Command").Str() == command;
            if (list.Count != count || !matches) throw new HttpFault(409, "O histórico mudou. Selecione novamente.");
            list.RemoveAt((int)index.Value); Save(list); return new { prompts = list };
        } catch (HttpFault) { throw; }
        catch { throw new HttpFault(500, "Não foi possível salvar o histórico."); }
    }
    static bool ValidResult(JsonNode? r) {
        if (r.Get("Status").Str() is not ("Success" or "Error") || !r.Get("FinishedAt").Date() ||
            r.Get("Messages") is not JsonArray arr || arr.Any(x => x.Str() is null)) return false;
        return new[] {"ElapsedSeconds","Queries","InputTokens","OutputTokens","TotalTokens","SessionTotalTokens","Operations","MissingUsageQueries","SessionMissingUsageQueries"}
            .All(k => r.Get(k).Int() is >= 0 and <= 9007199254740991L);
    }
}
