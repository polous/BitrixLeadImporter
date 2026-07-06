using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;

namespace BitrixLeadImporter;

internal sealed class BitrixClient
{
    private static readonly HttpClient HttpClient = new();
    private static readonly JsonSerializerOptions JsonOptions = new() { PropertyNameCaseInsensitive = true };
    private readonly string _webhook;

    public BitrixClient(string webhook)
    {
        _webhook = webhook?.Trim().TrimEnd('/') ?? "";
        if (string.IsNullOrWhiteSpace(_webhook))
        {
            throw new InvalidOperationException("Укажи входящий webhook Bitrix.");
        }
    }

    public async Task<JsonDocument> CallAsync(string method, object payload, CancellationToken cancellationToken)
    {
        using var request = new HttpRequestMessage(HttpMethod.Post, $"{_webhook}/{method}.json")
        {
            Content = new StringContent(JsonSerializer.Serialize(payload, JsonOptions), Encoding.UTF8, "application/json")
        };
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

        using var response = await HttpClient.SendAsync(request, cancellationToken);
        var content = await response.Content.ReadAsStringAsync(cancellationToken);
        var document = JsonDocument.Parse(content);

        if (document.RootElement.TryGetProperty("error", out var error))
        {
            var description = document.RootElement.TryGetProperty("error_description", out var errorDescription)
                ? errorDescription.GetString()
                : "";
            throw new InvalidOperationException($"{method}: {error.GetString()}: {description}");
        }

        response.EnsureSuccessStatusCode();
        return document;
    }

    public Task<JsonDocument> BatchAsync(Dictionary<string, string> commands, CancellationToken cancellationToken)
    {
        return CallAsync("batch", new { halt = 0, cmd = commands }, cancellationToken);
    }

    public static string BuildCommand(string method, IReadOnlyDictionary<string, string> parameters)
    {
        if (parameters.Count == 0)
        {
            return method;
        }

        return method + "?" + string.Join("&", parameters.Select(pair =>
            $"{Uri.EscapeDataString(pair.Key)}={Uri.EscapeDataString(pair.Value)}"));
    }

    public static string GetString(JsonElement element)
    {
        return element.ValueKind switch
        {
            JsonValueKind.String => element.GetString() ?? "",
            JsonValueKind.Number => element.GetRawText(),
            JsonValueKind.True => "true",
            JsonValueKind.False => "false",
            _ => ""
        };
    }
}
