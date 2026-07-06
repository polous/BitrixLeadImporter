using System.Text.RegularExpressions;

namespace BitrixLeadImporter;

internal sealed class GoogleSheetsDownloader
{
    private static readonly HttpClient HttpClient = new();
    private static readonly Regex SpreadsheetIdPattern = new(@"/spreadsheets/d/([^/]+)", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    private static readonly Regex GidPattern = new(@"[?#&]gid=(\d+)", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    public async Task<string> DownloadCsvAsync(string url, CancellationToken cancellationToken, bool forceRefresh = false)
    {
        var spreadsheetId = ExtractSpreadsheetId(url);
        var gid = ExtractGid(url);
        var exportUrl = $"https://docs.google.com/spreadsheets/d/{spreadsheetId}/export?format=csv&gid={gid}";
        var targetPath = Path.Combine(AppStorage.DataDirectory, $"google-sheet-{spreadsheetId}-{gid}.csv");
        if (!forceRefresh && TryUseCachedFile(targetPath))
        {
            CleanupLegacyDownloads(spreadsheetId, $"-{gid}-*.csv", $"google-sheet-{spreadsheetId}-{gid}.csv");
            return targetPath;
        }

        using var response = await HttpClient.GetAsync(exportUrl, cancellationToken);
        response.EnsureSuccessStatusCode();
        var contentType = response.Content.Headers.ContentType?.MediaType ?? "";
        if (!contentType.Contains("csv", StringComparison.OrdinalIgnoreCase)
            && !contentType.Contains("text/plain", StringComparison.OrdinalIgnoreCase)
            && !contentType.Contains("application/octet-stream", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException("Google Sheets не отдал CSV. Проверь, что таблица доступна по ссылке.");
        }

        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken);
        await using var file = File.Create(targetPath);
        await stream.CopyToAsync(file, cancellationToken);
        CleanupLegacyDownloads(spreadsheetId, $"-{gid}-*.csv", $"google-sheet-{spreadsheetId}-{gid}.csv");
        return targetPath;
    }

    public async Task<string> DownloadXlsxAsync(string url, CancellationToken cancellationToken, bool forceRefresh = false)
    {
        var spreadsheetId = ExtractSpreadsheetId(url);
        var exportUrl = $"https://docs.google.com/spreadsheets/d/{spreadsheetId}/export?format=xlsx";
        var targetPath = GetXlsxCachePath(spreadsheetId);
        if (!forceRefresh && TryUseCachedFile(targetPath))
        {
            CleanupLegacyDownloads(spreadsheetId, "-*.xlsx", $"google-sheet-{spreadsheetId}.xlsx");
            return targetPath;
        }

        using var response = await HttpClient.GetAsync(exportUrl, cancellationToken);
        response.EnsureSuccessStatusCode();
        var contentType = response.Content.Headers.ContentType?.MediaType ?? "";
        if (!contentType.Contains("spreadsheet", StringComparison.OrdinalIgnoreCase)
            && !contentType.Contains("excel", StringComparison.OrdinalIgnoreCase)
            && !contentType.Contains("application/octet-stream", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException("Google Sheets не отдал .xlsx. Проверь, что таблица доступна по ссылке.");
        }

        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken);
        await using var file = File.Create(targetPath);
        await stream.CopyToAsync(file, cancellationToken);
        CleanupLegacyDownloads(spreadsheetId, "-*.xlsx", $"google-sheet-{spreadsheetId}.xlsx");
        return targetPath;
    }

    public bool TryGetCachedXlsxPath(string url, out string path)
    {
        path = "";
        var spreadsheetId = ExtractSpreadsheetId(url);
        var candidate = GetXlsxCachePath(spreadsheetId);
        if (!TryUseCachedFile(candidate))
        {
            return false;
        }

        path = candidate;
        return true;
    }

    private static string GetXlsxCachePath(string spreadsheetId)
    {
        return Path.Combine(AppStorage.DataDirectory, $"google-sheet-{spreadsheetId}.xlsx");
    }

    private static bool TryUseCachedFile(string path)
    {
        if (!File.Exists(path))
        {
            return false;
        }

        return new FileInfo(path).Length > 0;
    }

    private static void CleanupLegacyDownloads(string spreadsheetId, string suffixPattern, string stableName)
    {
        var stablePrefix = $"google-sheet-{spreadsheetId}";
        var stableNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            stableName
        };

        foreach (var file in Directory.EnumerateFiles(AppStorage.DataDirectory, stablePrefix + suffixPattern))
        {
            var name = Path.GetFileName(file);
            if (stableNames.Contains(name))
            {
                continue;
            }

            try
            {
                File.Delete(file);
            }
            catch
            {
                // Cache cleanup is opportunistic; import should not fail because of a locked old file.
            }
        }
    }

    private static string ExtractSpreadsheetId(string url)
    {
        var match = SpreadsheetIdPattern.Match(url ?? "");
        if (!match.Success)
        {
            throw new InvalidOperationException("Не удалось распознать ссылку Google Sheets. Нужна ссылка вида https://docs.google.com/spreadsheets/d/.../edit?gid=...");
        }

        return match.Groups[1].Value;
    }

    private static string ExtractGid(string url)
    {
        var match = GidPattern.Match(url ?? "");
        return match.Success ? match.Groups[1].Value : "0";
    }
}
