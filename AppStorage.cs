using System.Text.Json;
using System.Reflection;

namespace BitrixLeadImporter;

internal static class AppStorage
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true
    };

    public static string BaseDirectory => OperatingSystem.IsMacOS()
        ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "BitrixLeadImporter")
        : AppContext.BaseDirectory;
    public static string DataDirectory => Path.Combine(BaseDirectory, "data");
    public static string RuntimeSettingsPath => Path.Combine(DataDirectory, "settings.json");
    public static string DefaultSettingsPath => Path.Combine(BaseDirectory, "appsettings.json");
    public static string EnvPath => Path.Combine(BaseDirectory, ".env");
    public static string ImportLogPath => Path.Combine(DataDirectory, "import-log.json");
    public static string AppLogPath => Path.Combine(DataDirectory, "app.log");

    public static void EnsureInitialized()
    {
        Directory.CreateDirectory(DataDirectory);
    }

    public static AppSettings LoadSettings()
    {
        EnsureInitialized();
        var path = File.Exists(RuntimeSettingsPath) ? RuntimeSettingsPath : DefaultSettingsPath;
        var settingsJson = File.Exists(path)
            ? File.ReadAllText(path)
            : LoadEmbeddedText("appsettings.json");
        var settings = string.IsNullOrWhiteSpace(settingsJson)
            ? new AppSettings()
            : JsonSerializer.Deserialize<AppSettings>(settingsJson, JsonOptions) ?? new AppSettings();
        settings.ColumnAliases = MergeDefaults(settings.ColumnAliases, SettingsDefaults.BuildColumnAliases());
        settings.DealFields = MergeDefaults(settings.DealFields, SettingsDefaults.BuildDealFields());
        NormalizeLegacyCompanyRequisiteSettings(settings);
        NormalizeRegionSettings(settings);
        var webhook = LoadEnvValue("BITRIX_WEBHOOK");
        if (!string.IsNullOrWhiteSpace(webhook))
        {
            settings.BitrixWebhook = webhook;
        }

        var analyticsSpreadsheetId = LoadEnvValue("ANALYTICS_GOOGLE_SPREADSHEET_ID");
        if (!string.IsNullOrWhiteSpace(analyticsSpreadsheetId))
        {
            settings.AnalyticsGoogleSpreadsheetId = analyticsSpreadsheetId;
        }

        settings.GoogleServiceAccountJson = LoadEnvValue("GOOGLE_SERVICE_ACCOUNT_JSON");
        settings.GoogleServiceAccountJsonPath = LoadEnvValue("GOOGLE_SERVICE_ACCOUNT_JSON_PATH");
        if (string.IsNullOrWhiteSpace(settings.GoogleServiceAccountJsonPath))
        {
            var defaultGoogleCredentialPath = Path.Combine(BaseDirectory, "google-service-account.json");
            if (File.Exists(defaultGoogleCredentialPath))
            {
                settings.GoogleServiceAccountJsonPath = defaultGoogleCredentialPath;
            }
        }

        if (string.IsNullOrWhiteSpace(settings.GoogleServiceAccountJson)
            && string.IsNullOrWhiteSpace(settings.GoogleServiceAccountJsonPath))
        {
            settings.GoogleServiceAccountJson = LoadEmbeddedText("google-service-account.json");
        }
        return settings;
    }

    private static void NormalizeLegacyCompanyRequisiteSettings(AppSettings settings)
    {
        MoveLabels(settings.ColumnAliases, "Inn", "Ogrn", ["ОГРН", "ОГРНИП"]);
        MoveLabels(settings.DealFields, "Inn", "Ogrn", ["ОГРН", "ОГРНИП"]);
    }

    private static void NormalizeRegionSettings(AppSettings settings)
    {
        if (settings.DealFields.TryGetValue("Region", out var region)
            && SettingsDefaults.BuildDealFields().TryGetValue("Region", out var defaultRegion)
            && !string.IsNullOrWhiteSpace(defaultRegion.BitrixField))
        {
            region.BitrixField = defaultRegion.BitrixField;
        }
    }

    private static void MoveLabels(
        Dictionary<string, string[]> labelsByField,
        string fromField,
        string toField,
        string[] labels)
    {
        if (!labelsByField.TryGetValue(toField, out var target))
        {
            target = [];
        }

        labelsByField[toField] = target
            .Concat(labels)
            .Where(value => !string.IsNullOrWhiteSpace(value))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();

        if (!labelsByField.TryGetValue(fromField, out var source))
        {
            return;
        }

        labelsByField[fromField] = source
            .Where(value => !labels.Contains(value, StringComparer.OrdinalIgnoreCase))
            .ToArray();
    }

    private static void MoveLabels(
        Dictionary<string, CrmFieldMapping> fields,
        string fromField,
        string toField,
        string[] labels)
    {
        if (!fields.TryGetValue(toField, out var target))
        {
            target = new CrmFieldMapping();
            fields[toField] = target;
        }

        target.Labels = (target.Labels ?? [])
            .Concat(labels)
            .Where(value => !string.IsNullOrWhiteSpace(value))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();

        if (!fields.TryGetValue(fromField, out var source))
        {
            return;
        }

        source.Labels = (source.Labels ?? [])
            .Where(value => !labels.Contains(value, StringComparer.OrdinalIgnoreCase))
            .ToArray();
    }

    private static Dictionary<string, string[]> MergeDefaults(
        Dictionary<string, string[]>? configured,
        Dictionary<string, string[]> defaults)
    {
        var result = configured is null
            ? new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase)
            : new Dictionary<string, string[]>(configured, StringComparer.OrdinalIgnoreCase);

        foreach (var pair in defaults)
        {
            if (!result.TryGetValue(pair.Key, out var existing) || existing.Length == 0)
            {
                result[pair.Key] = pair.Value;
                continue;
            }

            result[pair.Key] = existing
                .Concat(pair.Value)
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
        }

        return result;
    }

    private static Dictionary<string, CrmFieldMapping> MergeDefaults(
        Dictionary<string, CrmFieldMapping>? configured,
        Dictionary<string, CrmFieldMapping> defaults)
    {
        var result = configured is null
            ? new Dictionary<string, CrmFieldMapping>(StringComparer.OrdinalIgnoreCase)
            : new Dictionary<string, CrmFieldMapping>(configured, StringComparer.OrdinalIgnoreCase);

        foreach (var pair in defaults)
        {
            if (!result.TryGetValue(pair.Key, out var existing))
            {
                result[pair.Key] = pair.Value;
                continue;
            }

            if (string.IsNullOrWhiteSpace(existing.BitrixField))
            {
                existing.BitrixField = pair.Value.BitrixField;
            }

            existing.Labels = (existing.Labels ?? [])
                .Concat(pair.Value.Labels ?? [])
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
        }

        return result;
    }

    public static void SaveSettings(AppSettings settings)
    {
        EnsureInitialized();
        var settingsToPersist = JsonSerializer.Deserialize<AppSettings>(
            JsonSerializer.Serialize(settings, JsonOptions),
            JsonOptions) ?? new AppSettings();
        settingsToPersist.BitrixWebhook = "";
        settingsToPersist.GoogleServiceAccountJson = "";
        settingsToPersist.GoogleServiceAccountJsonPath = "";
        File.WriteAllText(RuntimeSettingsPath, JsonSerializer.Serialize(settingsToPersist, JsonOptions));
    }

    public static void AppendImportLog(ImportLogEntry entry)
    {
        EnsureInitialized();
        var entries = new List<ImportLogEntry>();
        if (File.Exists(ImportLogPath))
        {
            entries = JsonSerializer.Deserialize<List<ImportLogEntry>>(File.ReadAllText(ImportLogPath), JsonOptions) ?? [];
        }

        entries.Add(entry);
        File.WriteAllText(ImportLogPath, JsonSerializer.Serialize(entries, JsonOptions));
    }

    public static void AppendAppLog(string message)
    {
        EnsureInitialized();
        File.AppendAllText(AppLogPath, $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] {message}{Environment.NewLine}");
    }

    private static string LoadEnvValue(string key)
    {
        var envText = File.Exists(EnvPath)
            ? File.ReadAllText(EnvPath)
            : LoadEmbeddedText(".env") is { Length: > 0 } dottedEnv
                ? dottedEnv
                : LoadEmbeddedText("env");

        if (string.IsNullOrWhiteSpace(envText))
        {
            return "";
        }

        foreach (var rawLine in envText.Split(['\r', '\n'], StringSplitOptions.RemoveEmptyEntries))
        {
            var line = rawLine.Trim();
            if (line.Length == 0 || line.StartsWith('#'))
            {
                continue;
            }

            var separatorIndex = line.IndexOf('=');
            if (separatorIndex <= 0)
            {
                continue;
            }

            var name = line[..separatorIndex].Trim();
            if (!string.Equals(name, key, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            return line[(separatorIndex + 1)..].Trim().Trim('"');
        }

        return "";
    }

    private static string LoadEmbeddedText(string resourceSuffix)
    {
        var assembly = Assembly.GetExecutingAssembly();
        var resourceName = assembly.GetManifestResourceNames()
            .FirstOrDefault(name => name.EndsWith(resourceSuffix, StringComparison.OrdinalIgnoreCase));
        if (string.IsNullOrWhiteSpace(resourceName))
        {
            return "";
        }

        using var stream = assembly.GetManifestResourceStream(resourceName);
        if (stream is null)
        {
            return "";
        }

        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }
}
