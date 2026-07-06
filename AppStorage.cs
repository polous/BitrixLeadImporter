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
        settings.ColumnAliases ??= SettingsDefaults.BuildColumnAliases();
        settings.DealFields ??= SettingsDefaults.BuildDealFields();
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
