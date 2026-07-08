using System.Text.Json;

namespace BitrixLeadImporter;

internal sealed class BitrixMetadataService
{
    private readonly BitrixClient _client;
    private readonly AppSettings _settings;

    public BitrixMetadataService(BitrixClient client, AppSettings settings)
    {
        _client = client;
        _settings = settings;
    }

    public async Task<IReadOnlyList<BitrixUser>> LoadUsersAsync(CancellationToken cancellationToken)
    {
        var users = new List<BitrixUser>();
        for (var start = 0; ; start += 50)
        {
            using var document = await _client.CallAsync("user.get", new
            {
                FILTER = new Dictionary<string, string> { ["ACTIVE"] = "true" },
                start
            }, cancellationToken);

            if (!document.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array)
            {
                break;
            }

            var pageCount = 0;
            foreach (var item in result.EnumerateArray())
            {
                var idText = item.TryGetProperty("ID", out var idElement) ? idElement.GetString() : "";
                var firstName = item.TryGetProperty("NAME", out var nameElement) ? nameElement.GetString() : "";
                var lastName = item.TryGetProperty("LAST_NAME", out var lastNameElement) ? lastNameElement.GetString() : "";
                var name = string.Join(" ", new[] { lastName, firstName }.Where(x => !string.IsNullOrWhiteSpace(x))).Trim();
                if (int.TryParse(idText, out var id) && !string.IsNullOrWhiteSpace(name))
                {
                    users.Add(new BitrixUser(id, name));
                }

                pageCount++;
            }

            if (pageCount < 50)
            {
                break;
            }
        }

        return users
            .GroupBy(x => x.Id)
            .Select(x => x.First())
            .OrderBy(x => x.Name)
            .ToArray();
    }

    public async Task<ResolvedCrmConfig> ResolveAsync(CancellationToken cancellationToken)
    {
        var warnings = new List<string>();
        var categoryId = await ResolveCategoryIdAsync(cancellationToken);
        var stageNames = await LoadStageNamesAsync(categoryId, cancellationToken);
        var stageId = ResolveStageId(stageNames, categoryId);
        var fields = await ResolveDealFieldsAsync(cancellationToken);

        foreach (var key in new[] { "Phone", "Email" })
        {
            if (!fields.ContainsKey(key))
            {
                warnings.Add($"CRM-поле для {key} не найдено по настройкам. Значение останется в COMMENTS и будет проверяться только через crm.duplicate.findbycomm.");
            }
        }

        return new ResolvedCrmConfig(categoryId, stageId, fields, stageNames, warnings);
    }

    private async Task<int> ResolveCategoryIdAsync(CancellationToken cancellationToken)
    {
        if (_settings.DealCategoryId is { } configured)
        {
            return configured;
        }

        using var document = await _client.CallAsync("crm.dealcategory.list", new { }, cancellationToken);
        if (!document.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array)
        {
            return 0;
        }

        foreach (var item in result.EnumerateArray())
        {
            var name = item.TryGetProperty("NAME", out var nameElement) ? nameElement.GetString() : "";
            var idText = item.TryGetProperty("ID", out var idElement) ? BitrixClient.GetString(idElement) : "";
            if (string.Equals(Normalize(name), Normalize(_settings.DealCategoryName), StringComparison.Ordinal)
                && int.TryParse(idText, out var id))
            {
                return id;
            }
        }

        return 0;
    }

    private async Task<IReadOnlyDictionary<string, string>> LoadStageNamesAsync(int categoryId, CancellationToken cancellationToken)
    {
        var entityId = categoryId > 0 ? $"DEAL_STAGE_{categoryId}" : "DEAL_STAGE";
        using var document = await _client.CallAsync("crm.status.list", new
        {
            filter = new Dictionary<string, string> { ["ENTITY_ID"] = entityId }
        }, cancellationToken);

        var stages = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (document.RootElement.TryGetProperty("result", out var result) && result.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in result.EnumerateArray())
            {
                var name = item.TryGetProperty("NAME", out var nameElement) ? nameElement.GetString() : "";
                var statusId = item.TryGetProperty("STATUS_ID", out var statusElement) ? statusElement.GetString() : "";
                if (!string.IsNullOrWhiteSpace(statusId))
                {
                    stages[statusId] = string.IsNullOrWhiteSpace(name) ? statusId : name;
                }
            }
        }

        return stages;
    }

    private string ResolveStageId(IReadOnlyDictionary<string, string> stageNames, int categoryId)
    {
        if (!string.IsNullOrWhiteSpace(_settings.DealStageId))
        {
            return _settings.DealStageId.Trim();
        }

        foreach (var pair in stageNames)
        {
            if (string.Equals(Normalize(pair.Value), Normalize(_settings.DealStageName), StringComparison.Ordinal))
            {
                return pair.Key;
            }
        }

        return categoryId > 0 ? $"C{categoryId}:NEW" : "NEW";
    }

    private async Task<IReadOnlyDictionary<string, CrmFieldInfo>> ResolveDealFieldsAsync(CancellationToken cancellationToken)
    {
        using var document = await _client.CallAsync("crm.deal.fields", new { }, cancellationToken);
        var availableFields = new Dictionary<string, JsonElement>(StringComparer.OrdinalIgnoreCase);
        if (document.RootElement.TryGetProperty("result", out var result) && result.ValueKind == JsonValueKind.Object)
        {
            foreach (var field in result.EnumerateObject())
            {
                availableFields[field.Name] = field.Value.Clone();
            }
        }

        var resolved = new Dictionary<string, CrmFieldInfo>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in _settings.DealFields)
        {
            var configuredCode = pair.Value.BitrixField?.Trim() ?? "";
            if (!string.IsNullOrWhiteSpace(configuredCode) && availableFields.ContainsKey(configuredCode))
            {
                resolved[pair.Key] = await BuildFieldInfoAsync(configuredCode, availableFields[configuredCode], cancellationToken);
                continue;
            }

            if (!string.IsNullOrWhiteSpace(configuredCode) && IsKnownWritableStandardDealField(configuredCode))
            {
                resolved[pair.Key] = new CrmFieldInfo(configuredCode, "string", new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase));
                continue;
            }

            if (string.Equals(pair.Key, "Region", StringComparison.OrdinalIgnoreCase))
            {
                var regionField = FindFieldByLabels(availableFields, ["Регион РФ", "Регионы РФ"]);
                if (!string.IsNullOrWhiteSpace(regionField))
                {
                    resolved[pair.Key] = await BuildFieldInfoAsync(regionField, availableFields[regionField], cancellationToken);
                    continue;
                }
            }

            var labels = pair.Value.Labels ?? [];
            var found = FindFieldByLabels(availableFields, labels);
            if (!string.IsNullOrWhiteSpace(found))
            {
                resolved[pair.Key] = await BuildFieldInfoAsync(found, availableFields[found], cancellationToken);
            }
        }

        return resolved;
    }

    private static string FindFieldByLabels(
        IReadOnlyDictionary<string, JsonElement> availableFields,
        IReadOnlyCollection<string> labels)
    {
        return availableFields.FirstOrDefault(field => FieldMatchesLabels(field.Value, labels)).Key ?? "";
    }

    private async Task<CrmFieldInfo> BuildFieldInfoAsync(
        string code,
        JsonElement fieldInfo,
        CancellationToken cancellationToken)
    {
        var type = fieldInfo.TryGetProperty("type", out var typeElement) ? BitrixClient.GetString(typeElement) : "";
        var items = ExtractEnumerationItems(fieldInfo);
        var iblockId = ExtractIblockId(fieldInfo);
        var iblockTypeId = "";
        if (items.Count == 0
            && iblockId > 0
            && string.Equals(type, "iblock_element", StringComparison.OrdinalIgnoreCase))
        {
            var loaded = await TryLoadIblockElementNamesAsync(iblockId, cancellationToken);
            items = loaded.Items;
            iblockTypeId = loaded.IblockTypeId;
        }

        return new CrmFieldInfo(code, type, items, iblockId, iblockTypeId);
    }

    private static IReadOnlyDictionary<string, string> ExtractEnumerationItems(JsonElement fieldInfo)
    {
        var items = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (!fieldInfo.TryGetProperty("items", out var itemsElement) || itemsElement.ValueKind != JsonValueKind.Array)
        {
            return items;
        }

        foreach (var item in itemsElement.EnumerateArray())
        {
            var id = item.TryGetProperty("ID", out var idElement) ? BitrixClient.GetString(idElement) : "";
            var value = item.TryGetProperty("VALUE", out var valueElement) ? BitrixClient.GetString(valueElement) : "";
            if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(value))
            {
                items[id] = value;
            }
        }

        return items;
    }

    private static int ExtractIblockId(JsonElement fieldInfo)
    {
        if (!fieldInfo.TryGetProperty("settings", out var settings)
            || settings.ValueKind != JsonValueKind.Object
            || !settings.TryGetProperty("IBLOCK_ID", out var iblockElement))
        {
            return 0;
        }

        return int.TryParse(BitrixClient.GetString(iblockElement), out var id) ? id : 0;
    }

    private async Task<(IReadOnlyDictionary<string, string> Items, string IblockTypeId)> TryLoadIblockElementNamesAsync(
        int iblockId,
        CancellationToken cancellationToken)
    {
        foreach (var iblockType in new[] { "lists", "bitrix_processes", "lists_socnet" })
        {
            try
            {
                var items = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                for (var start = 0; ; start += 50)
                {
                    using var document = await _client.CallAsync("lists.element.get", new
                    {
                        IBLOCK_TYPE_ID = iblockType,
                        IBLOCK_ID = iblockId.ToString(),
                        FILTER = new Dictionary<string, string>(),
                        start
                    }, cancellationToken);

                    if (!document.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array)
                    {
                        break;
                    }

                    var pageCount = 0;
                    foreach (var item in result.EnumerateArray())
                    {
                        pageCount++;
                        var id = item.TryGetProperty("ID", out var idElement) ? BitrixClient.GetString(idElement) : "";
                        var name = item.TryGetProperty("NAME", out var nameElement) ? BitrixClient.GetString(nameElement) : "";
                        if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(name))
                        {
                            items[id] = name;
                        }
                    }

                    if (pageCount < 50)
                    {
                        break;
                    }
                }

                if (items.Count > 0)
                {
                    return (items, iblockType);
                }
            }
            catch
            {
                // Some portals expose CRM fields but not the underlying list scope to a webhook.
            }
        }

        return (new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase), "");
    }

    private static bool FieldMatchesLabels(JsonElement fieldInfo, IReadOnlyCollection<string> labels)
    {
        if (labels.Count == 0)
        {
            return false;
        }

        var candidateLabels = new List<string>();
        foreach (var propertyName in new[] { "title", "formLabel", "listLabel", "filterLabel" })
        {
            if (fieldInfo.TryGetProperty(propertyName, out var labelElement))
            {
                var label = labelElement.GetString();
                if (!string.IsNullOrWhiteSpace(label))
                {
                    candidateLabels.Add(label);
                }
            }
        }

        return candidateLabels.Any(candidate => labels.Any(label => Normalize(candidate) == Normalize(label)));
    }

    private static bool IsKnownWritableStandardDealField(string code)
    {
        return new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "COMMENTS",
            "SOURCE_DESCRIPTION",
            "OPPORTUNITY"
        }.Contains(code);
    }

    private static string Normalize(string? value)
    {
        return XlsxLeadReader.NormalizeKey(value ?? "");
    }
}
