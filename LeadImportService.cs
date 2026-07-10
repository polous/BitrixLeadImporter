using System.Globalization;
using System.Text;
using System.Text.Json;

namespace BitrixLeadImporter;

internal sealed record CleanupDuplicateResult(int GroupsFound, int DuplicatesFound, int DeletedCount, int ErrorCount);

internal sealed record CleanupDuplicatePlan(int GroupsFound, IReadOnlyList<CleanupDuplicatePlanItem> Items)
{
    public int DuplicatesFound => Items.Count;
}

internal sealed record CleanupDuplicatePlanItem(
    string RemovedDealId,
    string RemovedDealTitle,
    DateTime RemovedCreatedAt,
    string RemovedStageName,
    string KeptDealId,
    string KeptDealTitle,
    DateTime KeptCreatedAt,
    string KeptStageName);

internal sealed class LeadImportService
{
    private readonly BitrixClient _client;
    private readonly AppSettings _settings;
    private readonly ResolvedCrmConfig _crmConfig;
    private readonly Dictionary<string, string> _companyRequisitePresetIds = new(StringComparer.OrdinalIgnoreCase);

    public LeadImportService(BitrixClient client, AppSettings settings, ResolvedCrmConfig crmConfig)
    {
        _client = client;
        _settings = settings;
        _crmConfig = crmConfig;
    }

    public async Task CheckBitrixDuplicatesAsync(
        IReadOnlyList<LeadRow> rows,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        await LogPipelineSummaryAsync(progress, cancellationToken);

        var candidates = rows
            .Where(x => x.Status == ImportStatus.Ready || x.Status == ImportStatus.Pending || x.Status == ImportStatus.Created)
            .ToArray();

        if (candidates.Length == 0)
        {
            return;
        }

        await MarkKnownCreatedDealsAsDuplicatesAsync(candidates, progress, cancellationToken);

        var commandOwners = new Dictionary<string, DuplicateProbe>(StringComparer.OrdinalIgnoreCase);
        var commands = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var commandIndex = 0;

        foreach (var row in candidates.Where(x => x.Status != ImportStatus.DuplicateInBitrix))
        {
            AddDuplicateCommands(row, commands, commandOwners, ref commandIndex);
            if (commands.Count >= Math.Max(1, _settings.BatchSize))
            {
                await RunDuplicateBatchAsync(commands, commandOwners, progress, cancellationToken);
                commands.Clear();
                commandOwners.Clear();
            }
        }

        if (commands.Count > 0)
        {
            await RunDuplicateBatchAsync(commands, commandOwners, progress, cancellationToken);
        }

        foreach (var row in candidates.Where(x => x.Status == ImportStatus.Pending))
        {
            row.Status = ImportStatus.Ready;
        }
    }

    public async Task<IReadOnlyList<string>> CreateDealsAsync(
        IReadOnlyList<LeadRow> rows,
        BitrixUser manager,
        string excelFile,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        var readyRows = rows.Where(x => x.Status == ImportStatus.Ready).ToArray();
        var createdDealIds = new List<string>();
        var companyCache = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var commandOwners = new Dictionary<string, LeadRow>(StringComparer.OrdinalIgnoreCase);
        var commands = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var commandIndex = 0;

        foreach (var row in readyRows)
        {
            var companyId = await ResolveOrCreateCompanyAsync(row, manager, companyCache, progress, cancellationToken);
            var key = $"deal_{++commandIndex}";
            commandOwners[key] = row;
            commands[key] = BitrixClient.BuildCommand("crm.deal.add", BuildDealCreateParameters(row, manager, companyId));

            if (commands.Count >= Math.Max(1, _settings.BatchSize))
            {
                createdDealIds.AddRange(await RunCreateBatchAsync(commands, commandOwners, manager, progress, cancellationToken));
                commands.Clear();
                commandOwners.Clear();
            }
        }

        if (commands.Count > 0)
        {
            createdDealIds.AddRange(await RunCreateBatchAsync(commands, commandOwners, manager, progress, cancellationToken));
        }

        AppStorage.AppendImportLog(new ImportLogEntry
        {
            ImportedAt = DateTime.UtcNow.ToString("O"),
            ExcelFile = Path.GetFileName(excelFile),
            ManagerName = manager.Name,
            ManagerId = manager.Id,
            TotalRows = rows.Count,
            CreatedRows = createdDealIds.Count,
            SkippedRows = rows.Count(x => x.Status != ImportStatus.Created),
            DealIds = createdDealIds
        });

        return createdDealIds;
    }

    public async Task<CleanupDuplicateResult> CleanupDuplicateDealsAsync(
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        var plan = await BuildDuplicateCleanupPlanAsync(progress, cancellationToken);
        return await ExecuteDuplicateCleanupPlanAsync(plan, progress, cancellationToken);
    }

    public async Task<CleanupDuplicatePlan> BuildDuplicateCleanupPlanAsync(
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        progress?.Report("Загружаю сделки выбранной воронки для поиска дублей...");
        var deals = await LoadCleanupDealsAsync(cancellationToken);
        progress?.Report($"Сделок загружено: {deals.Count}.");

        var components = BuildDuplicateComponents(deals);
        if (components.Count == 0)
        {
            progress?.Report("Дубли в выбранной воронке не найдены.");
            return new CleanupDuplicatePlan(0, []);
        }

        var planItems = new Dictionary<string, CleanupDuplicatePlanItem>(StringComparer.OrdinalIgnoreCase);
        foreach (var component in components)
        {
            var keep = component
                .OrderByDescending(deal => GetCleanupStageRank(deal.StageName))
                .ThenBy(deal => deal.CreatedAt == DateTime.MinValue ? DateTime.MaxValue : deal.CreatedAt)
                .ThenBy(deal => ParseInt(deal.Id))
                .First();

            progress?.Report($"Группа дублей ({component.Count}): оставляю #{keep.Id} \"{keep.Title}\" [{keep.StageName}], создана {FormatCleanupDate(keep.CreatedAt)}.");
            foreach (var duplicate in component.Where(deal => !string.Equals(deal.Id, keep.Id, StringComparison.OrdinalIgnoreCase)))
            {
                planItems[duplicate.Id] = new CleanupDuplicatePlanItem(
                    duplicate.Id,
                    duplicate.Title,
                    duplicate.CreatedAt,
                    duplicate.StageName,
                    keep.Id,
                    keep.Title,
                    keep.CreatedAt,
                    keep.StageName);
                progress?.Report($"  К удалению: #{duplicate.Id} \"{duplicate.Title}\" [{duplicate.StageName}], создана {FormatCleanupDate(duplicate.CreatedAt)}.");
            }
        }

        if (planItems.Count == 0)
        {
            progress?.Report("После выбора приоритетных карточек удалять нечего.");
            return new CleanupDuplicatePlan(components.Count, []);
        }

        return new CleanupDuplicatePlan(components.Count, planItems.Values.ToArray());
    }

    public async Task<CleanupDuplicateResult> ExecuteDuplicateCleanupPlanAsync(
        CleanupDuplicatePlan plan,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        if (plan.Items.Count == 0)
        {
            return new CleanupDuplicateResult(plan.GroupsFound, 0, 0, 0);
        }

        var deleted = 0;
        var errors = 0;
        foreach (var batch in plan.Items.Chunk(Math.Max(1, _settings.BatchSize)))
        {
            var commands = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var owners = new Dictionary<string, CleanupDuplicatePlanItem>(StringComparer.OrdinalIgnoreCase);
            var index = 0;
            foreach (var item in batch)
            {
                var key = $"delete_{++index}";
                owners[key] = item;
                commands[key] = BitrixClient.BuildCommand("crm.deal.delete", new Dictionary<string, string> { ["id"] = item.RemovedDealId });
            }

            progress?.Report($"Удаляю дубли: {commands.Count} запросов...");
            using var document = await _client.BatchAsync(commands, cancellationToken);
            var result = document.RootElement.GetProperty("result");
            if (result.TryGetProperty("result", out var resultMap) && resultMap.ValueKind == JsonValueKind.Object)
            {
                foreach (var item in resultMap.EnumerateObject())
                {
                    if (!owners.TryGetValue(item.Name, out var deal))
                    {
                        continue;
                    }

                    if (IsSuccessfulUpdateResult(item.Value))
                    {
                        deleted++;
                        progress?.Report($"Удалено: #{deal.RemovedDealId} \"{deal.RemovedDealTitle}\".");
                    }
                    else
                    {
                        errors++;
                        progress?.Report($"Не подтверждено удаление: #{deal.RemovedDealId} \"{deal.RemovedDealTitle}\": {item.Value}");
                    }
                }
            }

            if (result.TryGetProperty("result_error", out var errorMap) && errorMap.ValueKind == JsonValueKind.Object)
            {
                foreach (var item in errorMap.EnumerateObject())
                {
                    if (!owners.TryGetValue(item.Name, out var deal))
                    {
                        continue;
                    }

                    errors++;
                    progress?.Report($"Ошибка удаления: #{deal.RemovedDealId} \"{deal.RemovedDealTitle}\": {item.Value}");
                }
            }
        }

        return new CleanupDuplicateResult(plan.GroupsFound, plan.Items.Count, deleted, errors);
    }

    private async Task<IReadOnlyList<CleanupDeal>> LoadCleanupDealsAsync(CancellationToken cancellationToken)
    {
        var select = new List<string> { "ID", "TITLE", "STAGE_ID", "CATEGORY_ID", "DATE_CREATE", "DATE_MODIFY" };
        if (_crmConfig.FieldCodes.TryGetValue("Phone", out var phoneField) && !string.IsNullOrWhiteSpace(phoneField))
        {
            select.Add(phoneField);
        }

        if (_crmConfig.FieldCodes.TryGetValue("Email", out var emailField) && !string.IsNullOrWhiteSpace(emailField))
        {
            select.Add(emailField);
        }

        var deals = new List<CleanupDeal>();
        for (var start = 0; ; start += 50)
        {
            using var document = await _client.CallAsync("crm.deal.list", new
            {
                order = new Dictionary<string, string> { ["ID"] = "ASC" },
                filter = new Dictionary<string, object?> { ["CATEGORY_ID"] = _crmConfig.CategoryId },
                select = select.ToArray(),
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
                var id = GetProperty(item, "ID", "id");
                if (string.IsNullOrWhiteSpace(id))
                {
                    continue;
                }

                var title = GetProperty(item, "TITLE", "title");
                var stageId = GetProperty(item, "STAGE_ID", "stageId");
                var phone = _crmConfig.FieldCodes.TryGetValue("Phone", out var mappedPhone) ? GetProperty(item, mappedPhone) : "";
                var email = _crmConfig.FieldCodes.TryGetValue("Email", out var mappedEmail) ? GetProperty(item, mappedEmail) : "";
                deals.Add(new CleanupDeal(
                    id,
                    title,
                    stageId,
                    GetStageName(stageId),
                    ParseDate(GetProperty(item, "DATE_CREATE", "dateCreate")),
                    ParseDate(GetProperty(item, "DATE_MODIFY", "dateModify")),
                    BuildCleanupKeys(title, phone, email)));
            }

            if (pageCount < 50)
            {
                break;
            }
        }

        return deals;
    }

    private static IReadOnlyList<IReadOnlyList<CleanupDeal>> BuildDuplicateComponents(IReadOnlyList<CleanupDeal> deals)
    {
        var byKey = new Dictionary<string, List<CleanupDeal>>(StringComparer.OrdinalIgnoreCase);
        foreach (var deal in deals)
        {
            foreach (var key in deal.Keys)
            {
                if (!byKey.TryGetValue(key, out var list))
                {
                    list = [];
                    byKey[key] = list;
                }

                list.Add(deal);
            }
        }

        var duplicateEdges = byKey.Values
            .Where(list => list.Select(deal => deal.Id).Distinct(StringComparer.OrdinalIgnoreCase).Count() > 1)
            .ToArray();
        if (duplicateEdges.Length == 0)
        {
            return [];
        }

        var byId = deals.ToDictionary(deal => deal.Id, StringComparer.OrdinalIgnoreCase);
        var neighbors = deals.ToDictionary(deal => deal.Id, _ => new HashSet<string>(StringComparer.OrdinalIgnoreCase), StringComparer.OrdinalIgnoreCase);
        foreach (var edge in duplicateEdges)
        {
            var ids = edge.Select(deal => deal.Id).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            for (var index = 1; index < ids.Length; index++)
            {
                neighbors[ids[0]].Add(ids[index]);
                neighbors[ids[index]].Add(ids[0]);
            }
        }

        var components = new List<IReadOnlyList<CleanupDeal>>();
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var deal in deals)
        {
            if (!visited.Add(deal.Id))
            {
                continue;
            }

            var stack = new Stack<string>();
            var componentIds = new List<string>();
            stack.Push(deal.Id);
            while (stack.Count > 0)
            {
                var id = stack.Pop();
                componentIds.Add(id);
                foreach (var next in neighbors[id])
                {
                    if (visited.Add(next))
                    {
                        stack.Push(next);
                    }
                }
            }

            if (componentIds.Count > 1)
            {
                components.Add(componentIds.Select(id => byId[id]).ToArray());
            }
        }

        return components;
    }

    private static IReadOnlyList<string> BuildCleanupKeys(string title, string phone, string email)
    {
        var keys = new List<string>();
        keys.AddRange(LeadNormalizer.ExtractPhones(phone).Select(value => "phone:" + value));
        keys.AddRange(LeadNormalizer.ExtractEmails(email).Select(value => "email:" + value.ToLowerInvariant()));

        var companyNeedle = BuildCompanyTitleNeedle(title);
        if (!string.IsNullOrWhiteSpace(companyNeedle))
        {
            keys.Add("company:" + companyNeedle);
        }

        return keys.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    }

    private static int GetCleanupStageRank(string stageName)
    {
        var value = XlsxLeadReader.NormalizeKey(stageName);
        if (value.Contains("передано", StringComparison.Ordinal) && (value.Contains("1с", StringComparison.Ordinal) || value.Contains("1c", StringComparison.Ordinal)))
        {
            return 4;
        }

        if (value.Contains("кп", StringComparison.Ordinal) && value.Contains("отправ", StringComparison.Ordinal))
        {
            return 3;
        }

        if (value.Contains("квалифиц", StringComparison.Ordinal))
        {
            return 2;
        }

        if (value.Contains("лид", StringComparison.Ordinal))
        {
            return 1;
        }

        if (value.Contains("отказ", StringComparison.Ordinal))
        {
            return 0;
        }

        return -1;
    }

    private static string FormatCleanupDate(DateTime value)
    {
        return value == DateTime.MinValue ? "не определена" : value.ToString("dd.MM.yyyy HH:mm", CultureInfo.InvariantCulture);
    }

    private static DateTime ParseDate(string value)
    {
        return DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out var parsed)
            ? parsed
            : DateTime.MinValue;
    }

    private static int ParseInt(string value)
    {
        return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed) ? parsed : 0;
    }

    private async Task LogPipelineSummaryAsync(IProgress<string>? progress, CancellationToken cancellationToken)
    {
        progress?.Report("Считаю сделки в выбранной воронке...");
        var stageCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var total = 0;

        for (var start = 0; ; start += 50)
        {
            using var document = await _client.CallAsync("crm.deal.list", new
            {
                filter = new Dictionary<string, object?> { ["CATEGORY_ID"] = _crmConfig.CategoryId },
                select = new[] { "ID", "STAGE_ID" },
                start
            }, cancellationToken);

            if (!document.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array)
            {
                break;
            }

            var pageCount = 0;
            foreach (var item in result.EnumerateArray())
            {
                var stageId = item.TryGetProperty("STAGE_ID", out var stageElement)
                    ? BitrixClient.GetString(stageElement)
                    : "без этапа";
                if (string.IsNullOrWhiteSpace(stageId))
                {
                    stageId = "без этапа";
                }

                stageCounts[stageId] = stageCounts.TryGetValue(stageId, out var count) ? count + 1 : 1;
                total++;
                pageCount++;
            }

            if (pageCount < 50)
            {
                break;
            }
        }

        progress?.Report($"Сделок в воронке: {total}");
        foreach (var pair in stageCounts.OrderBy(x => GetStageName(x.Key)))
        {
            progress?.Report($"  {GetStageName(pair.Key)} ({pair.Key}): {pair.Value}");
        }
    }

    private async Task MarkKnownCreatedDealsAsDuplicatesAsync(
        IReadOnlyList<LeadRow> candidates,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        foreach (var row in candidates.Where(x => x.Status == ImportStatus.Created && !string.IsNullOrWhiteSpace(x.BitrixDealId)))
        {
            var probe = BuildKnownDealProbe(row);
            var duplicates = await FetchDealsByIdsAsync([row.BitrixDealId], probe, "создано текущим импортом", cancellationToken);
            var selectedCategoryDuplicates = duplicates.Where(IsSelectedCategoryDeal).ToArray();
            if (selectedCategoryDuplicates.Length == 0)
            {
                progress?.Report($"Созданная ранее сделка #{row.BitrixDealId} для строки {row.RowNumber} не найдена в выбранной воронке; дублем не считаю.");
                continue;
            }

            row.Status = ImportStatus.DuplicateInBitrix;
            var summary = BuildDuplicateSummary(selectedCategoryDuplicates, probe);
            row.StatusDetails = summary;

            foreach (var duplicate in selectedCategoryDuplicates)
            {
                progress?.Report($"Дубль, строка {row.RowNumber}: {FormatDuplicateDetails(duplicate)}");
            }
        }
    }

    private static DuplicateProbe BuildKnownDealProbe(LeadRow row)
    {
        var phone = LeadNormalizer.ExtractPhones(row.Phone).FirstOrDefault();
        if (!string.IsNullOrWhiteSpace(phone))
        {
            return new DuplicateProbe(row, "Телефон", phone, DuplicateProbeKind.DealList);
        }

        var email = LeadNormalizer.ExtractEmails(row.Email).FirstOrDefault();
        if (!string.IsNullOrWhiteSpace(email))
        {
            return new DuplicateProbe(row, "Email", email, DuplicateProbeKind.DealList);
        }

        return new DuplicateProbe(row, "Bitrix ID", row.BitrixDealId, DuplicateProbeKind.DealList);
    }

    private void AddDuplicateCommands(
        LeadRow row,
        Dictionary<string, string> commands,
        Dictionary<string, DuplicateProbe> commandOwners,
        ref int commandIndex)
    {
        var phones = LeadNormalizer.ExtractPhones(row.Phone);
        var emails = LeadNormalizer.ExtractEmails(row.Email);

        if (_settings.CheckStandardCommunications)
        {
            foreach (var phone in phones.Take(2))
            {
                AddCommand($"dup_phone_{++commandIndex}", "crm.duplicate.findbycomm", new Dictionary<string, string>
                {
                    ["type"] = "PHONE",
                    ["values[]"] = phone
                }, new DuplicateProbe(row, "Телефон", phone, DuplicateProbeKind.Communication));
            }

            foreach (var email in emails.Take(2))
            {
                AddCommand($"dup_email_{++commandIndex}", "crm.duplicate.findbycomm", new Dictionary<string, string>
                {
                    ["type"] = "EMAIL",
                    ["values[]"] = email
                }, new DuplicateProbe(row, "Email", email, DuplicateProbeKind.Communication));
            }
        }

        if (_crmConfig.FieldCodes.TryGetValue("Phone", out var phoneField))
        {
            foreach (var phone in phones.Take(2))
            {
                var needle = phone.Length > 10 ? phone[^10..] : phone;
                AddCommand($"deal_phone_{++commandIndex}", "crm.deal.list", new Dictionary<string, string>
                {
                    [$"filter[%{phoneField}]"] = needle,
                    ["filter[CATEGORY_ID]"] = _crmConfig.CategoryId.ToString(),
                    ["select[0]"] = "ID",
                    ["select[1]"] = "TITLE",
                    ["select[2]"] = "STAGE_ID",
                    ["select[3]"] = "CATEGORY_ID"
                }, new DuplicateProbe(row, "Телефон", phone, DuplicateProbeKind.DealList));
            }
        }

        if (_crmConfig.FieldCodes.TryGetValue("Email", out var emailField))
        {
            foreach (var email in emails.Take(2))
            {
                AddCommand($"deal_email_{++commandIndex}", "crm.deal.list", new Dictionary<string, string>
                {
                    [$"filter[={emailField}]"] = email,
                    ["filter[CATEGORY_ID]"] = _crmConfig.CategoryId.ToString(),
                    ["select[0]"] = "ID",
                    ["select[1]"] = "TITLE",
                    ["select[2]"] = "STAGE_ID",
                    ["select[3]"] = "CATEGORY_ID"
                }, new DuplicateProbe(row, "Email", email, DuplicateProbeKind.DealList));
            }
        }

        var companyNeedle = BuildCompanyTitleNeedle(row.CompanyName);
        if (!string.IsNullOrWhiteSpace(companyNeedle))
        {
            AddCommand($"deal_company_{++commandIndex}", "crm.deal.list", new Dictionary<string, string>
            {
                ["filter[%TITLE]"] = companyNeedle,
                ["filter[CATEGORY_ID]"] = _crmConfig.CategoryId.ToString(),
                ["select[0]"] = "ID",
                ["select[1]"] = "TITLE",
                ["select[2]"] = "STAGE_ID",
                ["select[3]"] = "CATEGORY_ID"
            }, new DuplicateProbe(row, "Компания", companyNeedle, DuplicateProbeKind.DealList));
        }

        if (row.Status != ImportStatus.Created && !commands.Any(x => ReferenceEquals(commandOwners[x.Key].Row, row)))
        {
            row.Status = ImportStatus.Ready;
        }

        void AddCommand(string key, string method, Dictionary<string, string> parameters, DuplicateProbe probe)
        {
            commands[key] = BitrixClient.BuildCommand(method, parameters);
            commandOwners[key] = probe;
        }
    }

    private static string BuildCompanyTitleNeedle(string companyName)
    {
        if (string.IsNullOrWhiteSpace(companyName))
        {
            return "";
        }

        var normalized = XlsxLeadReader.NormalizeKey(companyName);
        var legalForms = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "ооо",
            "оао",
            "ао",
            "зао",
            "пао",
            "ип",
            "общество",
            "ограниченной",
            "ответственностью",
            "индивидуальный",
            "предприниматель"
        };

        var words = normalized
            .Split(' ', StringSplitOptions.RemoveEmptyEntries)
            .Where(word => !legalForms.Contains(word))
            .ToArray();
        var needle = string.Join(' ', words).Trim();
        if (needle.Length >= 4)
        {
            return needle;
        }

        var longestWord = words.OrderByDescending(word => word.Length).FirstOrDefault() ?? "";
        return longestWord.Length >= 4 ? longestWord : "";
    }

    private async Task RunDuplicateBatchAsync(
        Dictionary<string, string> commands,
        Dictionary<string, DuplicateProbe> commandOwners,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        progress?.Report($"Проверяю дубли в Bitrix: {commands.Count} запросов...");
        using var document = await _client.BatchAsync(commands, cancellationToken);
        var result = document.RootElement.GetProperty("result");
        var resultMap = result.TryGetProperty("result", out var resultElement) && resultElement.ValueKind == JsonValueKind.Object
            ? resultElement
            : default;

        if (resultMap.ValueKind != JsonValueKind.Object)
        {
            return;
        }

        foreach (var item in resultMap.EnumerateObject())
        {
            if (!commandOwners.TryGetValue(item.Name, out var probe))
            {
                continue;
            }

            if (HasDuplicateResult(item.Value))
            {
                var duplicates = await ResolveDuplicateDetailsAsync(item.Value, probe, cancellationToken);
                if (duplicates.All(x => !IsSelectedCategoryDeal(x)))
                {
                    foreach (var duplicate in duplicates)
                    {
                        progress?.Report($"Найдено совпадение, но это не дубль для выбранной воронки, строка {probe.Row.RowNumber}: {FormatDuplicateDetails(duplicate)}");
                    }

                    var info = $"Совпадение по {probe.FieldLabel}={probe.Value} найдено в контакте/компании, но сделки в выбранной воронке нет; это не дубль.";
                    if (probe.Row.Status == ImportStatus.Ready)
                    {
                        probe.Row.Status = ImportStatus.Pending;
                    }

                    probe.Row.StatusDetails = string.IsNullOrWhiteSpace(probe.Row.StatusDetails)
                        ? info
                        : probe.Row.StatusDetails.Contains(info, StringComparison.OrdinalIgnoreCase)
                            ? probe.Row.StatusDetails
                            : $"{probe.Row.StatusDetails}; {info}";
                    continue;
                }

                probe.Row.Status = ImportStatus.DuplicateInBitrix;
                var summary = BuildDuplicateSummary(duplicates, probe);
                probe.Row.StatusDetails = string.IsNullOrWhiteSpace(probe.Row.StatusDetails)
                    ? summary
                    : probe.Row.StatusDetails.Contains(summary, StringComparison.OrdinalIgnoreCase)
                        ? probe.Row.StatusDetails
                        : $"{probe.Row.StatusDetails}; {summary}";

                foreach (var duplicate in duplicates)
                {
                    progress?.Report($"Дубль, строка {probe.Row.RowNumber}: {FormatDuplicateDetails(duplicate)}");
                }
            }
            else if (probe.Row.Status == ImportStatus.Ready)
            {
                probe.Row.Status = ImportStatus.Pending;
            }
        }
    }

    private async Task<IReadOnlyList<DuplicateInfo>> ResolveDuplicateDetailsAsync(
        JsonElement value,
        DuplicateProbe probe,
        CancellationToken cancellationToken)
    {
        if (probe.Kind == DuplicateProbeKind.DealList)
        {
            return ParseDealList(value, probe, "");
        }

        var result = new List<DuplicateInfo>();
        var dealIds = ExtractEntityIds(value, "DEAL");
        if (dealIds.Count > 0)
        {
            result.AddRange(await FetchDealsByIdsAsync(dealIds, probe, "прямое совпадение сделки", cancellationToken));
        }

        foreach (var contactId in ExtractEntityIds(value, "CONTACT").Take(5))
        {
            result.AddRange(await FetchDealsByLinkedEntityAsync("CONTACT_ID", contactId, probe, $"контакт #{contactId}", cancellationToken));
        }

        foreach (var companyId in ExtractEntityIds(value, "COMPANY").Take(5))
        {
            result.AddRange(await FetchDealsByLinkedEntityAsync("COMPANY_ID", companyId, probe, $"компания #{companyId}", cancellationToken));
        }

        if (result.Count == 0)
        {
            foreach (var contactId in ExtractEntityIds(value, "CONTACT").Take(5))
            {
                result.Add(await FetchContactDuplicateInfoAsync(contactId, probe, cancellationToken));
            }

            foreach (var companyId in ExtractEntityIds(value, "COMPANY").Take(5))
            {
                result.Add(await FetchCompanyDuplicateInfoAsync(companyId, probe, cancellationToken));
            }
        }

        if (result.Count == 0)
        {
            result.Add(new DuplicateInfo(
                probe.FieldLabel,
                probe.Value,
                "",
                "",
                "",
                "",
                "Bitrix нашел совпадение по коммуникации, но связанную сделку в этой воронке не вернул"));
        }

        return result
            .GroupBy(x => $"{x.DealId}|{x.DealCategoryId}|{x.FieldLabel}|{x.Value}|{x.EntityNote}", StringComparer.OrdinalIgnoreCase)
            .Select(x => x.First())
            .ToArray();
    }

    private async Task<DuplicateInfo> FetchContactDuplicateInfoAsync(
        string contactId,
        DuplicateProbe probe,
        CancellationToken cancellationToken)
    {
        try
        {
            using var document = await _client.CallAsync("crm.contact.get", new { id = contactId }, cancellationToken);
            var result = document.RootElement.TryGetProperty("result", out var resultElement) ? resultElement : default;
            var lastName = result.ValueKind == JsonValueKind.Object ? GetProperty(result, "LAST_NAME", "lastName") : "";
            var name = result.ValueKind == JsonValueKind.Object ? GetProperty(result, "NAME", "name") : "";
            var secondName = result.ValueKind == JsonValueKind.Object ? GetProperty(result, "SECOND_NAME", "secondName") : "";
            var fullName = string.Join(" ", new[] { lastName, name, secondName }.Where(x => !string.IsNullOrWhiteSpace(x))).Trim();
            var note = string.IsNullOrWhiteSpace(fullName)
                ? $"контакт #{contactId}; связанных сделок в выбранной воронке нет"
                : $"контакт #{contactId} \"{fullName}\"; связанных сделок в выбранной воронке нет";

            return new DuplicateInfo(probe.FieldLabel, probe.Value, "", "", "", "", "", note);
        }
        catch
        {
            return new DuplicateInfo(probe.FieldLabel, probe.Value, "", "", "", "", $"контакт #{contactId}; связанных сделок в выбранной воронке нет");
        }
    }

    private async Task<DuplicateInfo> FetchCompanyDuplicateInfoAsync(
        string companyId,
        DuplicateProbe probe,
        CancellationToken cancellationToken)
    {
        try
        {
            using var document = await _client.CallAsync("crm.company.get", new { id = companyId }, cancellationToken);
            var result = document.RootElement.TryGetProperty("result", out var resultElement) ? resultElement : default;
            var title = result.ValueKind == JsonValueKind.Object ? GetProperty(result, "TITLE", "title") : "";
            var note = string.IsNullOrWhiteSpace(title)
                ? $"компания #{companyId}; связанных сделок в выбранной воронке нет"
                : $"компания #{companyId} \"{title}\"; связанных сделок в выбранной воронке нет";

            return new DuplicateInfo(probe.FieldLabel, probe.Value, "", "", "", "", "", note);
        }
        catch
        {
            return new DuplicateInfo(probe.FieldLabel, probe.Value, "", "", "", "", $"компания #{companyId}; связанных сделок в выбранной воронке нет");
        }
    }

    private async Task<IReadOnlyList<DuplicateInfo>> FetchDealsByIdsAsync(
        IReadOnlyCollection<string> dealIds,
        DuplicateProbe probe,
        string entityNote,
        CancellationToken cancellationToken)
    {
        if (dealIds.Count == 0)
        {
            return [];
        }

        using var document = await _client.CallAsync("crm.deal.list", new
        {
            filter = new Dictionary<string, object?>
            {
                ["@ID"] = dealIds.ToArray(),
                ["CATEGORY_ID"] = _crmConfig.CategoryId
            },
            select = new[] { "ID", "TITLE", "STAGE_ID", "CATEGORY_ID" }
        }, cancellationToken);

        return document.RootElement.TryGetProperty("result", out var result)
            ? ParseDealList(result, probe, entityNote)
            : [];
    }

    private async Task<IReadOnlyList<DuplicateInfo>> FetchDealsByLinkedEntityAsync(
        string filterField,
        string entityId,
        DuplicateProbe probe,
        string entityNote,
        CancellationToken cancellationToken)
    {
        using var document = await _client.CallAsync("crm.deal.list", new
        {
            filter = new Dictionary<string, object?>
            {
                [filterField] = entityId,
                ["CATEGORY_ID"] = _crmConfig.CategoryId
            },
            select = new[] { "ID", "TITLE", "STAGE_ID", "CATEGORY_ID" }
        }, cancellationToken);

        return document.RootElement.TryGetProperty("result", out var result)
            ? ParseDealList(result, probe, entityNote)
            : [];
    }

    private IReadOnlyList<DuplicateInfo> ParseDealList(JsonElement value, DuplicateProbe probe, string entityNote)
    {
        if (value.ValueKind != JsonValueKind.Array)
        {
            return [];
        }

        var result = new List<DuplicateInfo>();
        foreach (var item in value.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Object)
            {
                continue;
            }

            var id = GetProperty(item, "ID", "id");
            var title = GetProperty(item, "TITLE", "title");
            var stageId = GetProperty(item, "STAGE_ID", "stageId");
            var categoryId = GetProperty(item, "CATEGORY_ID", "categoryId");
            result.Add(new DuplicateInfo(probe.FieldLabel, probe.Value, id, title, categoryId, stageId, GetStageName(stageId), entityNote));
        }

        return result;
    }

    private async Task<string> ResolveOrCreateCompanyAsync(
        LeadRow row,
        BitrixUser manager,
        Dictionary<string, string> cache,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        var requisites = ExtractCompanyRequisites(row);
        if (string.IsNullOrWhiteSpace(requisites.Inn) && string.IsNullOrWhiteSpace(requisites.Ogrn))
        {
            return "";
        }

        var cacheKey = !string.IsNullOrWhiteSpace(requisites.Inn)
            ? $"inn:{requisites.Inn}"
            : $"ogrn:{requisites.Ogrn}";
        if (cache.TryGetValue(cacheKey, out var cachedCompanyId))
        {
            await TrySyncCompanyRequisitesAsync(cachedCompanyId, row, requisites, progress, cancellationToken);
            return cachedCompanyId;
        }

        try
        {
            var companyId = !string.IsNullOrWhiteSpace(requisites.Inn)
                ? await FindCompanyIdByRequisiteAsync("RQ_INN", requisites.Inn, cancellationToken)
                : "";
            if (string.IsNullOrWhiteSpace(companyId) && !string.IsNullOrWhiteSpace(requisites.Ogrn))
            {
                companyId = await FindCompanyIdByRequisiteAsync("RQ_OGRN", requisites.Ogrn, cancellationToken);
                if (string.IsNullOrWhiteSpace(companyId))
                {
                    companyId = await FindCompanyIdByRequisiteAsync("RQ_OGRNIP", requisites.Ogrn, cancellationToken);
                }
            }

            if (string.IsNullOrWhiteSpace(companyId))
            {
                companyId = await FindCompanyIdByTitleAsync(row.CompanyName, cancellationToken);
            }

            if (string.IsNullOrWhiteSpace(companyId))
            {
                companyId = await CreateCompanyAsync(row, manager, cancellationToken);
                if (!string.IsNullOrWhiteSpace(companyId))
                {
                    progress?.Report($"Создана компания #{companyId}: {row.CompanyName}");
                }
            }

            if (!string.IsNullOrWhiteSpace(companyId))
            {
                await TrySyncCompanyRequisitesAsync(companyId, row, requisites, progress, cancellationToken);
                cache[cacheKey] = companyId;
                return companyId;
            }
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Company resolve/create error, row {row.RowNumber}: {ex}");
            progress?.Report($"Не удалось создать/найти компанию для строки {row.RowNumber}: {ex.Message}");
        }

        return "";
    }

    private async Task<string> FindCompanyIdByRequisiteAsync(string fieldName, string value, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return "";
        }

        try
        {
            using var document = await _client.CallAsync("crm.requisite.list", new
            {
                filter = new Dictionary<string, object?>
                {
                    ["ENTITY_TYPE_ID"] = 4,
                    [fieldName] = value
                },
                select = new[] { "ENTITY_ID" }
            }, cancellationToken);

            if (!document.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array)
            {
                return "";
            }

            return result.EnumerateArray()
                .Select(item => item.TryGetProperty("ENTITY_ID", out var idElement) ? BitrixClient.GetString(idElement) : "")
                .FirstOrDefault(id => !string.IsNullOrWhiteSpace(id)) ?? "";
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Company requisite search error {fieldName}={value}: {ex}");
            return "";
        }
    }

    private async Task<string> FindCompanyIdByTitleAsync(string companyName, CancellationToken cancellationToken)
    {
        var needle = BuildCompanyTitleNeedle(companyName);
        if (string.IsNullOrWhiteSpace(needle))
        {
            return "";
        }

        try
        {
            using var document = await _client.CallAsync("crm.company.list", new
            {
                filter = new Dictionary<string, object?> { ["%TITLE"] = needle },
                select = new[] { "ID", "TITLE" }
            }, cancellationToken);

            if (!document.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array)
            {
                return "";
            }

            var normalizedNeedle = XlsxLeadReader.NormalizeKey(needle);
            foreach (var item in result.EnumerateArray())
            {
                var id = item.TryGetProperty("ID", out var idElement) ? BitrixClient.GetString(idElement) : "";
                var title = item.TryGetProperty("TITLE", out var titleElement) ? BitrixClient.GetString(titleElement) : "";
                var normalizedTitle = XlsxLeadReader.NormalizeKey(title);
                if (!string.IsNullOrWhiteSpace(id)
                    && (string.Equals(normalizedTitle, normalizedNeedle, StringComparison.Ordinal)
                        || normalizedTitle.Contains(normalizedNeedle, StringComparison.Ordinal)
                        || normalizedNeedle.Contains(normalizedTitle, StringComparison.Ordinal)))
                {
                    return id;
                }
            }
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Company title search error {companyName}: {ex}");
        }

        return "";
    }

    private async Task<string> CreateCompanyAsync(LeadRow row, BitrixUser manager, CancellationToken cancellationToken)
    {
        var fields = new Dictionary<string, object?>
        {
            ["TITLE"] = string.IsNullOrWhiteSpace(row.CompanyName) ? row.Title : row.CompanyName.Trim(),
            ["ASSIGNED_BY_ID"] = manager.Id,
            ["OPENED"] = "Y"
        };

        using var document = await _client.CallAsync("crm.company.add", new { fields }, cancellationToken);
        var result = document.RootElement.TryGetProperty("result", out var resultElement) ? resultElement : default;
        return ExtractCreatedDealId(result);
    }

    private async Task TrySyncCompanyRequisitesAsync(
        string companyId,
        LeadRow row,
        CompanyRequisites requisites,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        string presetId;
        try
        {
            presetId = await LoadCompanyRequisitePresetIdAsync(row, requisites, cancellationToken);
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Company requisite preset load error, company {companyId}: {ex}");
            progress?.Report($"Компания #{companyId} создана, но шаблон реквизитов не загрузился: {ex.Message}");
            return;
        }

        if (string.IsNullOrWhiteSpace(presetId))
        {
            progress?.Report($"Компания #{companyId} создана, но шаблон реквизитов Bitrix не найден.");
            return;
        }

        var existing = await TryLoadCompanyRequisiteAsync(companyId, presetId, cancellationToken);
        if (existing is not null)
        {
            await TryUpdateCompanyRequisitesAsync(existing, row, requisites, progress, cancellationToken);
            return;
        }

        var fields = BuildRequisiteCreateFields(companyId, row, requisites, presetId);

        try
        {
            await _client.CallAsync("crm.requisite.add", new { fields }, cancellationToken);
        }
        catch (Exception ex) when (fields.Remove("RQ_OKVED"))
        {
            AppStorage.AppendAppLog($"Company requisite add retry without OKVED, company {companyId}: {ex}");
            try
            {
                await _client.CallAsync("crm.requisite.add", new { fields }, cancellationToken);
            }
            catch (Exception retryEx)
            {
                AppStorage.AppendAppLog($"Company requisite add error, company {companyId}: {retryEx}");
                progress?.Report($"Компания #{companyId} найдена/создана, но реквизиты не записались: {retryEx.Message}");
            }
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Company requisite add error, company {companyId}: {ex}");
            progress?.Report($"Компания #{companyId} найдена/создана, но реквизиты не записались: {ex.Message}");
        }
    }

    private async Task<CompanyRequisiteRecord?> TryLoadCompanyRequisiteAsync(
        string companyId,
        string presetId,
        CancellationToken cancellationToken)
    {
        try
        {
            using var document = await _client.CallAsync("crm.requisite.list", new
            {
                order = new Dictionary<string, string> { ["ID"] = "ASC" },
                filter = new Dictionary<string, object?>
                {
                    ["ENTITY_TYPE_ID"] = 4,
                    ["ENTITY_ID"] = companyId
                },
                select = new[] { "ID", "PRESET_ID", "RQ_INN", "RQ_OGRN", "RQ_OGRNIP", "RQ_OKVED" }
            }, cancellationToken);

            if (!document.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array)
            {
                return null;
            }

            var records = result.EnumerateArray()
                .Select(item => new CompanyRequisiteRecord(
                    item.TryGetProperty("ID", out var idElement) ? BitrixClient.GetString(idElement) : "",
                    item.TryGetProperty("PRESET_ID", out var presetElement) ? BitrixClient.GetString(presetElement) : "",
                    item.TryGetProperty("RQ_INN", out var innElement) ? BitrixClient.GetString(innElement) : "",
                    item.TryGetProperty("RQ_OGRN", out var ogrnElement) ? BitrixClient.GetString(ogrnElement) : "",
                    item.TryGetProperty("RQ_OGRNIP", out var ogrnipElement) ? BitrixClient.GetString(ogrnipElement) : "",
                    item.TryGetProperty("RQ_OKVED", out var okvedElement) ? BitrixClient.GetString(okvedElement) : ""))
                .Where(item => !string.IsNullOrWhiteSpace(item.Id))
                .ToArray();

            return records.FirstOrDefault(item => string.Equals(item.PresetId, presetId, StringComparison.OrdinalIgnoreCase))
                ?? records.FirstOrDefault();
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Company requisite load error, company {companyId}: {ex}");
            return null;
        }
    }

    private async Task TryUpdateCompanyRequisitesAsync(
        CompanyRequisiteRecord existing,
        LeadRow row,
        CompanyRequisites requisites,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        var fields = new Dictionary<string, object?>();
        if (string.IsNullOrWhiteSpace(existing.Inn) && !string.IsNullOrWhiteSpace(requisites.Inn))
        {
            fields["RQ_INN"] = requisites.Inn;
        }

        if (IsIndividualEntrepreneur(row, requisites))
        {
            if (string.IsNullOrWhiteSpace(existing.Ogrnip) && !string.IsNullOrWhiteSpace(requisites.Ogrn))
            {
                fields["RQ_OGRNIP"] = requisites.Ogrn;
            }
        }
        else if (string.IsNullOrWhiteSpace(existing.Ogrn) && !string.IsNullOrWhiteSpace(requisites.Ogrn))
        {
            fields["RQ_OGRN"] = requisites.Ogrn;
        }

        if (string.IsNullOrWhiteSpace(existing.Okved) && !string.IsNullOrWhiteSpace(requisites.Okved))
        {
            fields["RQ_OKVED"] = requisites.Okved;
        }

        if (fields.Count == 0)
        {
            return;
        }

        try
        {
            await _client.CallAsync("crm.requisite.update", new { id = existing.Id, fields }, cancellationToken);
        }
        catch (Exception ex) when (fields.Remove("RQ_OKVED"))
        {
            AppStorage.AppendAppLog($"Company requisite update retry without OKVED, requisite {existing.Id}: {ex}");
            try
            {
                await _client.CallAsync("crm.requisite.update", new { id = existing.Id, fields }, cancellationToken);
            }
            catch (Exception retryEx)
            {
                AppStorage.AppendAppLog($"Company requisite update error, requisite {existing.Id}: {retryEx}");
                progress?.Report($"Компания найдена, но реквизиты не обновились: {retryEx.Message}");
            }
        }
        catch (Exception ex)
        {
            AppStorage.AppendAppLog($"Company requisite update error, requisite {existing.Id}: {ex}");
            progress?.Report($"Компания найдена, но реквизиты не обновились: {ex.Message}");
        }
    }

    private static Dictionary<string, object?> BuildRequisiteCreateFields(
        string companyId,
        LeadRow row,
        CompanyRequisites requisites,
        string presetId)
    {
        var fields = new Dictionary<string, object?>
        {
            ["ENTITY_TYPE_ID"] = 4,
            ["ENTITY_ID"] = companyId,
            ["PRESET_ID"] = presetId,
            ["NAME"] = string.IsNullOrWhiteSpace(row.CompanyName) ? row.Title : row.CompanyName.Trim()
        };
        if (!string.IsNullOrWhiteSpace(requisites.Inn))
        {
            fields["RQ_INN"] = requisites.Inn;
        }

        if (!string.IsNullOrWhiteSpace(requisites.Ogrn) && IsIndividualEntrepreneur(row, requisites))
        {
            fields["RQ_OGRNIP"] = requisites.Ogrn;
        }
        else if (!string.IsNullOrWhiteSpace(requisites.Ogrn))
        {
            fields["RQ_OGRN"] = requisites.Ogrn;
        }

        if (!string.IsNullOrWhiteSpace(requisites.Okved))
        {
            fields["RQ_OKVED"] = requisites.Okved;
        }

        return fields;
    }

    private async Task<string> LoadCompanyRequisitePresetIdAsync(
        LeadRow row,
        CompanyRequisites requisites,
        CancellationToken cancellationToken)
    {
        var preferredName = IsIndividualEntrepreneur(row, requisites) ? "ип" : "организация";
        if (_companyRequisitePresetIds.TryGetValue(preferredName, out var cachedPresetId))
        {
            return cachedPresetId;
        }

        using var document = await _client.CallAsync("crm.requisite.preset.list", new
        {
            select = new[] { "ID", "NAME", "ACTIVE", "COUNTRY_ID" }
        }, cancellationToken);

        if (!document.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array)
        {
            return "";
        }

        var presets = result.EnumerateArray().ToArray();
        var presetId = presets
            .Where(item => !item.TryGetProperty("ACTIVE", out var activeElement) || !string.Equals(BitrixClient.GetString(activeElement), "N", StringComparison.OrdinalIgnoreCase))
            .Where(item =>
            {
                var name = item.TryGetProperty("NAME", out var nameElement)
                    ? XlsxLeadReader.NormalizeKey(BitrixClient.GetString(nameElement))
                    : "";
                return string.Equals(name, preferredName, StringComparison.Ordinal);
            })
            .Select(item => item.TryGetProperty("ID", out var idElement) ? BitrixClient.GetString(idElement) : "")
            .FirstOrDefault(id => !string.IsNullOrWhiteSpace(id)) ?? "";
        if (string.IsNullOrWhiteSpace(presetId))
        {
            presetId = presets
                .Select(item => item.TryGetProperty("ID", out var idElement) ? BitrixClient.GetString(idElement) : "")
                .FirstOrDefault(id => !string.IsNullOrWhiteSpace(id)) ?? "";
        }

        if (string.IsNullOrWhiteSpace(presetId))
        {
            presetId = IsIndividualEntrepreneur(row, requisites) ? "2" : "1";
        }

        _companyRequisitePresetIds[preferredName] = presetId;
        return presetId;
    }

    private static bool IsIndividualEntrepreneur(LeadRow row, CompanyRequisites requisites)
    {
        var normalized = XlsxLeadReader.NormalizeKey($"{row.CompanyName} {row.CompanyType}");
        return normalized.Split(' ', StringSplitOptions.RemoveEmptyEntries).Contains("ип", StringComparer.Ordinal)
            || requisites.Inn.Length == 12
            || requisites.Ogrn.Length == 15;
    }

    private static CompanyRequisites ExtractCompanyRequisites(LeadRow row)
    {
        var inn = ExtractDigitsByLength(row.Inn, 10, 12);
        var ogrn = ExtractDigitsByLength(row.Ogrn, 13, 15);
        if (string.IsNullOrWhiteSpace(ogrn))
        {
            ogrn = ExtractDigitsByLength(row.Inn, 13, 15);
        }

        return new CompanyRequisites(inn, ogrn, ExtractOkved(row.Okved));
    }

    private static string ExtractDigitsByLength(string value, params int[] lengths)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return "";
        }

        var chunks = new string(value.Select(ch => char.IsDigit(ch) ? ch : ' ').ToArray())
            .Split(' ', StringSplitOptions.RemoveEmptyEntries);
        return chunks.FirstOrDefault(chunk => lengths.Contains(chunk.Length)) ?? "";
    }

    private static string ExtractOkved(string value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return "";
        }

        var candidate = new string(value.Trim().TakeWhile(ch => char.IsDigit(ch) || ch == '.').ToArray());
        return candidate.Length > 0 ? candidate : value.Trim();
    }

    private Dictionary<string, string> BuildDealCreateParameters(LeadRow row, BitrixUser manager, string companyId)
    {
        var fields = new Dictionary<string, string>
        {
            ["fields[TITLE]"] = row.Title,
            ["fields[CATEGORY_ID]"] = _crmConfig.CategoryId.ToString(),
            ["fields[STAGE_ID]"] = _crmConfig.StageId,
            ["fields[ASSIGNED_BY_ID]"] = manager.Id.ToString(),
            ["fields[OPENED]"] = "Y",
            ["fields[COMMENTS]"] = BuildComment(row)
        };
        if (!string.IsNullOrWhiteSpace(companyId))
        {
            fields["fields[COMPANY_ID]"] = companyId;
        }

        AddMappedField(fields, "ContactName", row.ContactName);
        AddMappedField(fields, "Inn", row.Inn);
        AddMappedField(fields, "Ogrn", row.Ogrn);
        AddMappedField(fields, "Okved", row.Okved);
        AddMappedField(fields, "CompanyType", row.CompanyType);
        AddMappedField(fields, "Phone", row.Phone);
        AddMappedField(fields, "Email", row.Email);
        AddMappedField(fields, "Address", row.Address);
        AddMappedField(fields, "Region", row.Region);
        AddMappedField(fields, "City", row.City);
        AddMappedField(fields, "Website", row.Website);
        AddMappedField(fields, "Source", row.Source);
        AddMappedField(fields, "Activity", row.Activity);
        AddMappedField(fields, "Comment", row.Comment);

        return fields;
    }

    private void AddMappedField(Dictionary<string, string> fields, string logicalName, string value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return;
        }

        if (!_crmConfig.Fields.TryGetValue(logicalName, out var field) || string.IsNullOrWhiteSpace(field.Code))
        {
            return;
        }

        var preparedValue = ResolveFieldValue(field, logicalName, value);
        if (string.IsNullOrWhiteSpace(preparedValue))
        {
            return;
        }

        fields[$"fields[{field.Code}]"] = preparedValue;
    }

    private static string ResolveFieldValue(CrmFieldInfo field, string logicalName, string value)
    {
        value = value.Trim();
        if (!field.IsListLike)
        {
            return value;
        }

        return TryResolveListItemId(field.Items, value, logicalName) ?? "";
    }

    private static string? TryResolveListItemId(
        IReadOnlyDictionary<string, string> items,
        string value,
        string logicalName)
    {
        var candidates = new List<string> { value };
        if (string.Equals(logicalName, "Region", StringComparison.OrdinalIgnoreCase))
        {
            var normalizedRegion = RussianGeoNormalizer.NormalizeRegionName(value);
            if (!string.IsNullOrWhiteSpace(normalizedRegion))
            {
                candidates.Add(normalizedRegion);
            }
        }

        foreach (var candidate in candidates.Where(item => !string.IsNullOrWhiteSpace(item)).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            var candidateKey = XlsxLeadReader.NormalizeKey(candidate);
            foreach (var item in items)
            {
                var itemKey = XlsxLeadReader.NormalizeKey(item.Value);
                if (string.Equals(itemKey, candidateKey, StringComparison.Ordinal) || SameWordSet(itemKey, candidateKey))
                {
                    return item.Key;
                }
            }

            foreach (var item in items)
            {
                var itemKey = XlsxLeadReader.NormalizeKey(item.Value);
                if (itemKey.Contains(candidateKey, StringComparison.Ordinal)
                    || candidateKey.Contains(itemKey, StringComparison.Ordinal))
                {
                    return item.Key;
                }
            }
        }

        return null;
    }

    private static bool SameWordSet(string left, string right)
    {
        var leftWords = left.Split(' ', StringSplitOptions.RemoveEmptyEntries).OrderBy(value => value).ToArray();
        var rightWords = right.Split(' ', StringSplitOptions.RemoveEmptyEntries).OrderBy(value => value).ToArray();
        return leftWords.SequenceEqual(rightWords, StringComparer.Ordinal);
    }

    private static string BuildComment(LeadRow row)
    {
        var builder = new StringBuilder();
        var requisites = ExtractCompanyRequisites(row);
        builder.AppendLine("Импортировано из Excel.");
        builder.AppendLine($"Строка Excel: {row.RowNumber}");
        builder.AppendLine();

        AddLine("Компания", row.CompanyName);
        AddLine("ИНН", requisites.Inn);
        AddLine("ОГРН", requisites.Ogrn);
        AddLine("ОКВЭД", requisites.Okved);
        AddLine("Тип компании", row.CompanyType);
        AddLine("Контакт", row.ContactName);
        AddLine("Телефон", row.Phone);
        AddLine("Email", row.Email);
        AddLine("Сайт", row.Website);
        AddLine("Регион", row.Region);
        AddLine("Город", row.City);
        AddLine("Адрес", row.Address);
        AddLine("Источник", row.Source);
        AddLine("Деятельность", row.Activity);
        AddLine("Комментарий", row.Comment);

        builder.AppendLine();
        builder.AppendLine("Исходные колонки:");
        foreach (var pair in row.RawValues)
        {
            AddLine(pair.Key, pair.Value);
        }

        return builder.ToString();

        void AddLine(string label, string value)
        {
            if (!string.IsNullOrWhiteSpace(value))
            {
                builder.AppendLine($"{label}: {value.Trim()}");
            }
        }
    }

    private async Task<IReadOnlyList<string>> RunCreateBatchAsync(
        Dictionary<string, string> commands,
        Dictionary<string, LeadRow> commandOwners,
        BitrixUser manager,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        progress?.Report($"Создаю сделки: {commands.Count} запросов...");
        using var document = await _client.BatchAsync(commands, cancellationToken);
        var result = document.RootElement.GetProperty("result");
        var createdIds = new List<string>();

        if (result.TryGetProperty("result", out var resultElement) && resultElement.ValueKind == JsonValueKind.Object)
        {
            foreach (var item in resultElement.EnumerateObject())
            {
                if (!commandOwners.TryGetValue(item.Name, out var row))
                {
                    continue;
                }

                var dealId = ExtractCreatedDealId(item.Value);
                if (!string.IsNullOrWhiteSpace(dealId))
                {
                    row.Status = ImportStatus.Created;
                    row.BitrixDealId = dealId;
                    row.StatusDetails = "Создано.";
                    createdIds.Add(dealId);
                }
            }
        }

        if (result.TryGetProperty("result_error", out var errorElement) && errorElement.ValueKind == JsonValueKind.Object)
        {
            foreach (var item in errorElement.EnumerateObject())
            {
                if (!commandOwners.TryGetValue(item.Name, out var row))
                {
                    continue;
                }

                row.Status = ImportStatus.Error;
                row.StatusDetails = item.Value.ToString();
            }
        }

        foreach (var pair in commandOwners)
        {
            if (pair.Value.Status == ImportStatus.Ready)
            {
                pair.Value.Status = ImportStatus.Error;
                pair.Value.StatusDetails = "Bitrix не вернул ID сделки.";
            }
        }

        await EnsureCreatedDealsAssignedAsync(commandOwners.Values, manager, progress, cancellationToken);

        return createdIds;
    }

    private async Task EnsureCreatedDealsAssignedAsync(
        IEnumerable<LeadRow> rows,
        BitrixUser manager,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        var createdRows = rows
            .Where(row => row.Status == ImportStatus.Created && !string.IsNullOrWhiteSpace(row.BitrixDealId))
            .ToArray();
        if (createdRows.Length == 0)
        {
            return;
        }

        progress?.Report($"Назначаю ответственного: {manager.Name} (ID {manager.Id})...");
        var commands = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var owners = new Dictionary<string, LeadRow>(StringComparer.OrdinalIgnoreCase);
        var index = 0;

        foreach (var row in createdRows)
        {
            var key = $"assign_{++index}";
            owners[key] = row;
            commands[key] = BitrixClient.BuildCommand("crm.deal.update", new Dictionary<string, string>
            {
                ["id"] = row.BitrixDealId,
                ["fields[ASSIGNED_BY_ID]"] = manager.Id.ToString()
            });
        }

        using var document = await _client.BatchAsync(commands, cancellationToken);
        var result = document.RootElement.GetProperty("result");
        if (result.TryGetProperty("result_error", out var errorElement) && errorElement.ValueKind == JsonValueKind.Object)
        {
            foreach (var item in errorElement.EnumerateObject())
            {
                if (!owners.TryGetValue(item.Name, out var row))
                {
                    continue;
                }

                row.Status = ImportStatus.Error;
                row.StatusDetails = $"Сделка создана #{row.BitrixDealId}, но ответственный не назначен: {item.Value}";
            }
        }

        if (result.TryGetProperty("result", out var resultElement) && resultElement.ValueKind == JsonValueKind.Object)
        {
            foreach (var item in resultElement.EnumerateObject())
            {
                if (!owners.TryGetValue(item.Name, out var row) || row.Status != ImportStatus.Created)
                {
                    continue;
                }

                if (IsSuccessfulUpdateResult(item.Value))
                {
                    row.StatusDetails = $"Создано. Ответственный: {manager.Name} (ID {manager.Id}).";
                }
                else
                {
                    row.Status = ImportStatus.Error;
                    row.StatusDetails = $"Сделка создана #{row.BitrixDealId}, но Bitrix не подтвердил назначение ответственного: {item.Value}";
                }
            }
        }
    }

    private static bool IsSuccessfulUpdateResult(JsonElement value)
    {
        return value.ValueKind switch
        {
            JsonValueKind.True => true,
            JsonValueKind.Number => value.TryGetInt32(out var number) && number > 0,
            JsonValueKind.String => bool.TryParse(value.GetString(), out var flag) ? flag : !string.IsNullOrWhiteSpace(value.GetString()),
            _ => false
        };
    }

    private static string ExtractCreatedDealId(JsonElement value)
    {
        if (value.ValueKind == JsonValueKind.Number || value.ValueKind == JsonValueKind.String)
        {
            return BitrixClient.GetString(value);
        }

        if (value.ValueKind == JsonValueKind.Object)
        {
            foreach (var propertyName in new[] { "ID", "id" })
            {
                if (value.TryGetProperty(propertyName, out var idElement))
                {
                    return BitrixClient.GetString(idElement);
                }
            }
        }

        return "";
    }

    private static IReadOnlyList<string> ExtractEntityIds(JsonElement value, string entityType)
    {
        var result = new List<string>();
        Extract(value);
        return result.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();

        void Extract(JsonElement element)
        {
            if (element.ValueKind != JsonValueKind.Object)
            {
                return;
            }

            foreach (var property in element.EnumerateObject())
            {
                if (string.Equals(property.Name, entityType, StringComparison.OrdinalIgnoreCase))
                {
                    if (property.Value.ValueKind == JsonValueKind.Array)
                    {
                        result.AddRange(property.Value.EnumerateArray().Select(BitrixClient.GetString).Where(x => !string.IsNullOrWhiteSpace(x)));
                    }
                    else
                    {
                        var id = BitrixClient.GetString(property.Value);
                        if (!string.IsNullOrWhiteSpace(id))
                        {
                            result.Add(id);
                        }
                    }
                }
                else
                {
                    Extract(property.Value);
                }
            }
        }
    }

    private string BuildDuplicateSummary(IReadOnlyList<DuplicateInfo> duplicates, DuplicateProbe probe)
    {
        return duplicates.Count == 0
            ? $"Дубль по полю {probe.FieldLabel}: {probe.Value}"
            : string.Join("; ", duplicates.Take(3).Select(FormatDuplicateDetails));
    }

    private string FormatDuplicateDetails(DuplicateInfo duplicate)
    {
        var deal = !string.IsNullOrWhiteSpace(duplicate.DealId)
            ? $"сделка #{duplicate.DealId} \"{duplicate.DealTitle}\""
            : "сделка не определена";
        var stage = !string.IsNullOrWhiteSpace(duplicate.StageName)
            ? $", этап: {duplicate.StageName}"
            : "";
        var note = !string.IsNullOrWhiteSpace(duplicate.EntityNote)
            ? $", источник: {duplicate.EntityNote}"
            : "";

        return $"{duplicate.FieldLabel}={duplicate.Value}: {deal}{stage}{note}";
    }

    private bool IsSelectedCategoryDeal(DuplicateInfo duplicate)
    {
        if (string.IsNullOrWhiteSpace(duplicate.DealId))
        {
            return false;
        }

        return int.TryParse(duplicate.DealCategoryId, out var duplicateCategoryId)
            && duplicateCategoryId == _crmConfig.CategoryId;
    }

    private string GetStageName(string stageId)
    {
        if (string.IsNullOrWhiteSpace(stageId))
        {
            return "без этапа";
        }

        return _crmConfig.StageNames.TryGetValue(stageId, out var name) && !string.IsNullOrWhiteSpace(name)
            ? name
            : stageId;
    }

    private static string GetProperty(JsonElement item, params string[] propertyNames)
    {
        foreach (var propertyName in propertyNames)
        {
            if (item.TryGetProperty(propertyName, out var value))
            {
                return BitrixClient.GetString(value);
            }
        }

        return "";
    }

    private static bool HasDuplicateResult(JsonElement value)
    {
        return value.ValueKind switch
        {
            JsonValueKind.Array => value.GetArrayLength() > 0,
            JsonValueKind.Object => value.EnumerateObject().Any(property => HasDuplicateResult(property.Value)),
            JsonValueKind.String => !string.IsNullOrWhiteSpace(value.GetString()),
            JsonValueKind.Number => true,
            JsonValueKind.True => true,
            _ => false
        };
    }

    private sealed record DuplicateProbe(LeadRow Row, string FieldLabel, string Value, DuplicateProbeKind Kind);
    private enum DuplicateProbeKind { Communication, DealList }
    private sealed record CompanyRequisites(string Inn, string Ogrn, string Okved);
    private sealed record CompanyRequisiteRecord(
        string Id,
        string PresetId,
        string Inn,
        string Ogrn,
        string Ogrnip,
        string Okved);
    private sealed record DuplicateInfo(
        string FieldLabel,
        string Value,
        string DealId,
        string DealTitle,
        string DealCategoryId,
        string StageId,
        string StageName,
        string EntityNote)
    {
        public DuplicateInfo(
            string fieldLabel,
            string value,
            string dealId,
            string dealTitle,
            string stageId,
            string stageName,
            string entityNote)
            : this(fieldLabel, value, dealId, dealTitle, "", stageId, stageName, entityNote)
        {
        }
    }

    private sealed record CleanupDeal(
        string Id,
        string Title,
        string StageId,
        string StageName,
        DateTime CreatedAt,
        DateTime ModifiedAt,
        IReadOnlyList<string> Keys);
}
