using System.Globalization;
using System.Text.Json;

namespace BitrixLeadImporter;

internal sealed class AnalyticsReportService
{
    private readonly BitrixClient _client;
    private readonly AppSettings _settings;
    private readonly ResolvedCrmConfig _crmConfig;
    private readonly IReadOnlyDictionary<int, string> _userNames;

    public AnalyticsReportService(
        BitrixClient client,
        AppSettings settings,
        ResolvedCrmConfig crmConfig,
        IEnumerable<BitrixUser> users)
    {
        _client = client;
        _settings = settings;
        _crmConfig = crmConfig;
        _userNames = users
            .GroupBy(user => user.Id)
            .ToDictionary(group => group.Key, group => group.First().Name);
    }

    public async Task<string> BuildReportAsync(IProgress<string>? progress, CancellationToken cancellationToken)
    {
        progress?.Report("Загружаю метаданные полей Bitrix...");
        var fieldMetadata = await LoadFieldMetadataAsync(cancellationToken);

        progress?.Report("Загружаю сделки из Bitrix для аналитики...");
        var loadedDeals = await LoadDealsAsync(fieldMetadata, cancellationToken);
        var deals = loadedDeals.Where(IsReportUserDeal).ToArray();
        progress?.Report($"Сделок в воронке: {deals.Length}.");
        if (loadedDeals.Count != deals.Length)
        {
            progress?.Report($"Исключено сделок с неизвестными/уволенными ответственными: {loadedDeals.Count - deals.Length}.");
        }

        progress?.Report("Загружаю историю движения сделок по стадиям...");
        var stageEvents = await LoadStageHistoryAsync(cancellationToken);
        progress?.Report($"Событий движения по стадиям: {stageEvents.Count}.");

        await ResolveContactsAsync(deals, progress, cancellationToken);
        await ResolveIblockValuesAsync(deals, fieldMetadata, progress, cancellationToken);

        var report = BuildWorkbook(deals, stageEvents);
        var reportsDir = Path.Combine(AppStorage.DataDirectory, "reports");
        var fileName = "analytics.xlsx";
        var path = Path.Combine(reportsDir, fileName);
        SimpleXlsxWriter.Save(path, report);
        if (!string.IsNullOrWhiteSpace(_settings.AnalyticsGoogleSpreadsheetId))
        {
            progress?.Report("Перезаписываю Google-таблицу аналитики...");
            var publisher = new GoogleSheetsReportPublisher(_settings);
            var googleUrl = await publisher.PublishAsync(report, progress, cancellationToken);
            progress?.Report($"Google-таблица обновлена: {googleUrl}");
            return googleUrl;
        }

        return path;
    }

    private bool IsReportUserDeal(AnalyticsDeal deal)
    {
        return deal.AssignedById > 0
            && _userNames.ContainsKey(deal.AssignedById)
            && !IsSyntheticUserName(deal.AssignedByName);
    }

    private static bool IsSyntheticUserName(string value)
    {
        return string.IsNullOrWhiteSpace(value)
            || value.StartsWith("User #", StringComparison.OrdinalIgnoreCase)
            || value.StartsWith("User ", StringComparison.OrdinalIgnoreCase);
    }

    private async Task<IReadOnlyDictionary<string, FieldMetadata>> LoadFieldMetadataAsync(CancellationToken cancellationToken)
    {
        using var document = await _client.CallAsync("crm.deal.fields", new { }, cancellationToken);
        var fields = document.RootElement.TryGetProperty("result", out var result) && result.ValueKind == JsonValueKind.Object
            ? result
            : default;

        var metadata = new Dictionary<string, FieldMetadata>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in _crmConfig.FieldCodes)
        {
            if (fields.ValueKind != JsonValueKind.Object || !fields.TryGetProperty(pair.Value, out var field))
            {
                continue;
            }

            var type = field.TryGetProperty("type", out var typeElement) ? BitrixClient.GetString(typeElement) : "";
            var items = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (field.TryGetProperty("items", out var itemsElement) && itemsElement.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in itemsElement.EnumerateArray())
                {
                    var id = GetString(item, "ID");
                    var value = GetString(item, "VALUE");
                    if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(value))
                    {
                        items[id] = value;
                    }
                }
            }

            var iblockId = 0;
            if (field.TryGetProperty("settings", out var settings)
                && settings.ValueKind == JsonValueKind.Object
                && settings.TryGetProperty("IBLOCK_ID", out var iblockElement))
            {
                int.TryParse(BitrixClient.GetString(iblockElement), NumberStyles.Integer, CultureInfo.InvariantCulture, out iblockId);
            }

            metadata[pair.Key] = new FieldMetadata(pair.Value, type, items, iblockId);
        }

        return metadata;
    }

    private async Task<IReadOnlyList<AnalyticsDeal>> LoadDealsAsync(
        IReadOnlyDictionary<string, FieldMetadata> fieldMetadata,
        CancellationToken cancellationToken)
    {
        var select = new List<string>
        {
            "ID",
            "TITLE",
            "ASSIGNED_BY_ID",
            "STAGE_ID",
            "CATEGORY_ID",
            "DATE_CREATE",
            "DATE_MODIFY",
            "CONTACT_ID",
            "CONTACT_IDS"
        };

        AddSelectIfMapped(select, "ContactName");
        AddSelectIfMapped(select, "Address");
        AddSelectIfMapped(select, "Region");
        AddSelectIfMapped(select, "Activity");

        var result = new List<AnalyticsDeal>();
        for (var start = 0; ; start += 50)
        {
            using var document = await _client.CallAsync("crm.deal.list", new
            {
                order = new Dictionary<string, string> { ["ID"] = "DESC" },
                filter = new Dictionary<string, object?> { ["CATEGORY_ID"] = _crmConfig.CategoryId },
                select,
                start
            }, cancellationToken);

            if (!document.RootElement.TryGetProperty("result", out var dealsElement) || dealsElement.ValueKind != JsonValueKind.Array)
            {
                break;
            }

            var pageCount = 0;
            foreach (var item in dealsElement.EnumerateArray())
            {
                pageCount++;
                result.Add(ParseDeal(item, fieldMetadata));
            }

            if (pageCount < 50)
            {
                break;
            }
        }

        return result;
    }

    private async Task<IReadOnlyList<StageMovementEvent>> LoadStageHistoryAsync(CancellationToken cancellationToken)
    {
        var result = new List<StageMovementEvent>();
        for (var start = 0; ; start += 50)
        {
            using var document = await _client.CallAsync("crm.stagehistory.list", new
            {
                entityTypeId = 2,
                order = new Dictionary<string, string> { ["ID"] = "ASC" },
                filter = new Dictionary<string, object?> { ["CATEGORY_ID"] = _crmConfig.CategoryId },
                select = new[] { "ID", "TYPE_ID", "OWNER_ID", "CATEGORY_ID", "STAGE_ID", "STATUS_ID", "CREATED_TIME" },
                start
            }, cancellationToken);

            var itemsElement = ExtractListResult(document.RootElement);
            if (itemsElement.ValueKind != JsonValueKind.Array)
            {
                break;
            }

            var pageCount = 0;
            foreach (var item in itemsElement.EnumerateArray())
            {
                pageCount++;
                var dealId = GetString(item, "OWNER_ID");
                var typeId = ParseInt(GetString(item, "TYPE_ID"));
                var stageId = FirstNonEmpty(GetString(item, "STAGE_ID"), GetString(item, "STATUS_ID"));
                var eventAt = ParseDate(GetString(item, "CREATED_TIME"));
                if (!string.IsNullOrWhiteSpace(dealId) && !string.IsNullOrWhiteSpace(stageId) && eventAt != DateTime.MinValue)
                {
                    result.Add(new StageMovementEvent(dealId, typeId, stageId, eventAt));
                }
            }

            if (pageCount < 50)
            {
                break;
            }
        }

        return result;
    }

    private static JsonElement ExtractListResult(JsonElement root)
    {
        if (!root.TryGetProperty("result", out var result))
        {
            return default;
        }

        if (result.ValueKind == JsonValueKind.Array)
        {
            return result;
        }

        return result.ValueKind == JsonValueKind.Object && result.TryGetProperty("items", out var items)
            ? items
            : default;
    }

    private void AddSelectIfMapped(List<string> select, string logicalName)
    {
        if (_crmConfig.FieldCodes.TryGetValue(logicalName, out var field) && !string.IsNullOrWhiteSpace(field))
        {
            select.Add(field);
        }
    }

    private AnalyticsDeal ParseDeal(JsonElement item, IReadOnlyDictionary<string, FieldMetadata> fieldMetadata)
    {
        var stageId = GetString(item, "STAGE_ID");
        var assignedId = ParseInt(GetString(item, "ASSIGNED_BY_ID"));
        return new AnalyticsDeal
        {
            Id = GetString(item, "ID"),
            Title = GetString(item, "TITLE"),
            AssignedById = assignedId,
            AssignedByName = GetUserName(assignedId),
            StageId = stageId,
            StageName = GetStageName(stageId),
            CreatedAt = ParseDate(GetString(item, "DATE_CREATE")),
            ModifiedAt = ParseDate(GetString(item, "DATE_MODIFY")),
            ContactName = GetMappedDisplayValue(item, "ContactName", fieldMetadata),
            ContactIds = ExtractContactIds(item),
            LocationRawValues = FirstNonEmptyValues(GetMappedRawValues(item, "Region"), GetMappedRawValues(item, "Address")),
            Activity = GetMappedDisplayValue(item, "Activity", fieldMetadata)
        };
    }

    private async Task ResolveContactsAsync(IReadOnlyList<AnalyticsDeal> deals, IProgress<string>? progress, CancellationToken cancellationToken)
    {
        var contactIds = deals
            .SelectMany(deal => deal.ContactIds)
            .Where(id => !string.IsNullOrWhiteSpace(id))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        if (contactIds.Length == 0)
        {
            return;
        }

        progress?.Report($"Загружаю контакты ЛПР: {contactIds.Length}.");
        var contacts = new Dictionary<string, ContactInfo>(StringComparer.OrdinalIgnoreCase);
        foreach (var batch in contactIds.Chunk(40))
        {
            var commands = batch.ToDictionary(
                id => $"contact_{id}",
                id => BitrixClient.BuildCommand("crm.contact.get", new Dictionary<string, string> { ["id"] = id }),
                StringComparer.OrdinalIgnoreCase);
            using var document = await _client.BatchAsync(commands, cancellationToken);
            if (!document.RootElement.TryGetProperty("result", out var result)
                || !result.TryGetProperty("result", out var resultMap)
                || resultMap.ValueKind != JsonValueKind.Object)
            {
                continue;
            }

            foreach (var item in resultMap.EnumerateObject())
            {
                var id = item.Name.StartsWith("contact_", StringComparison.OrdinalIgnoreCase) ? item.Name["contact_".Length..] : "";
                if (!string.IsNullOrWhiteSpace(id) && item.Value.ValueKind == JsonValueKind.Object)
                {
                    contacts[id] = ParseContact(item.Value);
                }
            }
        }

        foreach (var deal in deals)
        {
            var text = deal.ContactIds
                .Where(contacts.ContainsKey)
                .Select(id => FormatContact(contacts[id]))
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray();
            deal.ContactText = text.Length > 0 ? string.Join("\n", text) : deal.ContactName;
        }
    }

    private async Task ResolveIblockValuesAsync(
        IReadOnlyList<AnalyticsDeal> deals,
        IReadOnlyDictionary<string, FieldMetadata> fieldMetadata,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        var metadata = fieldMetadata.TryGetValue("Region", out var regionMetadata)
            ? regionMetadata
            : fieldMetadata.TryGetValue("Address", out var addressMetadata)
                ? addressMetadata
                : null;
        if (metadata is null
            || !string.Equals(metadata.Type, "iblock_element", StringComparison.OrdinalIgnoreCase)
            || metadata.IblockId <= 0)
        {
            foreach (var deal in deals)
            {
                deal.Location = CleanLocationValues(deal.LocationRawValues, new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase));
            }

            return;
        }

        var ids = deals
            .SelectMany(deal => deal.LocationRawValues)
            .Where(IsNumeric)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        var names = ids.Length == 0
            ? new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            : await TryLoadIblockNamesAsync(metadata.IblockId, ids, cancellationToken);

        if (ids.Length > 0 && names.Count == 0)
        {
            progress?.Report("Не удалось прочитать справочник местонахождений через REST; числовые ID в отчете будут оставлены пустыми.");
        }

        foreach (var deal in deals)
        {
            deal.Location = CleanLocationValues(deal.LocationRawValues, names);
        }
    }

    private async Task<Dictionary<string, string>> TryLoadIblockNamesAsync(int iblockId, IReadOnlyList<string> ids, CancellationToken cancellationToken)
    {
        foreach (var iblockType in new[] { "lists", "bitrix_processes", "lists_socnet" })
        {
            try
            {
                var names = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var id in ids)
                {
                    using var document = await _client.CallAsync("lists.element.get", new Dictionary<string, string>
                    {
                        ["IBLOCK_TYPE_ID"] = iblockType,
                        ["IBLOCK_ID"] = iblockId.ToString(CultureInfo.InvariantCulture),
                        ["FILTER[ID]"] = id
                    }, cancellationToken);
                    if (!document.RootElement.TryGetProperty("result", out var result) || result.ValueKind != JsonValueKind.Array)
                    {
                        continue;
                    }

                    foreach (var item in result.EnumerateArray())
                    {
                        var itemId = GetString(item, "ID");
                        var name = GetString(item, "NAME");
                        if (!string.IsNullOrWhiteSpace(itemId) && !string.IsNullOrWhiteSpace(name))
                        {
                            names[itemId] = name;
                        }
                    }
                }

                if (names.Count > 0)
                {
                    return names;
                }
            }
            catch
            {
                // Incoming webhooks often do not have lists scope. In that case keep report cells empty instead of numeric IDs.
            }
        }

        return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    }

    private IReadOnlyList<XlsxSheet> BuildWorkbook(
        IReadOnlyList<AnalyticsDeal> deals,
        IReadOnlyList<StageMovementEvent> stageEvents)
    {
        var dates = BuildReportDates(deals, stageEvents);
        var managers = deals
            .GroupBy(deal => new { deal.AssignedById, deal.AssignedByName })
            .Select(group => new ManagerDeals(group.Key.AssignedById, group.Key.AssignedByName, group.ToArray()))
            .OrderBy(group => group.AssignedByName)
            .ToArray();

        var chartData = BuildChartDataSheet(deals, dates);
        return new[]
        {
            BuildUpdatedAtSheet(),
            BuildArrivalSheet(managers, dates, stageEvents),
            BuildFunnelSheet(managers, dates, stageEvents),
            BuildKpControlSheet(deals),
            BuildSummarySheet(deals),
            BuildManagersSheet(deals),
            BuildChartsSheet(chartData),
            BuildManagerEfficiencySheet(managers, dates, stageEvents),
            chartData.Sheet
        };
    }

    private static XlsxSheet BuildUpdatedAtSheet()
    {
        var rows = new List<IReadOnlyList<XlsxCell>>
        {
            new[] { XlsxCell.Text(DateTime.Now.ToString("dd.MM.yyyy HH:mm:ss", CultureInfo.InvariantCulture), 3) }
        };

        return new XlsxSheet("Дата обновления", rows, new double[] { 24 });
    }

    private static IReadOnlyList<DateTime> BuildReportDates(
        IReadOnlyList<AnalyticsDeal> deals,
        IReadOnlyList<StageMovementEvent> stageEvents)
    {
        var today = DateTime.Today;
        var start = new DateTime(today.Year, 6, 22);
        var dates = deals.SelectMany(deal => new[] { deal.CreatedAt.Date, deal.ModifiedAt.Date })
            .Concat(stageEvents.Select(item => item.EventAt.Date))
            .Where(date => date >= start && date <= today)
            .Where(date => date != DateTime.MinValue.Date)
            .Distinct()
            .OrderBy(date => date)
            .ToArray();

        return dates.Length > 0 ? dates : new[] { start };
    }

    private XlsxSheet BuildArrivalSheet(
        IReadOnlyList<ManagerDeals> managers,
        IReadOnlyList<DateTime> dates,
        IReadOnlyList<StageMovementEvent> stageEvents)
    {
        var rows = new List<IReadOnlyList<XlsxCell>>
        {
            BuildDateHeader(dates, includeTotal: true)
        };

        var stages = _crmConfig.StageNames
            .Select(pair => new StageInfo(pair.Key, pair.Value))
            .Where(stage => IsLeadOrRefusalStage(stage.Name))
            .ToArray();
        var stageEventsByDeal = stageEvents
            .Where(item => item.IsCreation)
            .GroupBy(item => item.DealId, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.ToArray(), StringComparer.OrdinalIgnoreCase);

        foreach (var managerGroup in managers)
        {
            rows.Add(new[] { XlsxCell.Text(managerGroup.AssignedByName, 1) });
            var cells = new List<XlsxCell> { XlsxCell.Text("Заведено карточек", 1) };
            var total = 0;
            foreach (var date in dates)
            {
                var count = stages.Sum(stage => CountFunnelArrival(managerGroup.Deals, stageEventsByDeal, stage.Id, date));
                total += count;
                cells.Add(XlsxCell.Number(count, 3));
            }

            cells.Add(XlsxCell.Number(total, 3));
            rows.Add(cells);
            rows.Add(Array.Empty<XlsxCell>());
        }

        return new XlsxSheet("Приход", rows, BuildWidths(dates.Count + 2, first: 28, other: 11));
    }

    private XlsxSheet BuildFunnelSheet(
        IReadOnlyList<ManagerDeals> managers,
        IReadOnlyList<DateTime> dates,
        IReadOnlyList<StageMovementEvent> stageEvents)
    {
        var rows = new List<IReadOnlyList<XlsxCell>>
        {
            BuildDateHeader(dates)
        };

        var stages = _crmConfig.StageNames
            .Select(pair => new StageInfo(pair.Key, pair.Value))
            .Where(stage => !IsHiddenMovementStage(stage.Name))
            .ToArray();
        var stageEventsByDeal = stageEvents
            .GroupBy(item => item.DealId, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.ToArray(), StringComparer.OrdinalIgnoreCase);

        foreach (var managerGroup in managers)
        {
            rows.Add(new[] { XlsxCell.Text(managerGroup.AssignedByName, 1) });
            foreach (var stage in stages)
            {
                var cells = new List<XlsxCell> { XlsxCell.Text(stage.Name, 1) };
                foreach (var date in dates)
                {
                    cells.Add(XlsxCell.Number(CountFunnelActivity(managerGroup.Deals, stageEventsByDeal, stage.Id, date), 3));
                }

                rows.Add(cells);
            }

            rows.Add(BuildConversionRow("Конверсия из лида/отказа в КП", managerGroup.Deals, dates, stages, stageEventsByDeal, CountFunnelActivity, IsKpStageName));
            rows.Add(BuildConversionRow("Конверсия из лида/отказа в сделку", managerGroup.Deals, dates, stages, stageEventsByDeal, CountFunnelActivity, IsErpStageName));
            rows.Add(Array.Empty<XlsxCell>());
        }

        return new XlsxSheet("Движение", rows, BuildWidths(dates.Count + 1, first: 28, other: 11));
    }

    private XlsxSheet BuildManagerEfficiencySheet(
        IReadOnlyList<ManagerDeals> managers,
        IReadOnlyList<DateTime> dates,
        IReadOnlyList<StageMovementEvent> stageEvents)
    {
        const double targetActivity = 30;
        const double targetArrival = 10;
        const double resultWeight = 0.45;
        const double activityWeight = 0.35;
        const double arrivalWeight = 0.20;

        var movementStages = _crmConfig.StageNames
            .Select(pair => new StageInfo(pair.Key, pair.Value))
            .Where(stage => !IsHiddenMovementStage(stage.Name))
            .ToArray();
        var sourceStages = movementStages.Where(stage => IsLeadOrRefusalStage(stage.Name)).ToArray();
        var kpStages = movementStages.Where(stage => IsKpStageName(stage.Name)).ToArray();
        var erpStages = movementStages.Where(stage => IsErpStageName(stage.Name)).ToArray();

        var allStageEventsByDeal = stageEvents
            .GroupBy(item => item.DealId, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.ToArray(), StringComparer.OrdinalIgnoreCase);
        var creationEventsByDeal = stageEvents
            .Where(item => item.IsCreation)
            .GroupBy(item => item.DealId, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.ToArray(), StringComparer.OrdinalIgnoreCase);

        var stats = new List<ManagerEfficiencyDaily>();
        foreach (var manager in managers)
        {
            foreach (var date in dates)
            {
                var source = sourceStages.Sum(stage => CountFunnelActivity(manager.Deals, allStageEventsByDeal, stage.Id, date));
                var kp = kpStages.Sum(stage => CountFunnelActivity(manager.Deals, allStageEventsByDeal, stage.Id, date));
                var erp = erpStages.Sum(stage => CountFunnelActivity(manager.Deals, allStageEventsByDeal, stage.Id, date));
                var arrival = sourceStages.Sum(stage => CountFunnelArrival(manager.Deals, creationEventsByDeal, stage.Id, date));
                var activityRaw = movementStages.Sum(stage =>
                    CountFunnelActivity(manager.Deals, allStageEventsByDeal, stage.Id, date) * GetEfficiencyStageWeight(stage.Name));

                var kpConversion = source == 0 ? 0 : (double)kp / source;
                var erpConversion = source == 0 ? 0 : (double)erp / source;
                var confidence = Math.Min(1, source / 10.0);
                var resultScore = (0.7 * kpConversion + 0.3 * erpConversion) * 100 * confidence;
                var activityScore = Math.Min(100, activityRaw / targetActivity * 100);
                var arrivalScore = Math.Min(100, arrival / targetArrival * 100);
                var index = resultWeight * resultScore + activityWeight * activityScore + arrivalWeight * arrivalScore;

                stats.Add(new ManagerEfficiencyDaily(
                    manager.AssignedByName,
                    date,
                    index,
                    resultScore,
                    activityScore,
                    arrivalScore,
                    source,
                    kp,
                    erp,
                    activityRaw,
                    arrival));
            }
        }

        var rows = new List<IReadOnlyList<XlsxCell>>
        {
            new[] { XlsxCell.Text("Эффективность менеджеров", 1) },
            Array.Empty<XlsxCell>()
        };
        var topStart = rows.Count + 1;
        rows.Add(new[] { XlsxCell.Text("Топ менеджеров за период", 1), XlsxCell.Text("Средний индекс", 1) });
        var topStats = stats
            .GroupBy(item => item.ManagerName)
            .Select(group => new
            {
                ManagerName = group.Key,
                AverageIndex = group.Average(item => item.Index)
            })
            .OrderByDescending(item => item.AverageIndex)
            .ToArray();
        foreach (var item in topStats)
        {
            rows.Add(new[] { XlsxCell.Text(item.ManagerName, 3), XlsxCell.Number(item.AverageIndex / 100, 4) });
        }
        var topEnd = rows.Count;
        var topChartEnd = Math.Min(topEnd, topStart + 5);

        rows.Add(Array.Empty<XlsxCell>());
        var lineDataStart = rows.Count + 1;
        var lineHeader = new List<XlsxCell> { XlsxCell.Text("Индекс по датам", 1) };
        lineHeader.AddRange(managers.Select(manager => XlsxCell.Text(manager.AssignedByName, 1)));
        rows.Add(lineHeader);
        foreach (var date in dates)
        {
            var row = new List<XlsxCell> { XlsxCell.Text(date.ToString("dd.MM", CultureInfo.InvariantCulture), 3) };
            foreach (var manager in managers)
            {
                var stat = stats.First(item => item.ManagerName == manager.AssignedByName && item.Date.Date == date.Date);
                row.Add(XlsxCell.Number(stat.Index / 100, 4));
            }

            rows.Add(row);
        }
        var lineDataEnd = rows.Count;

        rows.Add(Array.Empty<XlsxCell>());
        rows.Add(PadRow(20, XlsxCell.Text("Методика расчета", 1)));
        rows.Add(PadRow(20, XlsxCell.Text("Индекс эффективности = 45% Результат + 35% Активность + 20% Приход.", 3)));
        rows.Add(PadRow(20, XlsxCell.Text("Результат = (70% конверсия в КП + 30% конверсия в 1С) * доверие.", 3)));
        rows.Add(PadRow(20, XlsxCell.Text("Доверие = min(1, база / 10), где база = ЛИД + ОТКАЗ за день.", 3)));
        rows.Add(PadRow(20, XlsxCell.Text("Активность = min(100, взвешенные движения / 30 * 100).", 3)));
        rows.Add(PadRow(20, XlsxCell.Text("Вес движений: ОТКАЗ=1, ЛИД=0.5, КВАЛИФИЦИРОВАН=2, КП=3, ПЕРЕДАНО В 1С=4.", 3)));
        rows.Add(PadRow(20, XlsxCell.Text("Приход = min(100, заведено карточек / 10 * 100).", 3)));
        rows.Add(PadRow(20, XlsxCell.Text("Стадии МУСОР и В РАБОТЕ В 1С в активности не учитываются.", 3)));

        var charts = new List<XlsxChart>();
        if (topChartEnd > topStart)
        {
            charts.Add(new XlsxChart(
                "Средний индекс за период (топ-5 менеджеров)",
                XlsxChartType.Column,
                new[] { new XlsxChartSeries("Средний индекс", Range("Эффективность менеджеров", 1, topStart + 1, 1, topChartEnd), Range("Эффективность менеджеров", 2, topStart + 1, 2, topChartEnd)) },
                6,
                0,
                18,
                16,
                ShowValueLabels: true,
                LabelFormat: "0.00%",
                LegendPosition: "none"));
        }

        for (var managerIndex = 0; managerIndex < managers.Count; managerIndex++)
        {
            var manager = managers[managerIndex];
            charts.Add(new XlsxChart(
                $"Индекс эффективности: {manager.AssignedByName}",
                XlsxChartType.Line,
                new[] { new XlsxChartSeries(manager.AssignedByName, Range("Эффективность менеджеров", 1, lineDataStart + 1, 1, lineDataEnd), Range("Эффективность менеджеров", managerIndex + 2, lineDataStart + 1, managerIndex + 2, lineDataEnd)) },
                6,
                18 + managerIndex * 18,
                18,
                34 + managerIndex * 18,
                LegendPosition: "none"));
        }

        return new XlsxSheet(
            "Эффективность менеджеров",
            rows,
            new double[] { 28, 14, 14, 14, 14, 14, 4, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 4, 14, 56, 28, 28 },
            Charts: charts);
    }

    private static int CountFunnelArrival(
        IReadOnlyList<AnalyticsDeal> managerDeals,
        IReadOnlyDictionary<string, StageMovementEvent[]> creationEventsByDeal,
        string stageId,
        DateTime date)
    {
        var dealIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var deal in managerDeals)
        {
            if (creationEventsByDeal.TryGetValue(deal.Id, out var events))
            {
                if (events.Any(item => item.EventAt.Date == date.Date && SameStage(item.StageId, stageId)))
                {
                    dealIds.Add(deal.Id);
                }

                continue;
            }

            if (deal.CreatedAt.Date == date.Date && SameStage(deal.StageId, stageId))
            {
                dealIds.Add(deal.Id);
            }
        }

        return dealIds.Count;
    }

    private static int CountFunnelActivity(
        IReadOnlyList<AnalyticsDeal> managerDeals,
        IReadOnlyDictionary<string, StageMovementEvent[]> stageEventsByDeal,
        string stageId,
        DateTime date)
    {
        var dealIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var deal in managerDeals)
        {
            if (stageEventsByDeal.TryGetValue(deal.Id, out var events)
                && events.Any(item => item.EventAt.Date == date.Date && SameStage(item.StageId, stageId)))
            {
                dealIds.Add(deal.Id);
            }
        }

        return dealIds.Count;
    }

    private static IReadOnlyList<XlsxCell> BuildDateHeader(IReadOnlyList<DateTime> dates, bool includeTotal = false)
    {
        var cells = new List<XlsxCell> { XlsxCell.Text("Менеджер / показатель", 1) };
        cells.AddRange(dates.Select(date => XlsxCell.Text(date.ToString("dd.MM", CultureInfo.InvariantCulture), 1)));
        if (includeTotal)
        {
            cells.Add(XlsxCell.Text("Всего", 1));
        }

        return cells;
    }

    private static IReadOnlyList<XlsxCell> BuildConversionRow(
        string label,
        IReadOnlyList<AnalyticsDeal> managerDeals,
        IReadOnlyList<DateTime> dates,
        IReadOnlyList<StageInfo> stages,
        IReadOnlyDictionary<string, StageMovementEvent[]> stageEventsByDeal,
        Func<IReadOnlyList<AnalyticsDeal>, IReadOnlyDictionary<string, StageMovementEvent[]>, string, DateTime, int> counter,
        Func<string, bool> numeratorStagePredicate)
    {
        var sourceStages = stages.Where(stage => IsLeadOrRefusalStage(stage.Name)).ToArray();
        var numeratorStages = stages.Where(stage => numeratorStagePredicate(stage.Name)).ToArray();
        var cells = new List<XlsxCell> { XlsxCell.Text(label, 1) };
        foreach (var date in dates)
        {
            var source = sourceStages.Sum(stage => counter(managerDeals, stageEventsByDeal, stage.Id, date));
            var numerator = numeratorStages.Sum(stage => counter(managerDeals, stageEventsByDeal, stage.Id, date));
            cells.Add(XlsxCell.Number(source == 0 ? 0 : (double)numerator / source, 4));
        }

        return cells;
    }

    private static IReadOnlyList<XlsxCell> PadRow(int offset, XlsxCell cell)
    {
        return Enumerable.Range(0, offset).Select(_ => XlsxCell.Text("")).Append(cell).ToArray();
    }

    private static double GetEfficiencyStageWeight(string stageName)
    {
        var value = Normalize(stageName);
        if (value.Contains("отказ", StringComparison.Ordinal))
        {
            return 1;
        }

        if (value.Equals("лид", StringComparison.Ordinal))
        {
            return 0.5;
        }

        if (value.Contains("квалифиц", StringComparison.Ordinal))
        {
            return 2;
        }

        if (IsKpStageName(stageName))
        {
            return 3;
        }

        if (IsErpStageName(stageName))
        {
            return 4;
        }

        return 1;
    }

    private XlsxSheet BuildKpControlSheet(IReadOnlyList<AnalyticsDeal> deals)
    {
        var rows = new List<IReadOnlyList<XlsxCell>>
        {
            new[]
            {
                XlsxCell.Text("Стадия сделки", 8),
                XlsxCell.Text("Контакт", 8),
                XlsxCell.Text("Ответственный", 8),
                XlsxCell.Text("Название сделки", 8),
                XlsxCell.Text("Дата создания", 8),
                XlsxCell.Text("Дата изменения", 8),
                XlsxCell.Text("Местонахождение организации", 8),
                XlsxCell.Text("Деятельность компании", 8)
            }
        };

        foreach (var deal in deals.Where(deal => IsKpStage(deal) || IsErpStage(deal)).OrderByDescending(deal => deal.ModifiedAt))
        {
            rows.Add(new[]
            {
                XlsxCell.Text(deal.StageName, 9),
                XlsxCell.Text(deal.ContactText, 9),
                XlsxCell.Text(deal.AssignedByName, 9),
                XlsxCell.Text(deal.Title, 9),
                XlsxCell.Text(FormatDate(deal.CreatedAt), 9),
                XlsxCell.Text(FormatDate(deal.ModifiedAt), 9),
                XlsxCell.Text(deal.Location, 9),
                XlsxCell.Text(CleanFalse(deal.Activity), 9)
            });
        }

        return new XlsxSheet("КП контроль", rows, new double[] { 18, 32, 24, 36, 20, 20, 30, 32 });
    }

    private XlsxSheet BuildSummarySheet(IReadOnlyList<AnalyticsDeal> deals)
    {
        var rows = new List<IReadOnlyList<XlsxCell>>
        {
            new[] { XlsxCell.Text("Показатель", 1), XlsxCell.Text("Значение", 1) },
            new[] { XlsxCell.Text("Всего сделок", 3), XlsxCell.Number(deals.Count, 3) },
            new[] { XlsxCell.Text("КП отправлено / в работе", 3), XlsxCell.Number(deals.Count(IsKpStage), 3) },
            new[] { XlsxCell.Text("Передано в ERP", 3), XlsxCell.Number(deals.Count(IsErpStage), 3) },
            new[] { XlsxCell.Text("Конверсия в КП", 3), XlsxCell.Number(deals.Count == 0 ? 0 : (double)deals.Count(IsKpStage) / deals.Count, 4) },
            new[] { XlsxCell.Text("Конверсия в ERP", 3), XlsxCell.Number(deals.Count == 0 ? 0 : (double)deals.Count(IsErpStage) / deals.Count, 4) },
            Array.Empty<XlsxCell>(),
            new[] { XlsxCell.Text("Стадия", 1), XlsxCell.Text("Сделок", 1) }
        };

        foreach (var stage in deals.GroupBy(deal => deal.StageName).OrderByDescending(group => group.Count()))
        {
            rows.Add(new[] { XlsxCell.Text(stage.Key, 3), XlsxCell.Number(stage.Count(), 3) });
        }

        return new XlsxSheet("Итоги", rows, new double[] { 34, 16, 16 });
    }

    private XlsxSheet BuildManagersSheet(IReadOnlyList<AnalyticsDeal> deals)
    {
        var managerStats = deals
            .GroupBy(deal => deal.AssignedByName)
            .Select(group =>
            {
                var total = group.Count();
                var kp = group.Count(IsKpStage);
                var erp = group.Count(IsErpStage);
                return new ManagerStats(group.Key, total, kp, erp);
            })
            .OrderByDescending(stat => stat.Total)
            .ToArray();

        var topConversionStyles = managerStats
            .Where(stat => stat.Total > 0)
            .OrderByDescending(stat => stat.KpConversion)
            .ThenByDescending(stat => stat.Total)
            .Take(3)
            .Select((stat, index) => new { stat.Name, Style = index switch { 0 => 5, 1 => 6, _ => 7 } })
            .ToDictionary(x => x.Name, x => x.Style, StringComparer.OrdinalIgnoreCase);

        var rows = new List<IReadOnlyList<XlsxCell>>
        {
            new[]
            {
                XlsxCell.Text("Менеджер", 1),
                XlsxCell.Text("Всего", 1),
                XlsxCell.Text("КП", 1),
                XlsxCell.Text("ERP", 1),
                XlsxCell.Text("Конверсия КП", 1),
                XlsxCell.Text("Конверсия ERP", 1)
            }
        };

        foreach (var manager in managerStats)
        {
            var conversionStyle = topConversionStyles.TryGetValue(manager.Name, out var style) ? style : 4;
            rows.Add(new[]
            {
                XlsxCell.Text(manager.Name, 3),
                XlsxCell.Number(manager.Total, 3),
                XlsxCell.Number(manager.Kp, 3),
                XlsxCell.Number(manager.Erp, 3),
                XlsxCell.Number(manager.KpConversion, conversionStyle),
                XlsxCell.Number(manager.ErpConversion, 4)
            });
        }

        return new XlsxSheet("Менеджеры", rows, new double[] { 28, 12, 12, 12, 16, 16 });
    }

    private ChartDataResult BuildChartDataSheet(IReadOnlyList<AnalyticsDeal> deals, IReadOnlyList<DateTime> dates)
    {
        var rows = new List<IReadOnlyList<XlsxCell>>();

        var pieStart = rows.Count + 1;
        rows.Add(new[] { XlsxCell.Text("Менеджер", 1), XlsxCell.Text("Конверсия КП", 1) });
        var managerStats = deals
            .GroupBy(deal => deal.AssignedByName)
            .Select(group =>
            {
                var total = group.Count();
                return new ManagerStats(group.Key, total, group.Count(IsKpStage), group.Count(IsErpStage));
            })
            .Where(stat => stat.Total > 0)
            .OrderByDescending(stat => stat.KpConversion)
            .ToArray();
        var pieStats = managerStats.Where(stat => stat.KpConversion > 0).ToArray();
        foreach (var stat in pieStats)
        {
            rows.Add(new[] { XlsxCell.Text(stat.Name, 3), XlsxCell.Number(stat.KpConversion, 4) });
        }
        var pieEnd = rows.Count;

        rows.Add(Array.Empty<XlsxCell>());
        var lineStart = rows.Count + 1;
        var stages = _crmConfig.StageNames
            .Select(pair => new StageInfo(pair.Key, pair.Value))
            .Select(stage => new { Stage = stage, Order = GetTargetChartStageOrder(stage.Name) })
            .Where(item => item.Order is not null)
            .OrderBy(item => item.Order)
            .Select(item => item.Stage)
            .ToArray();
        var lineHeader = new List<XlsxCell> { XlsxCell.Text("Дата", 1) };
        lineHeader.AddRange(stages.Select(stage => XlsxCell.Text(stage.Name, 1)));
        rows.Add(lineHeader);
        foreach (var date in dates)
        {
            var cells = new List<XlsxCell> { XlsxCell.Text(date.ToString("dd.MM", CultureInfo.InvariantCulture), 3) };
            cells.AddRange(stages.Select(stage => XlsxCell.Number(deals.Count(deal => deal.CreatedAt.Date <= date.Date && SameStage(deal.StageId, stage.Id)), 3)));
            rows.Add(cells);
        }
        var lineEnd = rows.Count;

        rows.Add(Array.Empty<XlsxCell>());
        var funnelStart = rows.Count + 1;
        var funnelSeriesNames = stages.Select(stage => stage.Name).ToArray();
        var funnelHeader = new List<XlsxCell> { XlsxCell.Text("Стадия", 1) };
        funnelHeader.AddRange(funnelSeriesNames.Select(name => XlsxCell.Text(name, 1)));
        rows.Add(funnelHeader);
        for (var stageIndex = 0; stageIndex < stages.Length; stageIndex++)
        {
            var cells = new List<XlsxCell> { XlsxCell.Text(stages[stageIndex].Name, 3) };
            for (var seriesIndex = 0; seriesIndex < stages.Length; seriesIndex++)
            {
                cells.Add(seriesIndex == stageIndex
                    ? XlsxCell.Number(deals.Count(deal => SameStage(deal.StageId, stages[stageIndex].Id)), 3)
                    : XlsxCell.Text(""));
            }

            rows.Add(cells);
        }
        var funnelEnd = rows.Count;

        rows.Add(Array.Empty<XlsxCell>());
        var leadersStart = rows.Count + 1;
        var leaderStats = managerStats.Take(5).ToArray();
        var leaderSeriesNames = leaderStats.Select(stat => stat.Name).ToArray();
        var leaderHeader = new List<XlsxCell> { XlsxCell.Text("Менеджер", 1) };
        leaderHeader.AddRange(leaderSeriesNames.Select(name => XlsxCell.Text(name, 1)));
        rows.Add(leaderHeader);
        for (var statIndex = 0; statIndex < leaderStats.Length; statIndex++)
        {
            var cells = new List<XlsxCell> { XlsxCell.Text(leaderStats[statIndex].Name, 3) };
            for (var seriesIndex = 0; seriesIndex < leaderStats.Length; seriesIndex++)
            {
                cells.Add(seriesIndex == statIndex
                    ? XlsxCell.Number(leaderStats[statIndex].KpConversion, 4)
                    : XlsxCell.Text(""));
            }

            rows.Add(cells);
        }
        var leadersEnd = rows.Count;

        var sheet = new XlsxSheet("_chartdata", rows, new double[] { 28, 16, 16, 16, 16, 16, 16, 16 }, Hidden: true);
        return new ChartDataResult(
            sheet,
            pieStart,
            pieEnd,
            lineStart,
            lineEnd,
            funnelStart,
            funnelEnd,
            leadersStart,
            leadersEnd,
            stages.Select(stage => stage.Name).ToArray(),
            funnelSeriesNames,
            leaderSeriesNames);
    }

    private static XlsxSheet BuildChartsSheet(ChartDataResult data)
    {
        var charts = new List<XlsxChart>();
        if (data.PieEnd > data.PieStart)
        {
            charts.Add(new XlsxChart(
                "Конверсия КП по менеджерам",
                XlsxChartType.Pie,
                new[] { new XlsxChartSeries("Конверсия КП", Range("_chartdata", 1, data.PieStart + 1, 1, data.PieEnd), Range("_chartdata", 2, data.PieStart + 1, 2, data.PieEnd)) },
                0,
                0,
                8,
                16,
                ShowValueLabels: true,
                LabelFormat: "0.00%"));
        }

        if (data.LineEnd > data.LineStart)
        {
            var series = Enumerable.Range(0, data.StageNames.Count)
                .Select(index => new XlsxChartSeries(
                    data.StageNames[index],
                    Range("_chartdata", 1, data.LineStart + 1, 1, data.LineEnd),
                    Range("_chartdata", index + 2, data.LineStart + 1, index + 2, data.LineEnd)))
                .ToArray();
            charts.Add(new XlsxChart("Динамика воронки по стадиям", XlsxChartType.Line, series, 8, 0, 20, 16, LegendPosition: "b"));
        }

        if (data.FunnelEnd > data.FunnelStart)
        {
            var series = Enumerable.Range(0, data.FunnelSeriesNames.Count)
                .Select(index => new XlsxChartSeries(
                    data.FunnelSeriesNames[index],
                    Range("_chartdata", 1, data.FunnelStart + 1, 1, data.FunnelEnd),
                    Range("_chartdata", index + 2, data.FunnelStart + 1, index + 2, data.FunnelEnd)))
                .ToArray();
            charts.Add(new XlsxChart(
                "Воронка по стадиям",
                XlsxChartType.Bar,
                series,
                0,
                17,
                8,
                33,
                ShowValueLabels: true,
                ReverseCategories: true));
        }

        if (data.LeadersEnd > data.LeadersStart)
        {
            var series = Enumerable.Range(0, data.LeaderSeriesNames.Count)
                .Select(index => new XlsxChartSeries(
                    data.LeaderSeriesNames[index],
                    Range("_chartdata", 1, data.LeadersStart + 1, 1, data.LeadersEnd),
                    Range("_chartdata", index + 2, data.LeadersStart + 1, index + 2, data.LeadersEnd)))
                .ToArray();
            charts.Add(new XlsxChart(
                "Рейтинг конверсии КП (топ-5)",
                XlsxChartType.Column,
                series,
                8,
                17,
                20,
                33,
                ShowValueLabels: true,
                LabelFormat: "0.00%"));
        }

        return new XlsxSheet("Диаграммы", Array.Empty<IReadOnlyList<XlsxCell>>(), Charts: charts);
    }

    private static string Range(string sheetName, int columnStart, int rowStart, int columnEnd, int rowEnd)
    {
        return $"'{sheetName}'!${ColumnName(columnStart)}${rowStart}:${ColumnName(columnEnd)}${rowEnd}";
    }

    private static string ColumnName(int column)
    {
        var name = "";
        while (column > 0)
        {
            column--;
            name = (char)('A' + column % 26) + name;
            column /= 26;
        }

        return name;
    }

    private string GetMappedDisplayValue(JsonElement item, string logicalName, IReadOnlyDictionary<string, FieldMetadata> metadata)
    {
        var rawValues = GetMappedRawValues(item, logicalName);
        if (rawValues.Count == 0)
        {
            return "";
        }

        if (metadata.TryGetValue(logicalName, out var field) && string.Equals(field.Type, "enumeration", StringComparison.OrdinalIgnoreCase))
        {
            return string.Join(", ", rawValues
                .Select(value => field.Items.TryGetValue(value, out var name) ? name : CleanFalse(value))
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Distinct(StringComparer.OrdinalIgnoreCase));
        }

        return string.Join(", ", rawValues
            .Select(CleanFalse)
            .Where(value => !string.IsNullOrWhiteSpace(value))
            .Distinct(StringComparer.OrdinalIgnoreCase));
    }

    private IReadOnlyList<string> GetMappedRawValues(JsonElement item, string logicalName)
    {
        return _crmConfig.FieldCodes.TryGetValue(logicalName, out var field)
            ? ExtractValues(item.TryGetProperty(field, out var value) ? value : default)
            : Array.Empty<string>();
    }

    private static IReadOnlyList<string> ExtractValues(JsonElement element)
    {
        if (element.ValueKind == JsonValueKind.Array)
        {
            return element.EnumerateArray()
                .Select(BitrixClient.GetString)
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .ToArray();
        }

        var value = BitrixClient.GetString(element);
        return string.IsNullOrWhiteSpace(value) ? Array.Empty<string>() : new[] { value };
    }

    private static IReadOnlyList<string> ExtractContactIds(JsonElement item)
    {
        var ids = new List<string>();
        if (item.TryGetProperty("CONTACT_ID", out var contactId))
        {
            ids.AddRange(ExtractValues(contactId));
        }

        if (item.TryGetProperty("CONTACT_IDS", out var contactIds))
        {
            ids.AddRange(ExtractValues(contactIds));
        }

        return ids.Where(value => !string.IsNullOrWhiteSpace(value)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    }

    private static ContactInfo ParseContact(JsonElement item)
    {
        var fullName = string.Join(" ", new[]
        {
            GetString(item, "LAST_NAME"),
            GetString(item, "NAME"),
            GetString(item, "SECOND_NAME")
        }.Where(value => !string.IsNullOrWhiteSpace(value))).Trim();

        return new ContactInfo(
            fullName,
            ExtractMultiFieldValues(item, "PHONE"),
            ExtractMultiFieldValues(item, "EMAIL"),
            GetString(item, "COMPANY_TITLE"));
    }

    private static IReadOnlyList<string> ExtractMultiFieldValues(JsonElement item, string property)
    {
        if (!item.TryGetProperty(property, out var element) || element.ValueKind != JsonValueKind.Array)
        {
            return Array.Empty<string>();
        }

        return element.EnumerateArray()
            .Select(value => GetString(value, "VALUE"))
            .Where(value => !string.IsNullOrWhiteSpace(value))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    private static string FormatContact(ContactInfo contact)
    {
        var parts = new List<string>();
        if (!string.IsNullOrWhiteSpace(contact.Name))
        {
            parts.Add(contact.Name);
        }

        if (contact.Phones.Count > 0)
        {
            parts.Add(string.Join(", ", contact.Phones));
        }

        if (contact.Emails.Count > 0)
        {
            parts.Add(string.Join(", ", contact.Emails));
        }

        if (!string.IsNullOrWhiteSpace(contact.Company))
        {
            parts.Add(contact.Company);
        }

        return string.Join(", ", parts);
    }

    private string GetStageName(string stageId)
    {
        return _crmConfig.StageNames.TryGetValue(stageId, out var name) && !string.IsNullOrWhiteSpace(name)
            ? name
            : stageId;
    }

    private string GetUserName(int userId)
    {
        return _userNames.TryGetValue(userId, out var name) && !string.IsNullOrWhiteSpace(name)
            ? name
            : userId == 0 ? "Без ответственного" : $"User #{userId}";
    }

    private static bool SameStage(string left, string right)
    {
        return string.Equals(left, right, StringComparison.OrdinalIgnoreCase);
    }

    private static int? GetTargetChartStageOrder(string stageName)
    {
        var value = Normalize(stageName);
        if (value.Contains("отказ", StringComparison.Ordinal))
        {
            return 0;
        }

        if (value.Contains("квалифиц", StringComparison.Ordinal))
        {
            return 1;
        }

        if (value.Contains("кп", StringComparison.Ordinal) && value.Contains("отправ", StringComparison.Ordinal))
        {
            return 2;
        }

        if (value.Contains("передано", StringComparison.Ordinal)
            && (value.Contains("1с", StringComparison.Ordinal) || value.Contains("1c", StringComparison.Ordinal)))
        {
            return 3;
        }

        return null;
    }

    private static bool IsKpStage(AnalyticsDeal deal)
    {
        return IsKpStageName(deal.StageName);
    }

    private static bool IsErpStage(AnalyticsDeal deal)
    {
        return IsErpStageName(deal.StageName);
    }

    private static bool IsLeadOrRefusalStage(string stageName)
    {
        var value = Normalize(stageName);
        return value.Equals("лид", StringComparison.Ordinal)
            || value.Contains("отказ", StringComparison.Ordinal);
    }

    private static bool IsHiddenMovementStage(string stageName)
    {
        var value = Normalize(stageName);
        return value.Contains("мусор", StringComparison.Ordinal)
            || (value.Contains("в работе", StringComparison.Ordinal)
                && (value.Contains("1с", StringComparison.Ordinal) || value.Contains("1c", StringComparison.Ordinal)));
    }

    private static bool IsKpStageName(string stageName)
    {
        var value = Normalize(stageName);
        return value.Contains("кп", StringComparison.Ordinal) || value.Contains("коммер", StringComparison.Ordinal);
    }

    private static bool IsErpStageName(string stageName)
    {
        var value = Normalize(stageName);
        return value.Contains("erp", StringComparison.Ordinal) || value.Contains("1с", StringComparison.Ordinal) || value.Contains("1c", StringComparison.Ordinal);
    }

    private static string Normalize(string value)
    {
        return (value ?? "").Trim().ToLowerInvariant().Replace('ё', 'е');
    }

    private static IReadOnlyList<double> BuildWidths(int count, double first, double other)
    {
        return Enumerable.Range(0, count).Select(index => index == 0 ? first : other).ToArray();
    }

    private static string FirstNonEmpty(params string[] values)
    {
        return values.FirstOrDefault(value => !string.IsNullOrWhiteSpace(value)) ?? "";
    }

    private static IReadOnlyList<string> FirstNonEmptyValues(params IReadOnlyList<string>[] values)
    {
        return values.FirstOrDefault(value => value.Count > 0) ?? Array.Empty<string>();
    }

    private static string CleanLocationValues(IReadOnlyList<string> values, IReadOnlyDictionary<string, string> bitrixNames)
    {
        return string.Join(", ", values
            .Select(value => ResolveLocationValue(value, bitrixNames))
            .Where(value => !string.IsNullOrWhiteSpace(value))
            .Distinct(StringComparer.OrdinalIgnoreCase));
    }

    private static string ResolveLocationValue(string value, IReadOnlyDictionary<string, string> bitrixNames)
    {
        value = CleanFalse(value).Trim();
        if (string.IsNullOrWhiteSpace(value))
        {
            return "";
        }

        if (bitrixNames.TryGetValue(value, out var bitrixName) && !string.IsNullOrWhiteSpace(bitrixName))
        {
            return bitrixName;
        }

        if (KnownLocationNames.TryGetValue(value, out var knownName))
        {
            return knownName;
        }

        if (value == "243")
        {
            return "Московская область";
        }

        return IsNumeric(value) ? "" : value;
    }

    private static string CleanFalse(string value)
    {
        return string.Equals(value, "false", StringComparison.OrdinalIgnoreCase) || value == "0"
            ? ""
            : value;
    }

    private static bool IsNumeric(string value)
    {
        return value.All(char.IsDigit);
    }

    private static string FormatDate(DateTime value)
    {
        return value == DateTime.MinValue
            ? ""
            : value.ToString("dd.MM.yyyy HH:mm", CultureInfo.InvariantCulture);
    }

    private static string GetString(JsonElement item, string propertyName)
    {
        return item.ValueKind == JsonValueKind.Object && item.TryGetProperty(propertyName, out var value) ? BitrixClient.GetString(value) : "";
    }

    private static int ParseInt(string value)
    {
        return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed) ? parsed : 0;
    }

    private static DateTime ParseDate(string value)
    {
        return DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out var parsed)
            ? parsed
            : DateTime.MinValue;
    }

    private sealed record StageInfo(string Id, string Name);

    private sealed record StageMovementEvent(string DealId, int TypeId, string StageId, DateTime EventAt)
    {
        public bool IsCreation => TypeId == 1;
    }

    private sealed record ManagerDeals(int AssignedById, string AssignedByName, IReadOnlyList<AnalyticsDeal> Deals);

    private sealed record ManagerStats(string Name, int Total, int Kp, int Erp)
    {
        public double KpConversion => Total == 0 ? 0 : (double)Kp / Total;
        public double ErpConversion => Total == 0 ? 0 : (double)Erp / Total;
    }

    private sealed record ManagerEfficiencyDaily(
        string ManagerName,
        DateTime Date,
        double Index,
        double ResultScore,
        double ActivityScore,
        double ArrivalScore,
        int Source,
        int Kp,
        int Erp,
        double ActivityRaw,
        int Arrival);

    private sealed record FieldMetadata(
        string Code,
        string Type,
        IReadOnlyDictionary<string, string> Items,
        int IblockId);

    private sealed record ContactInfo(
        string Name,
        IReadOnlyList<string> Phones,
        IReadOnlyList<string> Emails,
        string Company);

    private sealed record ChartDataResult(
        XlsxSheet Sheet,
        int PieStart,
        int PieEnd,
        int LineStart,
        int LineEnd,
        int FunnelStart,
        int FunnelEnd,
        int LeadersStart,
        int LeadersEnd,
        IReadOnlyList<string> StageNames,
        IReadOnlyList<string> FunnelSeriesNames,
        IReadOnlyList<string> LeaderSeriesNames);

    private sealed class AnalyticsDeal
    {
        public string Id { get; init; } = "";
        public string Title { get; init; } = "";
        public int AssignedById { get; init; }
        public string AssignedByName { get; init; } = "";
        public string StageId { get; init; } = "";
        public string StageName { get; init; } = "";
        public DateTime CreatedAt { get; init; }
        public DateTime ModifiedAt { get; init; }
        public string ContactName { get; init; } = "";
        public IReadOnlyList<string> ContactIds { get; init; } = Array.Empty<string>();
        public string ContactText { get; set; } = "";
        public IReadOnlyList<string> LocationRawValues { get; init; } = Array.Empty<string>();
        public string Location { get; set; } = "";
        public string Activity { get; init; } = "";
    }

    private static readonly IReadOnlyDictionary<string, string> KnownLocationNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
    {
        ["82"] = "г. Москва",
        ["128"] = "Рязанская область",
        ["132"] = "Белгородская область",
        ["139"] = "Воронежская область",
        ["140"] = "Липецкая область",
        ["148"] = "Республика Татарстан",
        ["151"] = "Чувашская Республика",
        ["223"] = "Ставропольский край",
        ["224"] = "Астраханская область",
        ["231"] = "Республика Адыгея",
        ["232"] = "Республика Дагестан",
        ["233"] = "Республика Ингушетия",
        ["236"] = "Республика Северная Осетия - Алания"
    };
}
