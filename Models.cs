using System.Text.Json.Serialization;

namespace BitrixLeadImporter;

internal enum ImportStatus
{
    Pending,
    Invalid,
    DuplicateInFile,
    DuplicateInBitrix,
    Ready,
    Created,
    Error
}

internal sealed class LeadRow
{
    public int RowNumber { get; init; }
    public Dictionary<string, string> RawValues { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    public string CompanyName { get; set; } = "";
    public string Inn { get; set; } = "";
    public string Ogrn { get; set; } = "";
    public string Okved { get; set; } = "";
    public string CompanyType { get; set; } = "";
    public string ContactName { get; set; } = "";
    public string Phone { get; set; } = "";
    public string Email { get; set; } = "";
    public string Address { get; set; } = "";
    public string Region { get; set; } = "";
    public string City { get; set; } = "";
    public string Website { get; set; } = "";
    public string Source { get; set; } = "";
    public string Comment { get; set; } = "";
    public string Activity { get; set; } = "";
    public ImportStatus Status { get; set; } = ImportStatus.Pending;
    public string StatusDetails { get; set; } = "";
    public string BitrixDealId { get; set; } = "";

    public string Title => FirstNonEmpty(CompanyName, ContactName, Phone, Email, $"Строка {RowNumber}");
    public string PrimaryEmail => LeadNormalizer.ExtractEmails(Email).FirstOrDefault() ?? "";
    public string PrimaryPhone => LeadNormalizer.ExtractPhones(Phone).FirstOrDefault() ?? "";

    public string DuplicateKey
    {
        get
        {
            var phone = PrimaryPhone;
            if (!string.IsNullOrWhiteSpace(phone)) return $"phone:{phone}";
            var email = PrimaryEmail;
            if (!string.IsNullOrWhiteSpace(email)) return $"email:{email}";
            return "";
        }
    }

    private static string FirstNonEmpty(params string[] values)
    {
        return values.FirstOrDefault(x => !string.IsNullOrWhiteSpace(x))?.Trim() ?? "";
    }
}

internal sealed record LeadReadOptions(int? StartRow = null, int? EndRow = null, string SheetName = "");

internal sealed record SheetRow(int RowNumber, List<string> Values);

internal sealed record SheetInfo(string Name, string Id)
{
    public override string ToString() => Name;
}

internal sealed record BitrixUser(int Id, string Name)
{
    public override string ToString() => Name;
}

internal sealed record CrmFieldInfo(
    string Code,
    string Type,
    IReadOnlyDictionary<string, string> Items,
    int IblockId = 0,
    string IblockTypeId = "")
{
    public bool IsListLike => Items.Count > 0;
}

internal sealed record ResolvedCrmConfig(
    int CategoryId,
    string StageId,
    IReadOnlyDictionary<string, CrmFieldInfo> Fields,
    IReadOnlyDictionary<string, string> StageNames,
    IReadOnlyList<string> Warnings)
{
    public IReadOnlyDictionary<string, string> FieldCodes =>
        Fields.ToDictionary(pair => pair.Key, pair => pair.Value.Code, StringComparer.OrdinalIgnoreCase);

    public IReadOnlyList<string> RegionNames =>
        Fields.TryGetValue("Region", out var field)
            ? field.Items.Values.OrderBy(value => value, StringComparer.CurrentCultureIgnoreCase).ToArray()
            : Array.Empty<string>();
}

internal sealed class ImportLogEntry
{
    public string ImportedAt { get; set; } = "";
    public string ExcelFile { get; set; } = "";
    public string ManagerName { get; set; } = "";
    public int ManagerId { get; set; }
    public int TotalRows { get; set; }
    public int CreatedRows { get; set; }
    public int SkippedRows { get; set; }
    public List<string> DealIds { get; set; } = [];
}

internal sealed class AppSettings
{
    public string BitrixWebhook { get; set; } = "";
    public string SourceKind { get; set; } = "GoogleSheets";
    public string GoogleSheetsUrl { get; set; } = "https://docs.google.com/spreadsheets/d/1kdrrgyOx-yqWdarshRSxY2RGUa-NEFPo7fQGol34QAA/edit?gid=1320105880#gid=1320105880";
    public string LocalXlsxPath { get; set; } = "";
    public string SelectedSheetName { get; set; } = "";
    public int StartRow { get; set; }
    public int EndRow { get; set; }
    public string RegionFilter { get; set; } = "";
    public int SelectedManagerId { get; set; }
    public string SelectedManagerName { get; set; } = "";
    public string DealCategoryName { get; set; } = "Новые клиенты";
    public string DealStageName { get; set; } = "Лид";
    public int? DealCategoryId { get; set; }
    public string DealStageId { get; set; } = "";
    public string AnalyticsGoogleSpreadsheetId { get; set; } = "1Iev2TXo4hoyyAKFlgf-mQg1IRwJmKy5FRUpF7LewM7Y";
    public string GoogleServiceAccountJson { get; set; } = "";
    public string GoogleServiceAccountJsonPath { get; set; } = "";
    public int BatchSize { get; set; } = 40;
    public bool CheckStandardCommunications { get; set; } = true;
    public Dictionary<string, string[]> ColumnAliases { get; set; } = SettingsDefaults.BuildColumnAliases();
    public Dictionary<string, CrmFieldMapping> DealFields { get; set; } = SettingsDefaults.BuildDealFields();
}

internal sealed class CrmFieldMapping
{
    public string BitrixField { get; set; } = "";
    public string[] Labels { get; set; } = [];
}

internal static class SettingsDefaults
{
    public static Dictionary<string, string[]> BuildColumnAliases()
    {
        return new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase)
        {
            ["CompanyName"] = ["Компания", "Организация", "Название компании", "Наименование", "Юр. лицо", "Контрагент"],
            ["Inn"] = ["ИНН"],
            ["Ogrn"] = ["ОГРН", "ОГРНИП"],
            ["Okved"] = ["ОКВЭД", "Основной ОКВЭД", "Код ОКВЭД"],
            ["CompanyType"] = ["Тип компании", "Тип", "Формат", "Категория"],
            ["ContactName"] = ["ФИО", "Контакт", "Контактное лицо", "Клиент", "Имя", "ФИ", "Руководство", "Руководитель"],
            ["Phone"] = ["Телефон", "Телефон 1", "Номер", "Мобильный", "Тел", "Phone", "Сотовые"],
            ["Email"] = ["Email", "E-mail", "Почта", "Электронная почта", "Электронная почта / мессенджер", "Электронный адрес"],
            ["Address"] = ["Адрес", "Юридический адрес", "Местонахождение организации", "Адрес организации", "Адрес (место нахождения)"],
            ["Region"] = ["Регион", "Регион РФ", "Регионы РФ", "Область", "Край", "Республика", "Субъект РФ", "Регион / Область", "Местонахождение организации", "Местоположение организации"],
            ["City"] = ["Город", "Населенный пункт"],
            ["Website"] = ["Сайт", "Web", "Website", "WWW"],
            ["Source"] = ["Источник", "Источник получения лида", "База", "Канал"],
            ["Comment"] = ["Комментарий", "Комментарий о клиенте", "Примечание", "Описание", "Защита", "Статус", "Итог"],
            ["Activity"] = ["Деятельность", "Деятельность компании", "Сфера", "Вид деятельности", "Тип компании"]
        };
    }

    public static Dictionary<string, CrmFieldMapping> BuildDealFields()
    {
        return new Dictionary<string, CrmFieldMapping>(StringComparer.OrdinalIgnoreCase)
        {
            ["ContactName"] = new() { Labels = ["ФИО", "Контактное лицо", "Клиент"] },
            ["Inn"] = new() { Labels = ["ИНН"] },
            ["Ogrn"] = new() { Labels = ["ОГРН", "ОГРНИП"] },
            ["Okved"] = new() { Labels = ["ОКВЭД"] },
            ["CompanyType"] = new() { Labels = ["Тип компании"] },
            ["Phone"] = new() { Labels = ["Телефон"] },
            ["Email"] = new() { Labels = ["Электронная почта / мессенджер", "Email", "E-mail", "Почта"] },
            ["Address"] = new() { Labels = ["Юридический адрес", "Адрес"] },
            ["Region"] = new() { BitrixField = "UF_CRM_1783418318", Labels = ["Регион РФ", "Регионы РФ", "Регион"] },
            ["City"] = new() { Labels = ["Город"] },
            ["Website"] = new() { Labels = ["Сайт"] },
            ["Source"] = new() { Labels = ["Источник получения лида", "Источник"] },
            ["Activity"] = new() { Labels = ["Деятельность компании", "Деятельность"] },
            ["Comment"] = new() { BitrixField = "COMMENTS", Labels = ["Комментарий о клиенте", "Комментарий"] }
        };
    }
}

internal static partial class LeadNormalizer
{
    public static IReadOnlyList<string> ExtractPhones(string value)
    {
        return PhoneCandidatePattern().Matches(value ?? "")
            .SelectMany(match => ExtractRussianPhonesFromDigits(new string(match.Value.Where(char.IsDigit).ToArray())))
            .Where(x => !string.IsNullOrWhiteSpace(x))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    public static IReadOnlyList<string> ExtractEmails(string value)
    {
        return SplitMultiValue(value)
            .Select(x => x.Trim().ToLowerInvariant())
            .Where(x => x.Contains('@') && x.Contains('.'))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    public static string NormalizePhone(string value)
    {
        var digits = new string(value.Where(char.IsDigit).ToArray());
        if (digits.Length == 11 && (digits[0] == '8' || digits[0] == '7'))
        {
            digits = "7" + digits[1..];
        }
        else if (digits.Length == 10)
        {
            digits = "7" + digits;
        }

        return digits.Length == 11 && digits[0] == '7' ? "+" + digits : "";
    }

    private static IEnumerable<string> ExtractRussianPhonesFromDigits(string digits)
    {
        var index = 0;
        while (digits.Length - index >= 10)
        {
            var remaining = digits.Length - index;
            var take = remaining >= 11 && (digits[index] == '7' || digits[index] == '8') ? 11 : 10;
            var phone = NormalizePhone(digits.Substring(index, take));
            if (!string.IsNullOrWhiteSpace(phone))
            {
                yield return phone;
            }

            index += take;
        }
    }

    [System.Text.RegularExpressions.GeneratedRegex(@"\+?\d[\d\s\-\(\)]{8,}\d", System.Text.RegularExpressions.RegexOptions.Compiled)]
    private static partial System.Text.RegularExpressions.Regex PhoneCandidatePattern();

    private static IEnumerable<string> SplitMultiValue(string value)
    {
        return (value ?? "")
            .Split([';', ',', '\n', '\r', '\t'], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
    }
}
