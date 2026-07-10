using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace BitrixLeadImporter;

internal sealed class XlsxLeadReader
{
    private static readonly Regex CellRefPattern = new(@"^([A-Z]+)(\d+)$", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    public IReadOnlyList<LeadRow> Read(string filePath, AppSettings settings)
    {
        return Read(filePath, settings, new LeadReadOptions());
    }

    public IReadOnlyList<SheetInfo> ListSheets(string filePath)
    {
        ValidateXlsxFile(filePath);

        using var archive = ZipFile.OpenRead(filePath);
        var workbook = ReadXml(archive, "xl/workbook.xml");
        var rels = ReadXml(archive, "xl/_rels/workbook.xml.rels");
        return ReadWorkbookSheets(workbook, rels);
    }

    public IReadOnlyList<LeadRow> Read(string filePath, AppSettings settings, LeadReadOptions options)
    {
        ValidateXlsxFile(filePath);

        using var archive = ZipFile.OpenRead(filePath);
        var workbook = ReadXml(archive, "xl/workbook.xml");
        var rels = ReadXml(archive, "xl/_rels/workbook.xml.rels");
        var sharedStrings = ReadSharedStrings(archive);
        var dateStyleIndexes = ReadDateStyleIndexes(archive);
        var worksheetPath = ResolveWorksheetPath(workbook, rels, options.SheetName);
        var rows = ReadWorksheetRows(archive, worksheetPath, sharedStrings, dateStyleIndexes);
        return MapRows(rows, settings, options);
    }

    private static void ValidateXlsxFile(string filePath)
    {
        if (!File.Exists(filePath))
        {
            throw new FileNotFoundException("Excel-файл не найден.", filePath);
        }

        if (!string.Equals(Path.GetExtension(filePath), ".xlsx", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException("Поддерживается формат .xlsx. Если файл в .xls, открой его в Excel и сохрани как .xlsx.");
        }
    }

    private static XDocument ReadXml(ZipArchive archive, string path)
    {
        var entry = archive.GetEntry(path) ?? throw new InvalidOperationException($"В .xlsx не найден файл {path}.");
        using var stream = entry.Open();
        return XDocument.Load(stream);
    }

    private static IReadOnlyList<SheetInfo> ReadWorkbookSheets(XDocument workbook, XDocument rels)
    {
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        XNamespace relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace pkgRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";

        var relationships = rels.Root?
            .Elements(pkgRelNs + "Relationship")
            .ToDictionary(
                x => x.Attribute("Id")?.Value ?? "",
                x => NormalizeWorksheetPath(x.Attribute("Target")?.Value ?? ""),
                StringComparer.OrdinalIgnoreCase) ?? [];

        return workbook.Root?
            .Element(ns + "sheets")?
            .Elements(ns + "sheet")
            .Select(sheet =>
            {
                var name = sheet.Attribute("name")?.Value ?? "";
                var relationshipId = sheet.Attribute(relNs + "id")?.Value ?? "";
                return new SheetInfo(name, relationships.TryGetValue(relationshipId, out var path) ? path : "");
            })
            .Where(x => !string.IsNullOrWhiteSpace(x.Name) && !string.IsNullOrWhiteSpace(x.Id))
            .ToArray() ?? [];
    }

    private static string ResolveWorksheetPath(XDocument workbook, XDocument rels, string sheetName)
    {
        var sheets = ReadWorkbookSheets(workbook, rels);
        if (sheets.Count == 0)
        {
            throw new InvalidOperationException("В .xlsx не найден ни один лист.");
        }

        if (string.IsNullOrWhiteSpace(sheetName))
        {
            return sheets[0].Id;
        }

        var selectedSheet = sheets.FirstOrDefault(x => string.Equals(x.Name, sheetName, StringComparison.OrdinalIgnoreCase));
        if (selectedSheet is null)
        {
            throw new InvalidOperationException($"В .xlsx не найден лист \"{sheetName}\".");
        }

        return selectedSheet.Id;
    }

    private static string NormalizeWorksheetPath(string target)
    {
        target = target.TrimStart('/');
        return target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase)
            ? target
            : "xl/" + target;
    }

    private static List<string> ReadSharedStrings(ZipArchive archive)
    {
        var entry = archive.GetEntry("xl/sharedStrings.xml");
        if (entry is null)
        {
            return [];
        }

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        return doc.Root?
            .Elements(ns + "si")
            .Select(si => string.Concat(si.Descendants(ns + "t").Select(t => t.Value)))
            .ToList() ?? [];
    }

    private static HashSet<int> ReadDateStyleIndexes(ZipArchive archive)
    {
        var entry = archive.GetEntry("xl/styles.xml");
        if (entry is null)
        {
            return [];
        }

        using var stream = entry.Open();
        var doc = XDocument.Load(stream);
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var customDateFormats = doc.Root?
            .Element(ns + "numFmts")?
            .Elements(ns + "numFmt")
            .Where(x => IsDateFormat(x.Attribute("formatCode")?.Value ?? ""))
            .Select(x => int.Parse(x.Attribute("numFmtId")?.Value ?? "0", CultureInfo.InvariantCulture))
            .ToHashSet() ?? [];

        var builtInDateFormats = new HashSet<int> { 14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47 };
        var result = new HashSet<int>();
        var xfs = doc.Root?.Element(ns + "cellXfs")?.Elements(ns + "xf").ToList() ?? [];
        for (var index = 0; index < xfs.Count; index++)
        {
            var id = int.Parse(xfs[index].Attribute("numFmtId")?.Value ?? "0", CultureInfo.InvariantCulture);
            if (builtInDateFormats.Contains(id) || customDateFormats.Contains(id))
            {
                result.Add(index);
            }
        }

        return result;
    }

    private static bool IsDateFormat(string formatCode)
    {
        var value = formatCode.ToLowerInvariant();
        return value.Contains('d') || value.Contains('y') || value.Contains("m/") || value.Contains("/m") || value.Contains("м");
    }

    internal static IReadOnlyList<LeadRow> MapRows(IReadOnlyList<SheetRow> rows, AppSettings settings, LeadReadOptions options)
    {
        if (rows.Count == 0)
        {
            return [];
        }

        var headerIndex = FindHeaderRowIndex(rows, settings);
        var hasHeader = headerIndex >= 0;
        var headers = hasHeader
            ? rows[headerIndex].Values
            : BuildGenericHeaders(rows);
        var fieldByColumn = hasHeader
            ? BuildFieldMap(headers, settings)
            : InferFieldMap(rows, options);
        var firstDataIndex = hasHeader
            ? headerIndex + 1
            : FindFirstDataRowIndex(rows, options);
        var result = new List<LeadRow>();

        for (var rowIndex = firstDataIndex; rowIndex < rows.Count; rowIndex++)
        {
            var sheetRow = rows[rowIndex];
            if (options.StartRow is { } startRow && sheetRow.RowNumber < startRow)
            {
                continue;
            }

            if (options.EndRow is { } endRow && sheetRow.RowNumber > endRow)
            {
                continue;
            }

            var row = sheetRow.Values;
            if (row.All(string.IsNullOrWhiteSpace))
            {
                continue;
            }

            var lead = new LeadRow { RowNumber = sheetRow.RowNumber };
            for (var column = 0; column < headers.Count; column++)
            {
                var header = headers[column].Trim();
                if (string.IsNullOrWhiteSpace(header))
                {
                    header = $"Column{column + 1}";
                }

                var value = column < row.Count ? row[column].Trim() : "";
                if (!string.IsNullOrWhiteSpace(value))
                {
                    lead.RawValues[header] = value;
                }

                if (!fieldByColumn.TryGetValue(column, out var fieldName))
                {
                    continue;
                }

                SetLeadValue(lead, fieldName, value);
            }

            NormalizeAndValidate(lead);
            result.Add(lead);
        }

        MarkFileDuplicates(result);
        return result;
    }

    private static List<SheetRow> ReadWorksheetRows(
        ZipArchive archive,
        string worksheetPath,
        IReadOnlyList<string> sharedStrings,
        HashSet<int> dateStyleIndexes)
    {
        var entry = archive.GetEntry(worksheetPath) ?? throw new InvalidOperationException($"В .xlsx не найден лист {worksheetPath}.");
        using var stream = entry.Open();
        var doc = XDocument.Load(stream);
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        var rows = new List<SheetRow>();

        foreach (var rowElement in doc.Descendants(ns + "row"))
        {
            var values = new List<string>();
            foreach (var cell in rowElement.Elements(ns + "c"))
            {
                var refText = cell.Attribute("r")?.Value ?? "";
                var columnIndex = GetColumnIndex(refText);
                while (values.Count <= columnIndex)
                {
                    values.Add("");
                }

                values[columnIndex] = ReadCellValue(cell, sharedStrings, dateStyleIndexes, ns);
            }

            var rowNumber = int.TryParse(rowElement.Attribute("r")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsedRowNumber)
                ? parsedRowNumber
                : rows.Count + 1;
            rows.Add(new SheetRow(rowNumber, values));
        }

        return rows;
    }

    private static string ReadCellValue(XElement cell, IReadOnlyList<string> sharedStrings, HashSet<int> dateStyleIndexes, XNamespace ns)
    {
        var type = cell.Attribute("t")?.Value;
        if (string.Equals(type, "inlineStr", StringComparison.OrdinalIgnoreCase))
        {
            return string.Concat(cell.Descendants(ns + "t").Select(x => x.Value));
        }

        var value = cell.Element(ns + "v")?.Value ?? "";
        if (string.IsNullOrEmpty(value))
        {
            return "";
        }

        if (string.Equals(type, "s", StringComparison.OrdinalIgnoreCase)
            && int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var sharedIndex)
            && sharedIndex >= 0
            && sharedIndex < sharedStrings.Count)
        {
            return sharedStrings[sharedIndex];
        }

        if (int.TryParse(cell.Attribute("s")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var styleIndex)
            && dateStyleIndexes.Contains(styleIndex)
            && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var oaDate))
        {
            try
            {
                return DateTime.FromOADate(oaDate).ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
            }
            catch
            {
                return value;
            }
        }

        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var numericValue)
            && Math.Abs(numericValue % 1) < 0.0000001
            && Math.Abs(numericValue) < 1_000_000_000_000_000)
        {
            return numericValue.ToString("0", CultureInfo.InvariantCulture);
        }

        return value;
    }

    private static int GetColumnIndex(string cellRef)
    {
        var match = CellRefPattern.Match(cellRef);
        if (!match.Success)
        {
            return 0;
        }

        var letters = match.Groups[1].Value.ToUpperInvariant();
        var result = 0;
        foreach (var letter in letters)
        {
            result = result * 26 + (letter - 'A' + 1);
        }

        return result - 1;
    }

    private static int FindHeaderRowIndex(IReadOnlyList<SheetRow> rows, AppSettings settings)
    {
        for (var index = 0; index < Math.Min(rows.Count, 20); index++)
        {
            var hits = rows[index].Values.Count(cell => ResolveFieldName(cell, settings) is not null);
            if (hits >= 2)
            {
                return index;
            }
        }

        return -1;
    }

    private static List<string> BuildGenericHeaders(IReadOnlyList<SheetRow> rows)
    {
        var maxColumns = rows.Select(x => x.Values.Count).DefaultIfEmpty(0).Max();
        return Enumerable.Range(1, maxColumns)
            .Select(index => $"Column{index}")
            .ToList();
    }

    private static int FindFirstDataRowIndex(IReadOnlyList<SheetRow> rows, LeadReadOptions options)
    {
        for (var index = 0; index < rows.Count; index++)
        {
            if (options.StartRow is { } startRow && rows[index].RowNumber < startRow)
            {
                continue;
            }

            if (rows[index].Values.Any(x => !string.IsNullOrWhiteSpace(x)))
            {
                return index;
            }
        }

        return 0;
    }

    private static Dictionary<int, string> InferFieldMap(IReadOnlyList<SheetRow> rows, LeadReadOptions options)
    {
        var sampleRows = rows
            .Where(row => (options.StartRow is null || row.RowNumber >= options.StartRow)
                && (options.EndRow is null || row.RowNumber <= options.EndRow)
                && row.Values.Any(value => !string.IsNullOrWhiteSpace(value)))
            .Take(200)
            .ToArray();

        if (sampleRows.Length == 0)
        {
            return [];
        }

        var maxColumns = sampleRows.Select(x => x.Values.Count).DefaultIfEmpty(0).Max();
        var stats = Enumerable.Range(0, maxColumns)
            .Select(column => BuildColumnStats(sampleRows, column))
            .ToArray();

        var result = new Dictionary<int, string>();
        AddBest("Email", stats.Where(x => x.EmailHits > 0), x => x.EmailHits * 100 + x.NonEmptyHits);
        AddBest("Phone", stats.Where(x => x.PhoneHits > 0), x => x.PhoneHits * 100 + x.NonEmptyHits);
        AddBest("Website", stats.Where(x => x.WebsiteHits > 0), x => x.WebsiteHits * 100 + x.NonEmptyHits);
        AddBest("Inn", stats.Where(x => x.InnHits > 0), x => x.InnHits * 100 + x.NonEmptyHits);
        AddBest("Region", stats.Where(x => x.RegionHits > 0), x => x.RegionHits * 100 + x.NonEmptyHits);
        AddBest("City", stats.Where(x => x.CityHits > 0), x => x.CityHits * 100 + x.NonEmptyHits);
        AddBest("Address", stats.Where(x => x.AddressHits > 0), x => x.AddressHits * 100 + x.NonEmptyHits);
        AddBest("Activity", stats.Where(x => x.ActivityHits > 0), x => x.ActivityHits * 100 + x.NonEmptyHits);
        AddBest("CompanyName", stats.Where(x => x.CompanyHits > 0), x => x.CompanyHits * 100 - x.Column);

        return result;

        void AddBest(string fieldName, IEnumerable<ColumnStats> candidates, Func<ColumnStats, int> score)
        {
            var selected = candidates
                .Where(x => !result.ContainsKey(x.Column))
                .OrderByDescending(score)
                .ThenBy(x => x.Column)
                .FirstOrDefault();

            if (selected is not null)
            {
                result[selected.Column] = fieldName;
            }
        }
    }

    private static Dictionary<int, string> BuildFieldMap(IReadOnlyList<string> headers, AppSettings settings)
    {
        var result = new Dictionary<int, string>();
        for (var column = 0; column < headers.Count; column++)
        {
            var field = ResolveFieldName(headers[column], settings);
            if (!string.IsNullOrWhiteSpace(field))
            {
                result[column] = field;
            }
        }

        return result;
    }

    private static string? ResolveFieldName(string header, AppSettings settings)
    {
        var normalizedHeader = NormalizeKey(header);
        if (string.IsNullOrWhiteSpace(normalizedHeader))
        {
            return null;
        }

        foreach (var pair in settings.ColumnAliases)
        {
            if (pair.Value.Any(alias => NormalizeKey(alias) == normalizedHeader))
            {
                return pair.Key;
            }
        }

        return null;
    }

    private static ColumnStats BuildColumnStats(IReadOnlyList<SheetRow> rows, int column)
    {
        var stats = new ColumnStats(column);
        foreach (var row in rows)
        {
            var value = column < row.Values.Count ? row.Values[column].Trim() : "";
            if (string.IsNullOrWhiteSpace(value))
            {
                continue;
            }

            stats.NonEmptyHits++;

            if (LeadNormalizer.ExtractEmails(value).Count > 0)
            {
                stats.EmailHits++;
            }

            if (IsLikelyPhoneCell(value))
            {
                stats.PhoneHits++;
            }

            if (IsLikelyInnCell(value))
            {
                stats.InnHits++;
            }

            if (IsLikelyWebsiteCell(value))
            {
                stats.WebsiteHits++;
            }

            if (IsLikelyRegionCell(value))
            {
                stats.RegionHits++;
            }

            if (IsLikelyCityCell(value))
            {
                stats.CityHits++;
            }

            if (IsLikelyAddressCell(value))
            {
                stats.AddressHits++;
            }

            if (IsLikelyActivityCell(value))
            {
                stats.ActivityHits++;
            }

            if (IsLikelyCompanyCell(value))
            {
                stats.CompanyHits++;
            }
        }

        return stats;
    }

    private static bool IsLikelyPhoneCell(string value)
    {
        if (LeadNormalizer.ExtractPhones(value).Count == 0)
        {
            return false;
        }

        var digits = new string(value.Where(char.IsDigit).ToArray());
        if (digits.Length is 10 or 12 or 13 or 15 && value.All(ch => char.IsDigit(ch) || char.IsWhiteSpace(ch)))
        {
            return false;
        }

        return value.Any(ch => ch is '+' or '(' or ')' or '-' or '\n' or '\r')
            || digits.Length == 11 && (digits[0] == '7' || digits[0] == '8');
    }

    private static bool IsLikelyInnCell(string value)
    {
        var digits = new string(value.Where(char.IsDigit).ToArray());
        return digits.Length is 10 or 12 or 13 or 15
            && value.All(ch => char.IsDigit(ch) || char.IsWhiteSpace(ch));
    }

    private static bool IsLikelyWebsiteCell(string value)
    {
        var lower = value.Trim().ToLowerInvariant();
        return !lower.Contains('@')
            && (lower.StartsWith("http://")
                || lower.StartsWith("https://")
                || lower.StartsWith("www.")
                || Regex.IsMatch(lower, @"^[a-z0-9][a-z0-9\-]*(\.[a-z0-9][a-z0-9\-]*)+\s*$", RegexOptions.IgnoreCase));
    }

    private static bool IsLikelyRegionCell(string value)
    {
        var normalized = NormalizeKey(value);
        if (string.IsNullOrWhiteSpace(normalized))
        {
            return false;
        }

        return normalized.Contains("область", StringComparison.Ordinal)
            || normalized.Contains("край", StringComparison.Ordinal)
            || normalized.Contains("республика", StringComparison.Ordinal)
            || normalized.Contains("автоном", StringComparison.Ordinal)
            || normalized == "москва и мо"
            || normalized == "мо";
    }

    private static bool IsLikelyCityCell(string value)
    {
        var normalized = NormalizeKey(value);
        if (string.IsNullOrWhiteSpace(normalized) || IsLikelyRegionCell(value))
        {
            return false;
        }

        if (normalized.StartsWith("г ", StringComparison.Ordinal) || normalized.StartsWith("город ", StringComparison.Ordinal))
        {
            return true;
        }

        return normalized is "москва" or "санкт петербург" or "воронеж" or "самара" or "краснодар" or "нижний тагил";
    }

    private static bool IsLikelyAddressCell(string value)
    {
        var normalized = NormalizeKey(value);
        return normalized.Contains("ул ", StringComparison.Ordinal)
            || normalized.Contains("улица", StringComparison.Ordinal)
            || normalized.Contains("проспект", StringComparison.Ordinal)
            || normalized.Contains("шоссе", StringComparison.Ordinal)
            || normalized.Contains("дом", StringComparison.Ordinal)
            || normalized.Contains("офис", StringComparison.Ordinal);
    }

    private static bool IsLikelyActivityCell(string value)
    {
        var normalized = NormalizeKey(value);
        return normalized.Contains("дистриб", StringComparison.Ordinal)
            || normalized.Contains("поставщик", StringComparison.Ordinal)
            || normalized.Contains("оптов", StringComparison.Ordinal)
            || normalized.Contains("рознич", StringComparison.Ordinal)
            || normalized.Contains("horeca", StringComparison.Ordinal)
            || normalized.Contains("мультибренд", StringComparison.Ordinal);
    }

    private static bool IsLikelyCompanyCell(string value)
    {
        if (IsLikelyPhoneCell(value) || IsLikelyInnCell(value) || IsLikelyWebsiteCell(value)
            || LeadNormalizer.ExtractEmails(value).Count > 0 || IsLikelyRegionCell(value)
            || IsLikelyCityCell(value) || IsLikelyAddressCell(value) || IsLikelyActivityCell(value))
        {
            return false;
        }

        return value.Any(char.IsLetter) && value.Length >= 3;
    }

    private static string CleanCityValue(string value)
    {
        var cleaned = value.Trim();
        cleaned = Regex.Replace(cleaned, @"^(г\.?|город)\s+", "", RegexOptions.IgnoreCase);
        return cleaned.Trim();
    }

    public static string NormalizeKey(string value)
    {
        var chars = value
            .Trim()
            .ToLowerInvariant()
            .Replace('ё', 'е')
            .Where(ch => char.IsLetterOrDigit(ch) || char.IsWhiteSpace(ch))
            .ToArray();

        return string.Join(' ', new string(chars).Split(' ', StringSplitOptions.RemoveEmptyEntries));
    }

    private static void SetLeadValue(LeadRow lead, string fieldName, string value)
    {
        switch (fieldName)
        {
            case "CompanyName":
                lead.CompanyName = MergeValue(lead.CompanyName, value);
                break;
            case "Inn":
                lead.Inn = MergeValue(lead.Inn, value);
                break;
            case "Ogrn":
                lead.Ogrn = MergeValue(lead.Ogrn, value);
                break;
            case "Okved":
                lead.Okved = MergeValue(lead.Okved, value);
                break;
            case "CompanyType":
                lead.CompanyType = MergeValue(lead.CompanyType, value);
                break;
            case "ContactName":
                lead.ContactName = MergeValue(lead.ContactName, value);
                break;
            case "Phone":
                lead.Phone = MergeValue(lead.Phone, value);
                break;
            case "Email":
                lead.Email = MergeValue(lead.Email, value);
                break;
            case "Address":
                lead.Address = MergeValue(lead.Address, value);
                break;
            case "Region":
                lead.Region = MergeValue(lead.Region, value);
                break;
            case "City":
                lead.City = MergeValue(lead.City, value);
                break;
            case "Website":
                lead.Website = MergeValue(lead.Website, value);
                break;
            case "Source":
                lead.Source = MergeValue(lead.Source, value);
                break;
            case "Comment":
                lead.Comment = MergeValue(lead.Comment, value);
                break;
            case "Activity":
                lead.Activity = MergeValue(lead.Activity, value);
                break;
        }
    }

    private static string MergeValue(string current, string next)
    {
        if (string.IsNullOrWhiteSpace(next))
        {
            return current;
        }

        if (string.IsNullOrWhiteSpace(current))
        {
            return next.Trim();
        }

        return current.Contains(next.Trim(), StringComparison.OrdinalIgnoreCase)
            ? current
            : $"{current}; {next.Trim()}";
    }

    private static void NormalizeAndValidate(LeadRow lead)
    {
        var normalizedPhones = LeadNormalizer.ExtractPhones(lead.Phone);
        if (normalizedPhones.Count > 0)
        {
            lead.Phone = string.Join(", ", normalizedPhones);
        }

        var normalizedEmails = LeadNormalizer.ExtractEmails(lead.Email);
        if (normalizedEmails.Count > 0)
        {
            lead.Email = string.Join(", ", normalizedEmails);
        }

        var originalCity = lead.City;
        RussianGeoNormalizer.Normalize(lead);
        if (string.IsNullOrWhiteSpace(lead.City) && IsLikelyCityCell(originalCity))
        {
            lead.City = CleanCityValue(originalCity);
        }

        if (string.IsNullOrWhiteSpace(lead.CompanyName) && string.IsNullOrWhiteSpace(lead.ContactName))
        {
            lead.Status = ImportStatus.Invalid;
            lead.StatusDetails = "Нет компании или ФИО контакта.";
            return;
        }

        if (string.IsNullOrWhiteSpace(lead.PrimaryPhone) && string.IsNullOrWhiteSpace(lead.PrimaryEmail))
        {
            lead.Status = ImportStatus.Invalid;
            lead.StatusDetails = "Нет телефона или email для проверки дублей.";
            return;
        }

        lead.Status = ImportStatus.Ready;
        lead.StatusDetails = "";
    }

    private static void MarkFileDuplicates(IReadOnlyList<LeadRow> rows)
    {
        var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        foreach (var row in rows.Where(x => x.Status == ImportStatus.Ready))
        {
            var key = row.DuplicateKey;
            if (string.IsNullOrWhiteSpace(key))
            {
                continue;
            }

            if (seen.TryGetValue(key, out var firstRow))
            {
                row.Status = ImportStatus.DuplicateInFile;
                row.StatusDetails = $"Дубль Excel, первая строка: {firstRow}.";
            }
            else
            {
                seen[key] = row.RowNumber;
            }
        }
    }

    private sealed class ColumnStats(int column)
    {
        public int Column { get; } = column;
        public int NonEmptyHits { get; set; }
        public int EmailHits { get; set; }
        public int PhoneHits { get; set; }
        public int InnHits { get; set; }
        public int WebsiteHits { get; set; }
        public int RegionHits { get; set; }
        public int CityHits { get; set; }
        public int AddressHits { get; set; }
        public int ActivityHits { get; set; }
        public int CompanyHits { get; set; }
    }
}
