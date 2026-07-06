using System.Text.RegularExpressions;

namespace BitrixLeadImporter;

internal static partial class RussianGeoNormalizer
{
    private static readonly RegionEntry[] OfficialRegions =
    [
        new("Республика Адыгея", []),
        new("Республика Алтай", []),
        new("Республика Башкортостан", ["Башкирия"]),
        new("Республика Бурятия", []),
        new("Республика Дагестан", []),
        new("Республика Ингушетия", []),
        new("Кабардино-Балкарская Республика", ["КБР"]),
        new("Республика Калмыкия", []),
        new("Карачаево-Черкесская Республика", ["КЧР"]),
        new("Республика Карелия", []),
        new("Республика Коми", []),
        new("Республика Крым", ["Крым"]),
        new("Республика Марий Эл", []),
        new("Республика Мордовия", []),
        new("Республика Саха (Якутия)", ["Саха", "Якутия"]),
        new("Республика Северная Осетия - Алания", ["Северная Осетия", "Алания"]),
        new("Республика Татарстан", ["Татарстан"]),
        new("Республика Тыва", ["Тува"]),
        new("Удмуртская Республика", ["Удмуртия"]),
        new("Республика Хакасия", ["Хакасия"]),
        new("Чеченская Республика", ["Чечня"]),
        new("Чувашская Республика", ["Чувашия"]),
        new("Донецкая Народная Республика", ["ДНР"]),
        new("Луганская Народная Республика", ["ЛНР"]),
        new("Алтайский край", []),
        new("Забайкальский край", []),
        new("Камчатский край", []),
        new("Краснодарский край", []),
        new("Красноярский край", []),
        new("Пермский край", []),
        new("Приморский край", []),
        new("Ставропольский край", []),
        new("Хабаровский край", []),
        new("Амурская область", []),
        new("Архангельская область", []),
        new("Астраханская область", []),
        new("Белгородская область", []),
        new("Брянская область", []),
        new("Владимирская область", []),
        new("Волгоградская область", []),
        new("Вологодская область", []),
        new("Воронежская область", []),
        new("Запорожская область", []),
        new("Ивановская область", []),
        new("Иркутская область", []),
        new("Калининградская область", []),
        new("Калужская область", []),
        new("Кемеровская область - Кузбасс", ["Кемеровская область", "Кузбасс"]),
        new("Кировская область", []),
        new("Костромская область", []),
        new("Курганская область", []),
        new("Курская область", []),
        new("Ленинградская область", []),
        new("Липецкая область", []),
        new("Магаданская область", []),
        new("Московская область", ["МО", "Подмосковье"]),
        new("Мурманская область", []),
        new("Нижегородская область", []),
        new("Новгородская область", []),
        new("Новосибирская область", []),
        new("Омская область", []),
        new("Оренбургская область", []),
        new("Орловская область", []),
        new("Пензенская область", []),
        new("Псковская область", []),
        new("Ростовская область", ["Ростов", "Ростовская обл", "Ростовск обл"]),
        new("Рязанская область", []),
        new("Самарская область", []),
        new("Саратовская область", []),
        new("Сахалинская область", []),
        new("Свердловская область", []),
        new("Смоленская область", []),
        new("Тамбовская область", []),
        new("Тверская область", []),
        new("Томская область", []),
        new("Тульская область", []),
        new("Тюменская область", []),
        new("Ульяновская область", []),
        new("Херсонская область", []),
        new("Челябинская область", []),
        new("Ярославская область", []),
        new("Москва", ["г Москва", "город Москва"]),
        new("Санкт-Петербург", ["СПб", "Питер", "г Санкт-Петербург", "город Санкт-Петербург"]),
        new("Севастополь", ["г Севастополь", "город Севастополь"]),
        new("Еврейская автономная область", ["ЕАО"]),
        new("Ненецкий автономный округ", ["НАО"]),
        new("Ханты-Мансийский автономный округ - Югра", ["ХМАО", "Югра"]),
        new("Чукотский автономный округ", []),
        new("Ямало-Ненецкий автономный округ", ["ЯНАО"])
    ];

    private static readonly RegionEntry[] Regions =
    [
        new("Республика Адыгея", ["адыгея", "адыгейская"]),
        new("Республика Алтай", ["алтай республика", "республика алтай"]),
        new("Республика Башкортостан", ["башкортостан", "башкирия"]),
        new("Республика Бурятия", ["бурятия", "бурятская"]),
        new("Республика Дагестан", ["дагестан", "дагестанская"]),
        new("Республика Ингушетия", ["ингушетия", "ингушская"]),
        new("Кабардино-Балкарская Республика", ["кабардино балкарская", "кбр"]),
        new("Республика Калмыкия", ["калмыкия", "калмыцкая"]),
        new("Карачаево-Черкесская Республика", ["карачаево черкесская", "кчр"]),
        new("Республика Карелия", ["карелия", "карельская"]),
        new("Республика Коми", ["коми"]),
        new("Республика Крым", ["крым", "крымская"]),
        new("Республика Марий Эл", ["марий эл", "марийская"]),
        new("Республика Мордовия", ["мордовия", "мордовская"]),
        new("Республика Саха (Якутия)", ["саха", "якутия", "якутская"]),
        new("Республика Северная Осетия - Алания", ["северная осетия", "алания"]),
        new("Республика Татарстан", ["татарстан", "татарская"]),
        new("Республика Тыва", ["тыва", "тува"]),
        new("Удмуртская Республика", ["удмуртия", "удмуртская"]),
        new("Республика Хакасия", ["хакасия", "хакасская"]),
        new("Чеченская Республика", ["чечня", "чеченская"]),
        new("Чувашская Республика", ["чувашия", "чувашская"]),
        new("Алтайский край", ["алтайский"]),
        new("Забайкальский край", ["забайкальский"]),
        new("Камчатский край", ["камчатский"]),
        new("Краснодарский край", ["краснодарский"]),
        new("Красноярский край", ["красноярский"]),
        new("Пермский край", ["пермский"]),
        new("Приморский край", ["приморский"]),
        new("Ставропольский край", ["ставропольский"]),
        new("Хабаровский край", ["хабаровский"]),
        new("Амурская область", ["амурская"]),
        new("Архангельская область", ["архангельская"]),
        new("Астраханская область", ["астраханская"]),
        new("Белгородская область", ["белгородская"]),
        new("Брянская область", ["брянская"]),
        new("Владимирская область", ["владимирская"]),
        new("Волгоградская область", ["волгоградская"]),
        new("Вологодская область", ["вологодская"]),
        new("Воронежская область", ["воронежская"]),
        new("Запорожская область", ["запорожская"]),
        new("Ивановская область", ["ивановская"]),
        new("Иркутская область", ["иркутская"]),
        new("Калининградская область", ["калининградская"]),
        new("Калужская область", ["калужская"]),
        new("Кемеровская область", ["кемеровская", "кузбасс"]),
        new("Кировская область", ["кировская"]),
        new("Костромская область", ["костромская"]),
        new("Курганская область", ["курганская"]),
        new("Курская область", ["курская"]),
        new("Ленинградская область", ["ленинградская"]),
        new("Липецкая область", ["липецкая"]),
        new("Магаданская область", ["магаданская"]),
        new("Московская область", ["московская", "мо"]),
        new("Мурманская область", ["мурманская"]),
        new("Нижегородская область", ["нижегородская"]),
        new("Новгородская область", ["новгородская"]),
        new("Новосибирская область", ["новосибирская"]),
        new("Омская область", ["омская"]),
        new("Оренбургская область", ["оренбургская"]),
        new("Орловская область", ["орловская"]),
        new("Пензенская область", ["пензенская"]),
        new("Псковская область", ["псковская"]),
        new("Ростовская область", ["ростовская"]),
        new("Рязанская область", ["рязанская"]),
        new("Самарская область", ["самарская"]),
        new("Саратовская область", ["саратовская"]),
        new("Сахалинская область", ["сахалинская"]),
        new("Свердловская область", ["свердловская"]),
        new("Смоленская область", ["смоленская"]),
        new("Тамбовская область", ["тамбовская"]),
        new("Тверская область", ["тверская"]),
        new("Томская область", ["томская"]),
        new("Тульская область", ["тульская"]),
        new("Тюменская область", ["тюменская"]),
        new("Ульяновская область", ["ульяновская"]),
        new("Херсонская область", ["херсонская"]),
        new("Челябинская область", ["челябинская"]),
        new("Ярославская область", ["ярославская"]),
        new("Москва", ["москва"]),
        new("Санкт-Петербург", ["санкт петербург", "спб", "питер"]),
        new("Севастополь", ["севастополь"]),
        new("Еврейская автономная область", ["еврейская автономная", "еао"]),
        new("Ненецкий автономный округ", ["ненецкий"]),
        new("Ханты-Мансийский автономный округ - Югра", ["ханты мансийский", "хмао", "югра"]),
        new("Чукотский автономный округ", ["чукотский"]),
        new("Ямало-Ненецкий автономный округ", ["ямало ненецкий", "янао"]),
        new("Донецкая Народная Республика", ["донецкая", "днр"]),
        new("Луганская Народная Республика", ["луганская", "лнр"])
    ];

    public static IReadOnlyList<string> GetRegionNames()
    {
        return OfficialRegions.Select(region => region.Name).ToArray();
    }

    public static string NormalizeRegionName(string value)
    {
        return TryFindRegion(value);
    }

    public static bool MatchesRegionFilter(LeadRow lead, string filter)
    {
        var targetRegion = TryFindRegion(filter);
        var targetKey = NormalizeKey(string.IsNullOrWhiteSpace(targetRegion) ? filter : targetRegion);
        if (string.IsNullOrWhiteSpace(targetKey))
        {
            return true;
        }

        return MatchesRegionValue(lead.Region, targetRegion, targetKey)
            || MatchesRegionValue(lead.City, targetRegion, targetKey)
            || MatchesRegionValue(lead.Address, targetRegion, targetKey)
            || lead.RawValues.Values.Any(value => MatchesRegionValue(value, targetRegion, targetKey));
    }

    public static void Normalize(LeadRow lead)
    {
        var regionFromRegion = TryFindRegion(lead.Region);
        var regionFromCity = TryFindRegion(lead.City);

        if (!string.IsNullOrWhiteSpace(regionFromRegion))
        {
            lead.Region = regionFromRegion;
        }
        else if (!string.IsNullOrWhiteSpace(regionFromCity))
        {
            lead.Region = regionFromCity;
        }

        lead.City = NormalizeCity(lead.City, lead.Region);
    }

    private static string NormalizeCity(string value, string region)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return "";
        }

        var parts = value
            .Split(['/', '|', ';', ','], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .ToArray();

        foreach (var part in parts.Length > 0 ? parts : [value])
        {
            if (!string.IsNullOrWhiteSpace(TryFindRegion(part)))
            {
                continue;
            }

            var cleaned = CleanCityCandidate(part);
            if (IsLikelyCity(cleaned))
            {
                return cleaned;
            }
        }

        return "";
    }

    private static string TryFindRegion(string value)
    {
        var normalized = NormalizeKey(value);
        if (string.IsNullOrWhiteSpace(normalized))
        {
            return "";
        }

        foreach (var region in EnumerateRegions())
        {
            if (NormalizeKey(region.Name) == normalized || region.Aliases.Any(alias => NormalizeKey(alias) == normalized))
            {
                return region.Name;
            }

            if (region.Aliases.Any(alias => normalized.Contains(NormalizeKey(alias), StringComparison.Ordinal)))
            {
                return region.Name;
            }
        }

        return "";
    }

    private static IEnumerable<RegionEntry> EnumerateRegions()
    {
        foreach (var region in OfficialRegions)
        {
            yield return region;
        }

        foreach (var region in Regions)
        {
            yield return region;
        }
    }

    private static bool MatchesRegionValue(string value, string targetRegion, string targetKey)
    {
        var matchedRegion = TryFindRegion(value);
        if (!string.IsNullOrWhiteSpace(matchedRegion))
        {
            return string.Equals(NormalizeKey(matchedRegion), targetKey, StringComparison.Ordinal);
        }

        var valueKey = NormalizeKey(value);
        if (string.IsNullOrWhiteSpace(valueKey))
        {
            return false;
        }

        if (string.Equals(valueKey, targetKey, StringComparison.Ordinal)
            || valueKey.Contains(targetKey, StringComparison.Ordinal)
            || targetKey.Contains(valueKey, StringComparison.Ordinal))
        {
            return true;
        }

        var targetHead = targetKey.Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "";
        var valueHead = valueKey.Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "";
        return CommonPrefixLength(targetHead, valueHead) >= 5;
    }

    private static int CommonPrefixLength(string left, string right)
    {
        var length = Math.Min(left.Length, right.Length);
        var index = 0;
        while (index < length && left[index] == right[index])
        {
            index++;
        }

        return index;
    }

    private static string CleanCityCandidate(string value)
    {
        var cleaned = CityPrefixPattern().Replace(value.Trim(), "");
        cleaned = AllowedCityCharsPattern().Replace(cleaned, " ");
        return string.Join(' ', cleaned.Split(' ', StringSplitOptions.RemoveEmptyEntries));
    }

    private static bool IsLikelyCity(string value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return false;
        }

        if (value.Length < 3 || value.Any(ch => !(char.IsLetter(ch) || ch == '-' || char.IsWhiteSpace(ch))))
        {
            return false;
        }

        var lower = value.ToLowerInvariant();
        if (lower.EndsWith("ская") || lower.EndsWith("ский") || lower.EndsWith("ское") || lower.EndsWith("ской"))
        {
            return false;
        }

        return true;
    }

    private static string NormalizeKey(string value)
    {
        var chars = (value ?? "")
            .Trim()
            .ToLowerInvariant()
            .Replace('ё', 'е')
            .Where(ch => char.IsLetterOrDigit(ch) || char.IsWhiteSpace(ch) || ch == '-')
            .Select(ch => ch == '-' ? ' ' : ch)
            .ToArray();

        return string.Join(' ', new string(chars).Split(' ', StringSplitOptions.RemoveEmptyEntries));
    }

    [GeneratedRegex(@"^(г\.?|город|рп|пгт|с\.?|пос\.?)\s+", RegexOptions.IgnoreCase | RegexOptions.Compiled)]
    private static partial Regex CityPrefixPattern();

    [GeneratedRegex(@"[^А-Яа-яЁёA-Za-z\-\s]", RegexOptions.Compiled)]
    private static partial Regex AllowedCityCharsPattern();

    private sealed record RegionEntry(string Name, string[] Aliases);
}
