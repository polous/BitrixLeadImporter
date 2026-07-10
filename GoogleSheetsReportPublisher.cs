using System.Globalization;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace BitrixLeadImporter;

internal sealed partial class GoogleSheetsReportPublisher
{
    private const string SheetsScope = "https://www.googleapis.com/auth/spreadsheets";
    private const string DefaultTokenUri = "https://oauth2.googleapis.com/token";
    private readonly AppSettings _settings;
    private readonly HttpClient _http = new();
    private readonly JsonSerializerOptions _jsonOptions = new() { PropertyNamingPolicy = null };

    public GoogleSheetsReportPublisher(AppSettings settings)
    {
        _settings = settings;
    }

    public async Task<string> PublishAsync(IReadOnlyList<XlsxSheet> sheets, IProgress<string>? progress, CancellationToken cancellationToken)
    {
        var spreadsheetId = _settings.AnalyticsGoogleSpreadsheetId.Trim();
        if (string.IsNullOrWhiteSpace(spreadsheetId))
        {
            throw new InvalidOperationException("Не задан ANALYTICS_GOOGLE_SPREADSHEET_ID.");
        }

        var credential = LoadCredential();
        var token = await GetAccessTokenAsync(credential, cancellationToken);
        _http.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

        var targetSheets = sheets.Select(sheet => sheet.Name).ToArray();
        var existingSheets = await LoadSheetMapAsync(spreadsheetId, cancellationToken);
        await RecreateSheetsAsync(spreadsheetId, sheets, existingSheets, progress, cancellationToken);

        var sheetMap = await LoadSheetMapAsync(spreadsheetId, cancellationToken);
        await WriteValuesAsync(spreadsheetId, sheets, cancellationToken);
        await ApplyFormattingAsync(spreadsheetId, sheets, sheetMap, cancellationToken);
        await AddChartsAsync(spreadsheetId, sheets, sheetMap, cancellationToken);

        return $"https://docs.google.com/spreadsheets/d/{spreadsheetId}/edit";
    }

    private GoogleCredential LoadCredential()
    {
        var json = _settings.GoogleServiceAccountJson;
        if (string.IsNullOrWhiteSpace(json) && !string.IsNullOrWhiteSpace(_settings.GoogleServiceAccountJsonPath))
        {
            json = File.ReadAllText(_settings.GoogleServiceAccountJsonPath);
        }

        if (string.IsNullOrWhiteSpace(json))
        {
            throw new InvalidOperationException(
                "Для экспорта в Google Sheets нужен service account. " +
                "Добавьте в .env GOOGLE_SERVICE_ACCOUNT_JSON_PATH или GOOGLE_SERVICE_ACCOUNT_JSON и дайте этому service account доступ редактора к таблице.");
        }

        using var document = JsonDocument.Parse(json);
        var root = document.RootElement;
        var email = GetRequired(root, "client_email");
        var privateKey = GetRequired(root, "private_key").Replace("\\n", "\n", StringComparison.Ordinal);
        var tokenUri = root.TryGetProperty("token_uri", out var tokenElement)
            ? BitrixClient.GetString(tokenElement)
            : DefaultTokenUri;
        if (string.IsNullOrWhiteSpace(tokenUri))
        {
            tokenUri = DefaultTokenUri;
        }

        return new GoogleCredential(email, privateKey, tokenUri);
    }

    private static string GetRequired(JsonElement root, string propertyName)
    {
        if (!root.TryGetProperty(propertyName, out var value))
        {
            throw new InvalidOperationException($"В Google service account JSON нет поля {propertyName}.");
        }

        var text = BitrixClient.GetString(value);
        if (string.IsNullOrWhiteSpace(text))
        {
            throw new InvalidOperationException($"В Google service account JSON пустое поле {propertyName}.");
        }

        return text;
    }

    private async Task<string> GetAccessTokenAsync(GoogleCredential credential, CancellationToken cancellationToken)
    {
        var now = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
        var header = Base64Url(JsonSerializer.SerializeToUtf8Bytes(new { alg = "RS256", typ = "JWT" }));
        var payload = Base64Url(JsonSerializer.SerializeToUtf8Bytes(new
        {
            iss = credential.ClientEmail,
            scope = SheetsScope,
            aud = credential.TokenUri,
            exp = now + 3600,
            iat = now
        }));
        var signingInput = $"{header}.{payload}";

        using var rsa = RSA.Create();
        rsa.ImportFromPem(credential.PrivateKey);
        var signature = Base64Url(rsa.SignData(Encoding.UTF8.GetBytes(signingInput), HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1));
        var assertion = $"{signingInput}.{signature}";

        using var response = await _http.PostAsync(
            credential.TokenUri,
            new FormUrlEncodedContent(new Dictionary<string, string>
            {
                ["grant_type"] = "urn:ietf:params:oauth:grant-type:jwt-bearer",
                ["assertion"] = assertion
            }),
            cancellationToken);

        var body = await response.Content.ReadAsStringAsync(cancellationToken);
        if (!response.IsSuccessStatusCode)
        {
            throw new InvalidOperationException($"Google OAuth token error: {(int)response.StatusCode} {body}");
        }

        using var document = JsonDocument.Parse(body);
        if (!document.RootElement.TryGetProperty("access_token", out var tokenElement))
        {
            throw new InvalidOperationException("Google OAuth не вернул access_token.");
        }

        return BitrixClient.GetString(tokenElement);
    }

    private async Task<Dictionary<string, int>> LoadSheetMapAsync(string spreadsheetId, CancellationToken cancellationToken)
    {
        using var response = await _http.GetAsync(
            $"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheetId}?fields=sheets(properties(sheetId,title))",
            cancellationToken);
        var body = await response.Content.ReadAsStringAsync(cancellationToken);
        if (!response.IsSuccessStatusCode)
        {
            throw BuildGoogleApiException("Google Sheets metadata", response.StatusCode, body);
        }

        var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        using var document = JsonDocument.Parse(body);
        if (!document.RootElement.TryGetProperty("sheets", out var sheets) || sheets.ValueKind != JsonValueKind.Array)
        {
            return map;
        }

        foreach (var sheet in sheets.EnumerateArray())
        {
            if (!sheet.TryGetProperty("properties", out var properties))
            {
                continue;
            }

            var title = properties.TryGetProperty("title", out var titleElement) ? BitrixClient.GetString(titleElement) : "";
            var id = properties.TryGetProperty("sheetId", out var idElement) ? idElement.GetInt32() : 0;
            if (!string.IsNullOrWhiteSpace(title))
            {
                map[title] = id;
            }
        }

        return map;
    }

    private async Task RecreateSheetsAsync(
        string spreadsheetId,
        IReadOnlyList<XlsxSheet> sheets,
        IReadOnlyDictionary<string, int> existingSheets,
        IProgress<string>? progress,
        CancellationToken cancellationToken)
    {
        var targetNames = sheets.Select(sheet => sheet.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var tempSheetId = 2100000000 - Random.Shared.Next(1, 1000000);
        var tempTitle = $"__bli_tmp_{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}";
        var requests = new List<object>
        {
            new
            {
                addSheet = new
                {
                    properties = new
                    {
                        sheetId = tempSheetId,
                        title = tempTitle
                    }
                }
            }
        };

        foreach (var existing in existingSheets.Where(sheet => targetNames.Contains(sheet.Key) || IsLegacyReportSheet(sheet.Key)))
        {
            requests.Add(new { deleteSheet = new { sheetId = existing.Value } });
        }

        foreach (var sheet in sheets)
        {
            requests.Add(new
            {
                addSheet = new
                {
                    properties = new
                    {
                        title = sheet.Name,
                        hidden = sheet.Hidden,
                        gridProperties = new
                        {
                            rowCount = Math.Max(100, sheet.Rows.Count + 20),
                            columnCount = Math.Max(20, MaxColumnCount(sheet) + 5)
                        }
                    }
                }
            });
        }

        requests.Add(new { deleteSheet = new { sheetId = tempSheetId } });
        progress?.Report("Пересоздаю листы Google-таблицы...");
        await BatchUpdateAsync(spreadsheetId, requests, cancellationToken);
    }

    private static bool IsLegacyReportSheet(string sheetName)
    {
        return string.Equals(sheetName, "Воронка", StringComparison.OrdinalIgnoreCase);
    }

    private async Task WriteValuesAsync(string spreadsheetId, IReadOnlyList<XlsxSheet> sheets, CancellationToken cancellationToken)
    {
        await WriteValuesBatchAsync(
            spreadsheetId,
            sheets.Where(sheet => sheet.Rows.Count > 0 && !sheet.Hidden).ToArray(),
            "USER_ENTERED",
            cancellationToken);

        await WriteValuesBatchAsync(
            spreadsheetId,
            sheets.Where(sheet => sheet.Rows.Count > 0 && sheet.Hidden).ToArray(),
            "RAW",
            cancellationToken);
    }

    private async Task WriteValuesBatchAsync(
        string spreadsheetId,
        IReadOnlyList<XlsxSheet> sheets,
        string valueInputOption,
        CancellationToken cancellationToken)
    {
        var data = sheets
            .Select(sheet => new
            {
                range = QuoteSheetName(sheet.Name) + "!A1",
                majorDimension = "ROWS",
                values = sheet.Rows.Select(row => row.Select(CellValue).ToArray()).ToArray()
            })
            .ToArray();

        if (data.Length == 0)
        {
            return;
        }

        await PostJsonAsync(
            $"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheetId}/values:batchUpdate",
            new
            {
                valueInputOption,
                data
            },
            cancellationToken);
    }

    private async Task ApplyFormattingAsync(
        string spreadsheetId,
        IReadOnlyList<XlsxSheet> sheets,
        IReadOnlyDictionary<string, int> sheetMap,
        CancellationToken cancellationToken)
    {
        var requests = new List<object>();
        foreach (var sheet in sheets)
        {
            if (!sheetMap.TryGetValue(sheet.Name, out var sheetId))
            {
                continue;
            }

            if (sheet.Rows.Count > 0)
            {
                var maxColumns = MaxColumnCount(sheet);
                requests.Add(new
                {
                    repeatCell = new
                    {
                        range = new { sheetId, startRowIndex = 0, endRowIndex = sheet.Rows.Count, startColumnIndex = 0, endColumnIndex = maxColumns },
                        cell = new
                        {
                            userEnteredFormat = new
                            {
                                borders = BorderSet(),
                                wrapStrategy = "WRAP",
                                verticalAlignment = "MIDDLE"
                            }
                        },
                        fields = "userEnteredFormat(borders,wrapStrategy,verticalAlignment)"
                    }
                });

                requests.Add(new
                {
                    updateBorders = new
                    {
                        range = new { sheetId, startRowIndex = 0, endRowIndex = sheet.Rows.Count, startColumnIndex = 0, endColumnIndex = maxColumns },
                        top = Border(),
                        bottom = Border(),
                        left = Border(),
                        right = Border(),
                        innerHorizontal = Border(),
                        innerVertical = Border()
                    }
                });

                requests.Add(new
                {
                    repeatCell = new
                    {
                        range = new { sheetId, startRowIndex = 0, endRowIndex = 1, startColumnIndex = 0, endColumnIndex = maxColumns },
                        cell = new
                        {
                            userEnteredFormat = new
                            {
                                backgroundColor = Color(0.84, 0.92, 0.97),
                                textFormat = new { bold = true },
                                horizontalAlignment = "CENTER",
                                wrapStrategy = "WRAP"
                            }
                        },
                        fields = "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,wrapStrategy)"
                    }
                });

                AddStyleRequests(requests, sheet, sheetId);

                requests.Add(new
                {
                    updateSheetProperties = new
                    {
                        properties = new
                        {
                            sheetId,
                            gridProperties = new { frozenRowCount = 1 }
                        },
                        fields = "gridProperties.frozenRowCount"
                    }
                });
            }

            requests.Add(new
            {
                repeatCell = new
                {
                    range = new { sheetId },
                    cell = new { userEnteredFormat = new { verticalAlignment = "MIDDLE" } },
                    fields = "userEnteredFormat(verticalAlignment)"
                }
            });

            if (sheet.ColumnWidths is not null)
            {
                for (var index = 0; index < sheet.ColumnWidths.Count; index++)
                {
                    requests.Add(new
                    {
                        updateDimensionProperties = new
                        {
                            range = new
                            {
                                sheetId,
                                dimension = "COLUMNS",
                                startIndex = index,
                                endIndex = index + 1
                            },
                            properties = new { pixelSize = Math.Max(48, (int)Math.Round(sheet.ColumnWidths[index] * 7.5)) },
                            fields = "pixelSize"
                        }
                    });
                }
            }
        }

        if (requests.Count > 0)
        {
            await BatchUpdateAsync(spreadsheetId, requests, cancellationToken);
        }
    }

    private static void AddStyleRequests(List<object> requests, XlsxSheet sheet, int sheetId)
    {
        for (var rowIndex = 0; rowIndex < sheet.Rows.Count; rowIndex++)
        {
            var row = sheet.Rows[rowIndex];
            for (var columnIndex = 0; columnIndex < row.Count; columnIndex++)
            {
                var cell = row[columnIndex];
                if (cell.Style == 0 && cell.Kind != XlsxCellKind.Number)
                {
                    continue;
                }

                var format = BuildCellFormat(cell);
                if (format.Count == 0)
                {
                    continue;
                }

                requests.Add(new
                {
                    repeatCell = new
                    {
                        range = new
                        {
                            sheetId,
                            startRowIndex = rowIndex,
                            endRowIndex = rowIndex + 1,
                            startColumnIndex = columnIndex,
                            endColumnIndex = columnIndex + 1
                        },
                        cell = new { userEnteredFormat = format },
                        fields = string.Join(",", format.Keys.Select(key => "userEnteredFormat." + key))
                    }
                });
            }
        }
    }

    private static Dictionary<string, object> BuildCellFormat(XlsxCell cell)
    {
        var format = new Dictionary<string, object>();
        if (cell.Kind == XlsxCellKind.Number && cell.Style >= 4)
        {
            format["numberFormat"] = new { type = "PERCENT", pattern = "0.00%" };
            format["horizontalAlignment"] = "RIGHT";
        }

        if (cell.Style is 1 or 2 or 8)
        {
            format["textFormat"] = new { bold = true };
        }

        if (cell.Style == 5)
        {
            format["backgroundColor"] = Color(1.00, 0.93, 0.62);
        }
        else if (cell.Style == 6)
        {
            format["backgroundColor"] = Color(0.88, 0.88, 0.88);
        }
        else if (cell.Style == 7)
        {
            format["backgroundColor"] = Color(0.90, 0.76, 0.62);
        }

        if (cell.Style is 8 or 9)
        {
            format["wrapStrategy"] = "WRAP";
            format["verticalAlignment"] = "TOP";
        }

        return format;
    }

    private async Task AddChartsAsync(
        string spreadsheetId,
        IReadOnlyList<XlsxSheet> sheets,
        IReadOnlyDictionary<string, int> sheetMap,
        CancellationToken cancellationToken)
    {
        var requests = new List<object>();
        foreach (var sheet in sheets.Where(sheet => sheet.Charts is { Count: > 0 }))
        {
            if (!sheetMap.TryGetValue(sheet.Name, out var chartSheetId))
            {
                continue;
            }

            foreach (var chart in sheet.Charts!)
            {
                var spec = BuildChartSpec(chart, sheetMap);
                if (spec is null)
                {
                    continue;
                }

                requests.Add(new
                {
                    addChart = new
                    {
                        chart = new
                        {
                            spec,
                            position = new
                            {
                                overlayPosition = new
                                {
                                    anchorCell = new
                                    {
                                        sheetId = chartSheetId,
                                        rowIndex = chart.FromRow,
                                        columnIndex = chart.FromColumn
                                    },
                                    offsetXPixels = 8,
                                    offsetYPixels = 8,
                                    widthPixels = 760,
                                    heightPixels = 315
                                }
                            }
                        }
                    }
                });
            }
        }

        if (requests.Count > 0)
        {
            await BatchUpdateAsync(spreadsheetId, requests, cancellationToken);
        }
    }

    private object? BuildChartSpec(XlsxChart chart, IReadOnlyDictionary<string, int> sheetMap)
    {
        return chart.Type switch
        {
            XlsxChartType.Pie => BuildPieChartSpec(chart, sheetMap),
            XlsxChartType.Line => BuildBasicChartSpec(chart, "LINE", sheetMap),
            XlsxChartType.Bar => BuildBasicChartSpec(chart, "BAR", sheetMap),
            _ => BuildBasicChartSpec(chart, "COLUMN", sheetMap)
        };
    }

    private object? BuildPieChartSpec(XlsxChart chart, IReadOnlyDictionary<string, int> sheetMap)
    {
        var series = chart.Series.FirstOrDefault();
        if (series is null || !TryParseRange(series.CategoryRange, sheetMap, out var categories) || !TryParseRange(series.ValueRange, sheetMap, out var values))
        {
            return null;
        }

        return new
        {
            title = chart.Title,
            pieChart = new
            {
                legendPosition = "RIGHT_LEGEND",
                domain = ChartData(categories),
                series = ChartData(values),
                threeDimensional = false,
                pieHole = 0
            }
        };
    }

    private object? BuildBasicChartSpec(XlsxChart chart, string chartType, IReadOnlyDictionary<string, int> sheetMap)
    {
        if (chart.Series.Count == 0 || !TryParseRange(chart.Series[0].CategoryRange, sheetMap, out var categories))
        {
            return null;
        }

        var palette = Palette();
        var series = new List<object>();
        for (var index = 0; index < chart.Series.Count; index++)
        {
            if (!TryParseRange(chart.Series[index].ValueRange, sheetMap, out var values))
            {
                continue;
            }

            var item = new Dictionary<string, object?>
            {
                ["series"] = ChartData(WithHeader(values)),
                ["targetAxis"] = chartType == "BAR" ? "BOTTOM_AXIS" : "LEFT_AXIS",
                ["colorStyle"] = new { rgbColor = palette[index % palette.Length] }
            };

            if (chartType == "LINE")
            {
                item["type"] = "LINE";
                item["lineStyle"] = new { width = 3 };
                item["pointStyle"] = new { shape = "CIRCLE", size = 7 };
            }

            if (chart.ShowValueLabels && chartType is "BAR" or "COLUMN")
            {
                item["dataLabel"] = new { type = "DATA", placement = "OUTSIDE_END" };
            }

            series.Add(item);
        }

        return new
        {
            title = chart.Title,
            basicChart = new
            {
                chartType,
                legendPosition = chart.LegendPosition switch
                {
                    "b" => "BOTTOM_LEGEND",
                    "none" => "NO_LEGEND",
                    _ => "RIGHT_LEGEND"
                },
                axis = new[]
                {
                    new { position = "BOTTOM_AXIS" },
                    new { position = "LEFT_AXIS" }
                },
                domains = new[] { new { domain = ChartData(WithHeader(categories)), reversed = chart.ReverseCategories } },
                series,
                headerCount = 1,
                interpolateNulls = false
            }
        };
    }

    private async Task BatchUpdateAsync(string spreadsheetId, IReadOnlyList<object> requests, CancellationToken cancellationToken)
    {
        await PostJsonAsync(
            $"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheetId}:batchUpdate",
            new { requests },
            cancellationToken);
    }

    private async Task PostJsonAsync(string url, object payload, CancellationToken cancellationToken)
    {
        var json = JsonSerializer.Serialize(payload, _jsonOptions);
        using var response = await _http.PostAsync(
            url,
            new StringContent(json, Encoding.UTF8, "application/json"),
            cancellationToken);
        var body = await response.Content.ReadAsStringAsync(cancellationToken);
        if (!response.IsSuccessStatusCode)
        {
            throw BuildGoogleApiException("Google Sheets API", response.StatusCode, body);
        }
    }

    private static InvalidOperationException BuildGoogleApiException(string operation, System.Net.HttpStatusCode statusCode, string body)
    {
        if (body.Contains("SERVICE_DISABLED", StringComparison.OrdinalIgnoreCase)
            || body.Contains("Google Sheets API has not been used", StringComparison.OrdinalIgnoreCase))
        {
            var project = ExtractGoogleProject(body);
            var url = string.IsNullOrWhiteSpace(project)
                ? "https://console.cloud.google.com/apis/library/sheets.googleapis.com"
                : $"https://console.cloud.google.com/apis/library/sheets.googleapis.com?project={project}";
            return new InvalidOperationException(
                "В Google Cloud-проекте service account не включен Google Sheets API.\n\n" +
                $"Откройте ссылку и нажмите Enable / Включить:\n{url}\n\n" +
                "После включения подождите 2-5 минут и повторите выгрузку аналитики.");
        }

        if (body.Contains("PERMISSION_DENIED", StringComparison.OrdinalIgnoreCase))
        {
            return new InvalidOperationException(
                "Google Sheets не дал доступ к таблице.\n\n" +
                "Проверьте, что email из google-service-account.json добавлен в таблицу как Редактор.");
        }

        return new InvalidOperationException($"{operation} error: {(int)statusCode} {body}");
    }

    private static string ExtractGoogleProject(string body)
    {
        using var document = JsonDocument.Parse(body);
        if (!document.RootElement.TryGetProperty("error", out var error)
            || !error.TryGetProperty("details", out var details)
            || details.ValueKind != JsonValueKind.Array)
        {
            return "";
        }

        foreach (var detail in details.EnumerateArray())
        {
            if (!detail.TryGetProperty("metadata", out var metadata)
                || !metadata.TryGetProperty("consumer", out var consumer))
            {
                continue;
            }

            var value = BitrixClient.GetString(consumer);
            const string prefix = "projects/";
            if (value.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                return value[prefix.Length..];
            }
        }

        return "";
    }

    private static object CellValue(XlsxCell cell)
    {
        if (cell.Value is null)
        {
            return "";
        }

        if (cell.Kind == XlsxCellKind.Number)
        {
            return cell.Value switch
            {
                int value => value,
                long value => value,
                double value => value,
                decimal value => value,
                float value => value,
                _ when double.TryParse(Convert.ToString(cell.Value, CultureInfo.InvariantCulture), NumberStyles.Any, CultureInfo.InvariantCulture, out var parsed) => parsed,
                _ => Convert.ToString(cell.Value, CultureInfo.InvariantCulture) ?? ""
            };
        }

        return Convert.ToString(cell.Value, CultureInfo.InvariantCulture) ?? "";
    }

    private static int MaxColumnCount(XlsxSheet sheet)
    {
        return sheet.Rows.Count == 0 ? 1 : sheet.Rows.Max(row => row.Count);
    }

    private static string QuoteSheetName(string sheetName)
    {
        return $"'{sheetName.Replace("'", "''", StringComparison.Ordinal)}'";
    }

    private static string Base64Url(byte[] bytes)
    {
        return Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');
    }

    private static object ChartData(GridRange range)
    {
        return new
        {
            sourceRange = new
            {
                sources = new[]
                {
                    new
                    {
                        sheetId = range.SheetId,
                        startRowIndex = range.StartRowIndex,
                        endRowIndex = range.EndRowIndex,
                        startColumnIndex = range.StartColumnIndex,
                        endColumnIndex = range.EndColumnIndex
                    }
                }
            }
        };
    }

    private static GridRange WithHeader(GridRange range)
    {
        return range with { StartRowIndex = Math.Max(0, range.StartRowIndex - 1) };
    }

    private static bool TryParseRange(string rangeText, IReadOnlyDictionary<string, int> sheetMap, out GridRange range)
    {
        range = default;
        var match = A1RangeRegex().Match(rangeText);
        if (!match.Success)
        {
            return false;
        }

        var sheetName = match.Groups["sheet"].Value.Replace("''", "'", StringComparison.Ordinal);
        if (!sheetMap.TryGetValue(sheetName, out var sheetId))
        {
            return false;
        }

        var startColumn = ColumnIndex(match.Groups["c1"].Value);
        var endColumn = ColumnIndex(match.Groups["c2"].Value);
        var startRow = int.Parse(match.Groups["r1"].Value, CultureInfo.InvariantCulture);
        var endRow = int.Parse(match.Groups["r2"].Value, CultureInfo.InvariantCulture);
        range = new GridRange(sheetId, startRow - 1, endRow, startColumn - 1, endColumn);
        return true;
    }

    private static int ColumnIndex(string column)
    {
        var result = 0;
        foreach (var ch in column.ToUpperInvariant())
        {
            result = result * 26 + ch - 'A' + 1;
        }

        return result;
    }

    private static object Color(double red, double green, double blue)
    {
        return new { red, green, blue };
    }

    private static object BorderSet()
    {
        var border = Border();
        return new
        {
            top = border,
            bottom = border,
            left = border,
            right = border
        };
    }

    private static object Border()
    {
        return new
        {
            style = "SOLID",
            width = 1,
            color = Color(0.72, 0.72, 0.72)
        };
    }

    private static object[] Palette()
    {
        return
        [
            Color(0.27, 0.46, 0.76),
            Color(0.93, 0.49, 0.19),
            Color(0.64, 0.64, 0.64),
            Color(1.00, 0.75, 0.00),
            Color(0.34, 0.61, 0.84),
            Color(0.44, 0.68, 0.28)
        ];
    }

    [GeneratedRegex(@"^'(?<sheet>.*)'!\$(?<c1>[A-Z]+)\$(?<r1>\d+):\$(?<c2>[A-Z]+)\$(?<r2>\d+)$", RegexOptions.Compiled)]
    private static partial Regex A1RangeRegex();

    private sealed record GoogleCredential(string ClientEmail, string PrivateKey, string TokenUri);

    private readonly record struct GridRange(
        int SheetId,
        int StartRowIndex,
        int EndRowIndex,
        int StartColumnIndex,
        int EndColumnIndex);
}
