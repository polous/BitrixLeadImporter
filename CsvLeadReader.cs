using System.Text;

namespace BitrixLeadImporter;

internal sealed class CsvLeadReader
{
    public IReadOnlyList<LeadRow> Read(string filePath, AppSettings settings, LeadReadOptions options)
    {
        if (!File.Exists(filePath))
        {
            throw new FileNotFoundException("CSV-файл не найден.", filePath);
        }

        var rows = ParseCsv(File.ReadAllText(filePath, Encoding.UTF8))
            .Select((values, index) => new SheetRow(index + 1, values))
            .ToList();

        return XlsxLeadReader.MapRows(rows, settings, options);
    }

    private static List<List<string>> ParseCsv(string text)
    {
        var rows = new List<List<string>>();
        var row = new List<string>();
        var builder = new StringBuilder();
        var inQuotes = false;

        if (text.Length > 0 && text[0] == '\uFEFF')
        {
            text = text[1..];
        }

        for (var index = 0; index < text.Length; index++)
        {
            var ch = text[index];
            if (ch == '"')
            {
                if (inQuotes && index + 1 < text.Length && text[index + 1] == '"')
                {
                    builder.Append('"');
                    index++;
                }
                else
                {
                    inQuotes = !inQuotes;
                }
                continue;
            }

            if (ch == ',' && !inQuotes)
            {
                row.Add(builder.ToString());
                builder.Clear();
                continue;
            }

            if ((ch == '\n' || ch == '\r') && !inQuotes)
            {
                if (ch == '\r' && index + 1 < text.Length && text[index + 1] == '\n')
                {
                    index++;
                }

                row.Add(builder.ToString());
                builder.Clear();
                rows.Add(row);
                row = [];
                continue;
            }

            builder.Append(ch);
        }

        if (builder.Length > 0 || row.Count > 0)
        {
            row.Add(builder.ToString());
            rows.Add(row);
        }

        return rows;
    }
}
