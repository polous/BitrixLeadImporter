using System.Globalization;
using System.IO.Compression;
using System.Security;
using System.Text;
using System.Xml;

namespace BitrixLeadImporter;

internal enum XlsxCellKind
{
    Text,
    Number
}

internal sealed record XlsxCell(object? Value, XlsxCellKind Kind = XlsxCellKind.Text, int Style = 0)
{
    public static XlsxCell Text(object? value, int style = 0) => new(value, XlsxCellKind.Text, style);
    public static XlsxCell Number(object? value, int style = 0) => new(value, XlsxCellKind.Number, style);
}

internal sealed record XlsxSheet(
    string Name,
    IReadOnlyList<IReadOnlyList<XlsxCell>> Rows,
    IReadOnlyList<double>? ColumnWidths = null,
    IReadOnlyList<XlsxChart>? Charts = null,
    bool Hidden = false);

internal enum XlsxChartType
{
    Pie,
    Column,
    Bar,
    Line
}

internal sealed record XlsxChart(
    string Title,
    XlsxChartType Type,
    IReadOnlyList<XlsxChartSeries> Series,
    int FromColumn,
    int FromRow,
    int ToColumn,
    int ToRow,
    bool ShowValueLabels = false,
    bool ShowPercentLabels = false,
    bool ReverseCategories = false,
    string LabelFormat = "",
    string LegendPosition = "r");

internal sealed record XlsxChartSeries(
    string Name,
    string CategoryRange,
    string ValueRange);

internal static class SimpleXlsxWriter
{
    public static void Save(string path, IReadOnlyList<XlsxSheet> sheets)
    {
        if (sheets.Count == 0)
        {
            throw new InvalidOperationException("XLSX report must contain at least one sheet.");
        }

        Directory.CreateDirectory(Path.GetDirectoryName(path) ?? ".");
        if (File.Exists(path))
        {
            File.Delete(path);
        }

        using var archive = ZipFile.Open(path, ZipArchiveMode.Create);
        var chartSheets = sheets
            .Select((sheet, index) => new SheetCharts(sheet, index + 1, sheet.Charts ?? Array.Empty<XlsxChart>()))
            .Where(sheet => sheet.Charts.Count > 0)
            .ToArray();
        var chartCount = chartSheets.Sum(sheet => sheet.Charts.Count);

        AddText(archive, "[Content_Types].xml", BuildContentTypes(sheets.Count, chartSheets.Length, chartCount));
        AddText(archive, "_rels/.rels", """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>
            """);
        AddText(archive, "xl/workbook.xml", BuildWorkbook(sheets));
        AddText(archive, "xl/_rels/workbook.xml.rels", BuildWorkbookRels(sheets.Count));
        AddText(archive, "xl/styles.xml", BuildStyles());

        for (var index = 0; index < sheets.Count; index++)
        {
            AddText(archive, $"xl/worksheets/sheet{index + 1}.xml", BuildWorksheet(sheets[index]));
        }

        var drawingIndex = 0;
        var chartIndex = 0;
        foreach (var sheet in chartSheets)
        {
            drawingIndex++;
            AddText(archive, $"xl/worksheets/_rels/sheet{sheet.SheetIndex}.xml.rels", BuildSheetDrawingRels(drawingIndex));
            AddText(archive, $"xl/drawings/drawing{drawingIndex}.xml", BuildDrawing(sheet.Charts, chartIndex));
            AddText(archive, $"xl/drawings/_rels/drawing{drawingIndex}.xml.rels", BuildDrawingRels(sheet.Charts.Count, chartIndex));

            foreach (var chart in sheet.Charts)
            {
                chartIndex++;
                AddText(archive, $"xl/charts/chart{chartIndex}.xml", BuildChart(chart, chartIndex));
            }
        }
    }

    private static void AddText(ZipArchive archive, string path, string content)
    {
        var entry = archive.CreateEntry(path, CompressionLevel.Optimal);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, new UTF8Encoding(false));
        writer.Write(content);
    }

    private static string BuildContentTypes(int sheetCount, int drawingCount, int chartCount)
    {
        var builder = new StringBuilder();
        builder.AppendLine("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""");
        builder.AppendLine("""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">""");
        builder.AppendLine("""  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>""");
        builder.AppendLine("""  <Default Extension="xml" ContentType="application/xml"/>""");
        builder.AppendLine("""  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>""");
        builder.AppendLine("""  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>""");
        for (var index = 1; index <= sheetCount; index++)
        {
            builder.AppendLine($"""  <Override PartName="/xl/worksheets/sheet{index}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>""");
        }

        for (var index = 1; index <= drawingCount; index++)
        {
            builder.AppendLine($"""  <Override PartName="/xl/drawings/drawing{index}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>""");
        }

        for (var index = 1; index <= chartCount; index++)
        {
            builder.AppendLine($"""  <Override PartName="/xl/charts/chart{index}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>""");
        }

        builder.AppendLine("</Types>");
        return builder.ToString();
    }

    private static string BuildWorkbook(IReadOnlyList<XlsxSheet> sheets)
    {
        var builder = new StringBuilder();
        builder.AppendLine("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""");
        builder.AppendLine("""<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">""");
        builder.AppendLine("  <sheets>");
        for (var index = 0; index < sheets.Count; index++)
        {
            var state = sheets[index].Hidden ? " state=\"hidden\"" : "";
            builder.AppendLine($"""    <sheet name="{XmlEscape(SanitizeSheetName(sheets[index].Name))}" sheetId="{index + 1}"{state} r:id="rId{index + 1}"/>""");
        }
        builder.AppendLine("  </sheets>");
        builder.AppendLine("</workbook>");
        return builder.ToString();
    }

    private static string BuildWorkbookRels(int sheetCount)
    {
        var builder = new StringBuilder();
        builder.AppendLine("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""");
        builder.AppendLine("""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">""");
        for (var index = 1; index <= sheetCount; index++)
        {
            builder.AppendLine($"""  <Relationship Id="rId{index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{index}.xml"/>""");
        }
        builder.AppendLine($"""  <Relationship Id="rId{sheetCount + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>""");
        builder.AppendLine("</Relationships>");
        return builder.ToString();
    }

    private static string BuildStyles()
    {
        return """
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <fonts count="3">
                <font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>
                <font><b/><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>
                <font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>
              </fonts>
              <fills count="7">
                <fill><patternFill patternType="none"/></fill>
                <fill><patternFill patternType="gray125"/></fill>
                <fill><patternFill patternType="solid"><fgColor rgb="FF305496"/><bgColor indexed="64"/></patternFill></fill>
                <fill><patternFill patternType="solid"><fgColor rgb="FFD9EAF7"/><bgColor indexed="64"/></patternFill></fill>
                <fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>
                <fill><patternFill patternType="solid"><fgColor rgb="FFE7E6E6"/><bgColor indexed="64"/></patternFill></fill>
                <fill><patternFill patternType="solid"><fgColor rgb="FFFCE4D6"/><bgColor indexed="64"/></patternFill></fill>
              </fills>
              <borders count="2">
                <border><left/><right/><top/><bottom/><diagonal/></border>
                <border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/><diagonal/></border>
              </borders>
              <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
              <cellXfs count="10">
                <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
                <xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
                <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
                <xf numFmtId="10" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
                <xf numFmtId="10" fontId="1" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
                <xf numFmtId="10" fontId="1" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
                <xf numFmtId="10" fontId="1" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
                <xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>
                <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>
              </cellXfs>
              <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
            </styleSheet>
            """;
    }

    private static string BuildWorksheet(XlsxSheet sheet)
    {
        var builder = new StringBuilder();
        builder.AppendLine("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""");
        builder.AppendLine("""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">""");
        if (sheet.ColumnWidths is { Count: > 0 })
        {
            builder.AppendLine("  <cols>");
            for (var index = 0; index < sheet.ColumnWidths.Count; index++)
            {
                builder.AppendLine($"""    <col min="{index + 1}" max="{index + 1}" width="{sheet.ColumnWidths[index].ToString(CultureInfo.InvariantCulture)}" customWidth="1"/>""");
            }
            builder.AppendLine("  </cols>");
        }

        builder.AppendLine("  <sheetData>");
        for (var rowIndex = 0; rowIndex < sheet.Rows.Count; rowIndex++)
        {
            var row = sheet.Rows[rowIndex];
            builder.AppendLine($"""    <row r="{rowIndex + 1}">""");
            for (var columnIndex = 0; columnIndex < row.Count; columnIndex++)
            {
                builder.Append(BuildCell(row[columnIndex], rowIndex + 1, columnIndex + 1));
            }
            builder.AppendLine("    </row>");
        }
        builder.AppendLine("  </sheetData>");
        if (sheet.Charts is { Count: > 0 })
        {
            builder.AppendLine("""  <drawing r:id="rId1"/>""");
        }
        builder.AppendLine("</worksheet>");
        return builder.ToString();
    }

    private static string BuildSheetDrawingRels(int drawingIndex)
    {
        return $"""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{drawingIndex}.xml"/>
            </Relationships>
            """;
    }

    private static string BuildDrawing(IReadOnlyList<XlsxChart> charts, int chartOffset)
    {
        var builder = new StringBuilder();
        builder.AppendLine("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""");
        builder.AppendLine("""<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">""");

        for (var index = 0; index < charts.Count; index++)
        {
            var chart = charts[index];
            var id = chartOffset + index + 1;
            builder.AppendLine("  <xdr:twoCellAnchor>");
            builder.AppendLine(BuildMarker("from", chart.FromColumn, chart.FromRow));
            builder.AppendLine(BuildMarker("to", chart.ToColumn, chart.ToRow));
            builder.AppendLine("    <xdr:graphicFrame macro=\"\">");
            builder.AppendLine($"""      <xdr:nvGraphicFramePr><xdr:cNvPr id="{id + 1}" name="Chart {id}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>""");
            builder.AppendLine("""      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>""");
            builder.AppendLine($"""      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId{index + 1}"/></a:graphicData></a:graphic>""");
            builder.AppendLine("    </xdr:graphicFrame>");
            builder.AppendLine("    <xdr:clientData/>");
            builder.AppendLine("  </xdr:twoCellAnchor>");
        }

        builder.AppendLine("</xdr:wsDr>");
        return builder.ToString();
    }

    private static string BuildMarker(string name, int column, int row)
    {
        return $"""
                <xdr:{name}>
                  <xdr:col>{Math.Max(0, column)}</xdr:col><xdr:colOff>0</xdr:colOff>
                  <xdr:row>{Math.Max(0, row)}</xdr:row><xdr:rowOff>0</xdr:rowOff>
                </xdr:{name}>
            """;
    }

    private static string BuildDrawingRels(int chartCount, int chartOffset)
    {
        var builder = new StringBuilder();
        builder.AppendLine("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""");
        builder.AppendLine("""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">""");
        for (var index = 0; index < chartCount; index++)
        {
            builder.AppendLine($"""  <Relationship Id="rId{index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{chartOffset + index + 1}.xml"/>""");
        }
        builder.AppendLine("</Relationships>");
        return builder.ToString();
    }

    private static string BuildChart(XlsxChart chart, int chartIndex)
    {
        var builder = new StringBuilder();
        builder.AppendLine("""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>""");
        builder.AppendLine("""<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">""");
        builder.AppendLine("  <c:chart>");
        builder.AppendLine(BuildChartTitle(chart.Title));
        builder.AppendLine("    <c:plotArea>");
        builder.AppendLine("      <c:layout/>");
        builder.Append(BuildChartBody(chart, chartIndex));
        builder.AppendLine("    </c:plotArea>");
        if (!string.Equals(chart.LegendPosition, "none", StringComparison.OrdinalIgnoreCase))
        {
            builder.AppendLine($"""    <c:legend><c:legendPos val="{XmlEscape(chart.LegendPosition)}"/><c:layout/><c:overlay val="0"/></c:legend>""");
        }
        builder.AppendLine("""    <c:plotVisOnly val="1"/>""");
        builder.AppendLine("  </c:chart>");
        builder.AppendLine("</c:chartSpace>");
        return builder.ToString();
    }

    private static string BuildChartTitle(string title)
    {
        return $"""
                <c:title>
                  <c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{XmlEscape(title)}</a:t></a:r></a:p></c:rich></c:tx>
                  <c:layout/>
                  <c:overlay val="0"/>
                </c:title>
            """;
    }

    private static string BuildChartBody(XlsxChart chart, int chartIndex)
    {
        return chart.Type switch
        {
            XlsxChartType.Pie => BuildPieChart(chart),
            XlsxChartType.Line => BuildAxisChart(chart, "lineChart", "standard", "line", chartIndex),
            XlsxChartType.Bar => BuildAxisChart(chart, "barChart", "clustered", "bar", chartIndex),
            _ => BuildAxisChart(chart, "barChart", "clustered", "col", chartIndex)
        };
    }

    private static string BuildPieChart(XlsxChart chart)
    {
        var series = chart.Series.FirstOrDefault();
        if (series is null)
        {
            return "";
        }

        return $"""
                  <c:pieChart>
                    <c:varyColors val="1"/>
                    <c:ser>
                      <c:idx val="0"/><c:order val="0"/>
                      <c:tx><c:v>{XmlEscape(series.Name)}</c:v></c:tx>
                      <c:cat><c:strRef><c:f>{XmlEscape(series.CategoryRange)}</c:f></c:strRef></c:cat>
                      <c:val><c:numRef><c:f>{XmlEscape(series.ValueRange)}</c:f></c:numRef></c:val>
                    </c:ser>
                    {BuildDataLabels(chart)}
                    <c:firstSliceAng val="0"/>
                  </c:pieChart>
            """;
    }

    private static string BuildAxisChart(XlsxChart chart, string elementName, string grouping, string direction, int chartIndex)
    {
        var catAxisId = 100000 + chartIndex * 2;
        var valAxisId = catAxisId + 1;
        var builder = new StringBuilder();
        builder.AppendLine($"      <c:{elementName}>");
        if (elementName == "barChart")
        {
            builder.AppendLine($"""        <c:barDir val="{direction}"/>""");
        }

        builder.AppendLine($"""        <c:grouping val="{grouping}"/>""");
        for (var index = 0; index < chart.Series.Count; index++)
        {
            builder.Append(BuildChartSeries(chart.Series[index], index));
        }

        builder.Append(BuildDataLabels(chart));
        builder.AppendLine($"""        <c:axId val="{catAxisId}"/>""");
        builder.AppendLine($"""        <c:axId val="{valAxisId}"/>""");
        builder.AppendLine($"      </c:{elementName}>");
        builder.Append(BuildCategoryAxis(catAxisId, valAxisId, chart.ReverseCategories));
        builder.Append(BuildValueAxis(valAxisId, catAxisId));
        return builder.ToString();
    }

    private static string BuildChartSeries(XlsxChartSeries series, int index)
    {
        return $"""
                    <c:ser>
                      <c:idx val="{index}"/><c:order val="{index}"/>
                      <c:tx><c:v>{XmlEscape(series.Name)}</c:v></c:tx>
                      <c:cat><c:strRef><c:f>{XmlEscape(series.CategoryRange)}</c:f></c:strRef></c:cat>
                      <c:val><c:numRef><c:f>{XmlEscape(series.ValueRange)}</c:f></c:numRef></c:val>
                    </c:ser>
            """;
    }

    private static string BuildDataLabels(XlsxChart chart)
    {
        if (!chart.ShowValueLabels && !chart.ShowPercentLabels)
        {
            return "";
        }

        var position = chart.Type == XlsxChartType.Pie ? "bestFit" : "outEnd";
        var showValue = chart.ShowValueLabels ? "1" : "0";
        var showPercent = chart.ShowPercentLabels ? "1" : "0";
        var numberFormat = string.IsNullOrWhiteSpace(chart.LabelFormat)
            ? ""
            : $"""      <c:numFmt formatCode="{XmlEscape(chart.LabelFormat)}" sourceLinked="0"/>{Environment.NewLine}""";
        return $"""
                    <c:dLbls>
            {numberFormat}
                      <c:dLblPos val="{position}"/>
                      <c:showLegendKey val="0"/>
                      <c:showVal val="{showValue}"/>
                      <c:showCatName val="0"/>
                      <c:showSerName val="0"/>
                      <c:showPercent val="{showPercent}"/>
                      <c:showBubbleSize val="0"/>
                    </c:dLbls>
            """;
    }

    private static string BuildCategoryAxis(int catAxisId, int valAxisId, bool reverse)
    {
        var orientation = reverse ? "maxMin" : "minMax";
        return $"""
                  <c:catAx>
                    <c:axId val="{catAxisId}"/><c:scaling><c:orientation val="{orientation}"/></c:scaling>
                    <c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/>
                    <c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>
                    <c:crossAx val="{valAxisId}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>
                  </c:catAx>
            """;
    }

    private static string BuildValueAxis(int valAxisId, int catAxisId)
    {
        return $"""
                  <c:valAx>
                    <c:axId val="{valAxisId}"/><c:scaling><c:orientation val="minMax"/></c:scaling>
                    <c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="1"/>
                    <c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>
                    <c:crossAx val="{catAxisId}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/>
                  </c:valAx>
            """;
    }

    private static string BuildCell(XlsxCell cell, int row, int column)
    {
        var reference = ToColumnName(column) + row.ToString(CultureInfo.InvariantCulture);
        var style = cell.Style > 0 ? $" s=\"{cell.Style}\"" : "";
        if (cell.Kind == XlsxCellKind.Number && TryFormatNumber(cell.Value, out var numberText))
        {
            return $"""      <c r="{reference}"{style}><v>{numberText}</v></c>{Environment.NewLine}""";
        }

        var text = Convert.ToString(cell.Value, CultureInfo.InvariantCulture) ?? "";
        return $"""      <c r="{reference}" t="inlineStr"{style}><is><t>{XmlEscape(text)}</t></is></c>{Environment.NewLine}""";
    }

    private static bool TryFormatNumber(object? value, out string text)
    {
        text = "";
        if (value is null)
        {
            return false;
        }

        if (value is int or long or decimal or double or float)
        {
            text = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "";
            return !string.IsNullOrWhiteSpace(text);
        }

        return double.TryParse(Convert.ToString(value, CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed)
            && !double.IsNaN(parsed)
            && !double.IsInfinity(parsed)
            && (text = parsed.ToString(CultureInfo.InvariantCulture)) is not null;
    }

    private static string ToColumnName(int column)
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

    private static string SanitizeSheetName(string name)
    {
        var cleaned = new string((name ?? "Sheet")
            .Where(ch => ch is not ':' and not '\\' and not '/' and not '?' and not '*' and not '[' and not ']')
            .ToArray()).Trim();
        return string.IsNullOrWhiteSpace(cleaned)
            ? "Sheet"
            : cleaned.Length > 31 ? cleaned[..31] : cleaned;
    }

    private static string XmlEscape(string value)
    {
        return SecurityElement.Escape(value) ?? "";
    }

    private sealed record SheetCharts(XlsxSheet Sheet, int SheetIndex, IReadOnlyList<XlsxChart> Charts);
}
