using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using X = DocumentFormat.OpenXml.Spreadsheet;

public class GraficoSpec
{
    public string TargetSheet, SourceSheet, CatRange, ValRange, Title, Tipo;
    public string[] Categories;
    public double[] Values;
    public uint FromCol, FromRow, ToCol, ToRow;
    public string Cor = "2E75B6";
    public bool ReverterCategorias;
}

public static class Charts
{
    // Insere todos os graficos do Dashboard numa unica abertura do arquivo e
    // injeta as barras de dados (dataBar) nas abas de resumo.
    public static void Inserir(string filePath, List<GraficoSpec> graficos,
        Dictionary<string, List<(string range, string cor)>> dataBars)
    {
        using var document = SpreadsheetDocument.Open(filePath, true);
        var wbPart = document.WorkbookPart;
        var sheets = wbPart.Workbook.Sheets.Elements<X.Sheet>().ToList();

        foreach (var g in graficos)
        {
            if (g.Categories == null || g.Values == null || g.Categories.Length == 0 || g.Categories.Length != g.Values.Length) continue;
            var targetSheet = sheets.FirstOrDefault(s => s.Name?.Value == g.TargetSheet);
            if (targetSheet == null) continue;
            var wsPart = (WorksheetPart)wbPart.GetPartById(targetSheet.Id.Value);
            var worksheet = wsPart.Worksheet;

            var drawingsPart = wsPart.GetPartsOfType<DrawingsPart>().FirstOrDefault() ?? wsPart.AddNewPart<DrawingsPart>();
            if (!worksheet.Elements<X.Drawing>().Any())
            {
                var de = new X.Drawing { Id = wsPart.GetIdOfPart(drawingsPart) };
                var tableParts = worksheet.Elements<X.TableParts>().FirstOrDefault();
                if (tableParts != null) worksheet.InsertBefore(de, tableParts);
                else worksheet.Append(de);
            }
            var wsDrawing = drawingsPart.WorksheetDrawing ?? (drawingsPart.WorksheetDrawing = new DocumentFormat.OpenXml.Drawing.Spreadsheet.WorksheetDrawing());

            var chartPart = drawingsPart.AddNewPart<ChartPart>();
            string xml = BuildChartXml(g);
            using (var ms = new MemoryStream(Encoding.UTF8.GetBytes(xml)))
            {
                chartPart.FeedData(ms);
            }
            string rid = drawingsPart.GetIdOfPart(chartPart);

            uint shapeId = (uint)(wsDrawing.ChildElements.Count + 1);
            var anchor = new DocumentFormat.OpenXml.Drawing.Spreadsheet.TwoCellAnchor();
            anchor.Append(new DocumentFormat.OpenXml.Drawing.Spreadsheet.FromMarker(
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnId(g.FromCol.ToString(CultureInfo.InvariantCulture)),
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnOffset("0"),
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowId(g.FromRow.ToString(CultureInfo.InvariantCulture)),
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowOffset("0")));
            anchor.Append(new DocumentFormat.OpenXml.Drawing.Spreadsheet.ToMarker(
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnId(g.ToCol.ToString(CultureInfo.InvariantCulture)),
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.ColumnOffset("0"),
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowId(g.ToRow.ToString(CultureInfo.InvariantCulture)),
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.RowOffset("0")));

            var graphicFrame = new DocumentFormat.OpenXml.Drawing.Spreadsheet.GraphicFrame(
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualGraphicFrameProperties(
                    new DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualDrawingProperties { Id = shapeId, Name = "Chart " + shapeId },
                    new DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualGraphicFrameDrawingProperties()),
                new DocumentFormat.OpenXml.Drawing.Spreadsheet.Transform(new DocumentFormat.OpenXml.Drawing.Offset { X = 0, Y = 0 }, new DocumentFormat.OpenXml.Drawing.Extents { Cx = 0, Cy = 0 }),
                new DocumentFormat.OpenXml.Drawing.Graphic(new DocumentFormat.OpenXml.Drawing.GraphicData(new DocumentFormat.OpenXml.Drawing.Charts.ChartReference { Id = rid }) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }));
            anchor.Append(graphicFrame);
            anchor.Append(new DocumentFormat.OpenXml.Drawing.Spreadsheet.ClientData());
            wsDrawing.Append(anchor);
            wsDrawing.Save();
            worksheet.Save();
        }

        if (dataBars != null)
        {
            var depois = new HashSet<string>
            {
                "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter",
                "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags",
                "drawing", "legacyDrawing", "legacyDrawingHF", "picture", "oleObjects", "controls",
                "webPublishItems", "tableParts", "extLst"
            };
            foreach (var kv in dataBars)
            {
                var sheet = sheets.FirstOrDefault(s => s.Name?.Value == kv.Key);
                if (sheet == null) continue;
                var wsPart = (WorksheetPart)wbPart.GetPartById(sheet.Id.Value);
                var worksheet = wsPart.Worksheet;
                int prio = 1;
                foreach (var cf in worksheet.Descendants<X.ConditionalFormatting>())
                    foreach (var r in cf.Elements<X.ConditionalFormattingRule>())
                        if (r.Priority != null && r.Priority.Value >= prio) prio = r.Priority.Value + 1;
                foreach (var (range, cor) in kv.Value)
                {
                    var rule = new X.ConditionalFormattingRule(
                        new X.DataBar(
                            new X.ConditionalFormatValueObject { Type = X.ConditionalFormatValueObjectValues.Min },
                            new X.ConditionalFormatValueObject { Type = X.ConditionalFormatValueObjectValues.Max },
                            new X.Color { Rgb = "FF" + cor })
                        { ShowValue = true })
                    { Type = X.ConditionalFormatValues.DataBar, Priority = prio++ };
                    var cfEl = new X.ConditionalFormatting(rule)
                    { SequenceOfReferences = new ListValue<StringValue> { InnerText = range } };
                    OpenXmlElement insertBefore = null;
                    foreach (var child in worksheet.ChildElements)
                    {
                        if (depois.Contains(child.LocalName)) { insertBefore = child; break; }
                    }
                    if (insertBefore != null) worksheet.InsertBefore(cfEl, insertBefore);
                    else worksheet.Append(cfEl);
                }
                worksheet.Save();
            }
        }
    }

    private static string Esc(string s)
    {
        if (s == null) return "";
        return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
    }

    private static string Fonte(int size, string hex, bool bold)
    {
        return "<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"" + (size * 100) + "\" b=\"" + (bold ? "1" : "0") +
               "\"><a:solidFill><a:srgbClr val=\"" + hex + "\"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang=\"pt-BR\"/></a:p></c:txPr>";
    }

    private static string Pt(int idx, string hex)
    {
        return "<c:dPt><c:idx val=\"" + idx + "\"/><c:bubble3D val=\"0\"/><c:spPr><a:solidFill><a:srgbClr val=\"" + hex +
               "\"/></a:solidFill><a:ln w=\"19050\"><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill></a:ln></c:spPr></c:dPt>";
    }

    private static string Axes(bool hbar, bool rev, bool minZero)
    {
        var sb = new StringBuilder();
        string catPos = hbar ? "l" : "b";
        string valPos = hbar ? (rev ? "t" : "b") : "l";
        string orient = rev ? "maxMin" : "minMax";
        sb.Append("<c:catAx><c:axId val=\"0\"/><c:scaling><c:orientation val=\"").Append(orient).Append("\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"").Append(catPos).Append("\"/><c:numFmt formatCode=\"General\" sourceLinked=\"1\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>");
        sb.Append(Fonte(9, "404040", false));
        sb.Append("<c:crossAx val=\"1\"/><c:crosses val=\"autoZero\"/><c:auto val=\"0\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/></c:catAx>");
        sb.Append("<c:valAx><c:axId val=\"1\"/><c:scaling><c:orientation val=\"minMax\"/>");
        if (minZero) sb.Append("<c:min val=\"0\"/>");
        sb.Append("</c:scaling><c:delete val=\"0\"/><c:axPos val=\"").Append(valPos).Append("\"/><c:majorGridlines><c:spPr><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"E7E6E6\"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode=\"#,##0\" sourceLinked=\"0\"/><c:majorTickMark val=\"none\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>");
        sb.Append(Fonte(9, "404040", false));
        sb.Append("<c:crossAx val=\"0\"/><c:crosses val=\"autoZero\"/><c:crossBetween val=\"between\"/></c:valAx>");
        return sb.ToString();
    }

    private static string BuildChartXml(GraficoSpec g)
    {
        int n = g.Categories.Length;
        var pts = new StringBuilder();
        var vpts = new StringBuilder();
        for (int i = 0; i < n; i++)
        {
            pts.AppendFormat("<c:pt idx=\"{0}\"><c:v>{1}</c:v></c:pt>", i, Esc(g.Categories[i]));
            vpts.AppendFormat("<c:pt idx=\"{0}\"><c:v>{1}</c:v></c:pt>", i, g.Values[i].ToString(CultureInfo.InvariantCulture));
        }
        string catXml = "<c:strRef><c:f>" + Esc("'" + g.SourceSheet.Replace("'", "''") + "'!" + g.CatRange) + "</c:f><c:strCache><c:ptCount val=\"" + n + "\"/>" + pts + "</c:strCache></c:strRef>";
        string valXml = "<c:numRef><c:f>" + Esc("'" + g.SourceSheet.Replace("'", "''") + "'!" + g.ValRange) + "</c:f><c:numCache><c:ptCount val=\"" + n + "\"/>" + vpts + "</c:numCache></c:numRef>";
        string cor = string.IsNullOrEmpty(g.Cor) ? "2E75B6" : g.Cor;
        bool doughnut = g.Tipo == "doughnut", line = g.Tipo == "line", bar = g.Tipo == "bar";

        var sb = new StringBuilder();
        sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
        sb.Append("<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">");
        sb.Append("<c:roundedCorners val=\"0\"/>");
        sb.Append("<c:chart>");
        sb.Append("<c:title><c:tx><c:rich><a:bodyPr anchor=\"t\" rtlCol=\"false\"/><a:lstStyle/><a:p><a:pPr algn=\"l\"/><a:r><a:rPr lang=\"pt-BR\" sz=\"1200\" b=\"1\"><a:solidFill><a:srgbClr val=\"1F3864\"/></a:solidFill></a:rPr><a:t>");
        sb.Append(Esc(g.Title));
        sb.Append("</a:t></a:r></a:p></c:rich></c:tx><c:layout/><c:overlay val=\"0\"/></c:title>");
        sb.Append("<c:autoTitleDeleted val=\"0\"/>");
        sb.Append("<c:plotArea><c:layout/>");

        if (doughnut)
        {
            sb.Append("<c:doughnutChart><c:varyColors val=\"1\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:tx><c:v>Situação</c:v></c:tx>");
            sb.Append("<c:spPr><a:solidFill><a:srgbClr val=\"2E75B6\"/></a:solidFill><a:ln w=\"19050\"><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill></a:ln></c:spPr>");
            sb.Append(Pt(0, "2E75B6")).Append(Pt(1, "C55A11")).Append(Pt(2,"755493"));
            sb.Append("<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>").Append(Fonte(9, "FFFFFF", true));
            sb.Append("<c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"1\"/><c:showBubbleSize val=\"0\"/><c:showLeaderLines val=\"1\"/></c:dLbls>");
            sb.Append("<c:cat>").Append(catXml).Append("</c:cat><c:val>").Append(valXml).Append("</c:val></c:ser>");
            sb.Append("<c:firstSliceAng val=\"0\"/><c:holeSize val=\"55\"/></c:doughnutChart>");
        }
        else if (line)
        {
            sb.Append("<c:lineChart><c:grouping val=\"standard\"/><c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:tx><c:v>Total HH</c:v></c:tx>");
            sb.Append("<c:spPr><a:ln w=\"31750\"><a:solidFill><a:srgbClr val=\"").Append(cor).Append("\"/></a:solidFill></a:ln></c:spPr>");
            sb.Append("<c:marker><c:symbol val=\"circle\"/><c:size val=\"6\"/><c:spPr><a:solidFill><a:srgbClr val=\"").Append(cor).Append("\"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill></a:ln></c:spPr></c:marker>");
            sb.Append("<c:dLbls><c:numFmt formatCode=\"#,##0.00\" sourceLinked=\"0\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>").Append(Fonte(8, "595959", false));
            sb.Append("<c:dLblPos val=\"t\"/><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>");
            sb.Append("<c:cat>").Append(catXml).Append("</c:cat><c:val>").Append(valXml).Append("</c:val><c:smooth val=\"0\"/></c:ser>");
            sb.Append("<c:marker val=\"1\"/><c:axId val=\"0\"/><c:axId val=\"1\"/></c:lineChart>");
            sb.Append(Axes(false, false, true));
        }
        else
        {
            string dir = bar ? "bar" : "col";
            sb.Append("<c:barChart><c:barDir val=\"").Append(dir).Append("\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/><c:ser><c:idx val=\"0\"/><c:order val=\"0\"/><c:tx><c:v>Total HH</c:v></c:tx>");
            sb.Append("<c:spPr><a:solidFill><a:srgbClr val=\"").Append(cor).Append("\"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill></a:ln></c:spPr>");
            sb.Append("<c:invertIfNegative val=\"0\"/>");
            sb.Append("<c:dLbls><c:numFmt formatCode=\"#,##0.00\" sourceLinked=\"0\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>").Append(Fonte(8, "595959", false));
            sb.Append("<c:dLblPos val=\"outEnd\"/><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>");
            sb.Append("<c:cat>").Append(catXml).Append("</c:cat><c:val>").Append(valXml).Append("</c:val></c:ser>");
            sb.Append("<c:gapWidth val=\"").Append(bar ? "45" : "60").Append("\"/><c:axId val=\"0\"/><c:axId val=\"1\"/></c:barChart>");
            sb.Append(Axes(bar, bar && g.ReverterCategorias, true));
        }

        sb.Append("<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>");
        sb.Append("</c:plotArea>");
        if (doughnut)
            sb.Append("<c:legend><c:legendPos val=\"b\"/><c:overlay val=\"0\"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>").Append(Fonte(9, "595959", false)).Append("</c:legend>");
        sb.Append("<c:plotVisOnly val=\"").Append(doughnut ? "0" : "1").Append("\"/><c:dispBlanksAs val=\"gap\"/>");
        sb.Append("</c:chart>");
        sb.Append("<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>");
        sb.Append("</c:chartSpace>");
        return sb.ToString();
    }
}
