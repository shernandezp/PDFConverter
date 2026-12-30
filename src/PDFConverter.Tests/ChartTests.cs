using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using PDFConverter.Layout;
using SkiaSharp;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Wp = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using Drawing = DocumentFormat.OpenXml.Spreadsheet.Drawing;
using HeaderFooter = DocumentFormat.OpenXml.Spreadsheet.HeaderFooter;
using static PDFConverter.Tests.TestWorkbook;

namespace PDFConverter.Tests;

public class ChartTests
{
    static readonly SKColor FirstAccent = new(0x44, 0x72, 0xC4);
    static readonly string[] Regions = ["North", "South", "West"];

    [Fact]
    public void ColumnChart_DrawsABarPerValueInProportion()
    {
        var chart = Chart(new C.BarChart(new C.BarDirection { Val = C.BarDirectionValues.Column },
            Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40])));

        var bars = chart.Items.OfType<RowShape>().Where(shape => shape.Fill == FirstAccent && shape.Height > 10).ToList();
        Assert.Equal(3, bars.Count);
        Assert.Equal(2, bars[1].Height / bars[0].Height, 0.01);
        Assert.Equal(4, bars[2].Height / bars[0].Height, 0.01);
        Assert.Equal(bars[0].Y + bars[0].Height, bars[2].Y + bars[2].Height, 0.01);
    }

    [Fact]
    public void BarChart_GrowsItsBarsSideways()
    {
        var chart = Chart(new C.BarChart(new C.BarDirection { Val = C.BarDirectionValues.Bar },
            Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40])));

        var bars = chart.Items.OfType<RowShape>().Where(shape => shape.Fill == FirstAccent && shape.Width > 10).ToList();
        Assert.Equal(3, bars.Count);
        Assert.Equal(4, bars.Max(bar => bar.Width) / bars.Min(bar => bar.Width), 0.01);
        Assert.Single(bars.Select(bar => Math.Round(bar.X, 2)).Distinct());
    }

    [Fact]
    public void StackedColumns_StartWhereTheSeriesBelowEnds()
    {
        var chart = Chart(new C.BarChart(new C.BarDirection { Val = C.BarDirectionValues.Column },
            new C.BarGrouping { Val = C.BarGroupingValues.Stacked },
            Series<C.BarChartSeries>("First", ["Only"], [10]), Series<C.BarChartSeries>("Second", ["Only"], [30])));

        var bars = chart.Items.OfType<RowShape>().Where(shape => shape.Height > 10 && shape.Fill != SKColors.White).ToList();
        Assert.Equal(2, bars.Count);
        Assert.Equal(bars[0].Y, bars[1].Y + bars[1].Height, 0.01);
        Assert.Equal(3, bars[1].Height / bars[0].Height, 0.01);
    }

    [Fact]
    public void LineChart_JoinsItsPoints()
    {
        var chart = Chart(new C.LineChart(Series<C.LineChartSeries>("Trend", Regions, [10, 20, 40])));

        var segments = chart.Items.OfType<RowLine>().Where(line => line.Color == FirstAccent).ToList();
        Assert.Equal(2, segments.Count);
        Assert.Equal(segments[0].EndX, segments[1].StartX, 0.01);
        Assert.Equal(2, (segments[1].OffsetY - segments[1].EndOffsetY!.Value) / (segments[0].OffsetY - segments[0].EndOffsetY!.Value), 0.01);
    }

    [Fact]
    public void PieChart_SharesTheCircleByValue()
    {
        var chart = Chart(new C.PieChart(Series<C.PieChartSeries>("Share", ["A", "B"], [1, 3])));

        var slices = chart.Items.OfType<RowPie>().ToList();
        Assert.Equal([90.0, 270.0], slices.Select(slice => slice.SweepDegrees));
        Assert.Equal([0.0, 90.0], slices.Select(slice => slice.StartDegrees));
        Assert.Equal(2, slices.Select(slice => slice.Fill).Distinct().Count());
    }

    [Fact]
    public void Chart_PrintsItsTitleCategoriesAndLegend()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(new C.BarChart(
            new C.BarDirection { Val = C.BarDirectionValues.Column },
            Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40]))));

        var words = PdfProbe.Words(pdf);
        Assert.Contains("Revenue", words);
        Assert.Contains("Sales", words);
        Assert.All(Regions, region => Assert.Contains(region, words));
    }

    [Fact]
    public void ChartWithoutValues_IsDrawnEmpty()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(new C.PieChart(Series<C.PieChartSeries>("Share", [], []))));

        Assert.Contains("Revenue", PdfProbe.Words(pdf));
    }

    [Fact]
    public void ValuesThatAreNotNumbers_AreTreatedAsMissing()
    {
        var series = Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40]);
        var points = series.Descendants<C.NumericPoint>().ToList();
        points[0].NumericValue!.Text = "NaN";
        points[1].NumericValue!.Text = "Infinity";
        var chart = Chart(new C.BarChart(new C.BarDirection { Val = C.BarDirectionValues.Column }, series));

        Assert.Single(chart.Items.OfType<RowShape>(), shape => shape.Fill == FirstAccent && shape.Height > 10);
    }

    [Fact]
    public void AxisLabels_KeepEnoughDecimalsToTellTheTicksApart()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(new C.BarChart(
            new C.BarDirection { Val = C.BarDirectionValues.Column },
            Series<C.BarChartSeries>("Sales", Regions, [0.0001, 0.0002, 0.0003]))));

        var number = 0.0003.ToString("0.####");
        Assert.Contains(number, PdfProbe.Words(pdf));
    }

    [Fact]
    public void SheetWithOnlyAChart_IsPrinted()
    {
        var pdf = Converters.XlsxToPdfBytes(Workbook(new C.BarChart(
            new C.BarDirection { Val = C.BarDirectionValues.Column },
            Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40])), withCell: false));

        Assert.All(Regions, region => Assert.Contains(region, PdfProbe.Words(pdf)));
    }

    [Fact]
    public void ChartOfAnotherKind_IsReportedAndLeftOut()
    {
        var warnings = new List<ConversionWarning>();
        var pdf = Converters.XlsxToPdfBytes(Workbook(new C.RadarChart()), new ConversionOptions { Warning = warnings.Add });

        Assert.Contains(warnings, warning => warning.Code == "chart-not-drawn");
        Assert.Equal(["cell"], PdfProbe.Words(pdf));
    }

    [Fact]
    public void ChartInAOneCellAnchor_IsDrawn()
    {
        using var ms = new MemoryStream();
        ms.Write(Workbook(new C.BarChart(new C.BarDirection { Val = C.BarDirectionValues.Column },
            Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40]))));
        using (var document = SpreadsheetDocument.Open(ms, true))
        {
            var drawing = document.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.WorksheetDrawing!;
            var anchor = drawing.Elements<Xdr.TwoCellAnchor>().Single();
            var (from, frame) = (anchor.FromMarker!, anchor.GetFirstChild<Xdr.GraphicFrame>()!);
            anchor.RemoveAllChildren();
            anchor.Remove();
            drawing.Append(new Xdr.OneCellAnchor(from, new Xdr.Extent { Cx = 300 * 12700, Cy = 200 * 12700 }, frame, new Xdr.ClientData()));
        }

        Assert.All(Regions, region => Assert.Contains(region, PdfProbe.Words(Converters.XlsxToPdfBytes(ms.ToArray()))));
    }

    [Fact]
    public void FixedAxisMaximum_EndsTheTicksAtOrBelowIt()
    {
        var space = Space(new C.BarChart(new C.BarDirection { Val = C.BarDirectionValues.Column },
            Series<C.BarChartSeries>("Sales", Regions, [10, 20, 30])));
        space.Descendants<C.PlotArea>().Single().Append(new C.ValueAxis(new C.Scaling(new C.MaxAxisValue { Val = 35 })));

        var labels = ChartRenderer.Render(space, 300, 200, ThemeColors.Office)!.Items.OfType<RowText>()
            .Select(text => ((TextRun)((Paragraph)text.Blocks[0]).Inlines[0]).Text).ToList();
        Assert.Contains("30", labels);
        Assert.DoesNotContain("40", labels);
    }

    [Fact]
    public void SeriesWithoutAFill_IsNotDrawn()
    {
        var hidden = Series<C.BarChartSeries>("Base", Regions, [10, 20, 40]);
        hidden.Append(new C.ChartShapeProperties(new A.NoFill()));
        var chart = Chart(new C.BarChart(new C.BarDirection { Val = C.BarDirectionValues.Column }, hidden));

        Assert.DoesNotContain(chart.Items.OfType<RowShape>(), shape => shape.Fill == FirstAccent && shape.Height > 10);
    }

    [Fact]
    public void DateCategories_ArePrintedInTheirSavedFormat()
    {
        var series = Series<C.BarChartSeries>("Sales", ["45292"], [10]);
        var categories = series.GetFirstChild<C.CategoryAxisData>()!;
        categories.RemoveAllChildren();
        categories.Append(new C.NumberReference(new C.NumberingCache(
            new C.FormatCode("yyyy"), new C.NumericPoint(new C.NumericValue("45292")) { Index = 0 })));

        var pdf = Converters.XlsxToPdfBytes(Workbook(new C.BarChart(new C.BarDirection { Val = C.BarDirectionValues.Column }, series)));

        Assert.Contains("2024", PdfProbe.Words(pdf));
        Assert.DoesNotContain("45292", PdfProbe.Words(pdf));
    }

    [Fact]
    public void ChartOfAnotherKindInWord_IsReported()
    {
        var warnings = new List<ConversionWarning>();

        Converters.DocxToPdfBytes(WordChart(Space(new C.RadarChart())), new ConversionOptions { Warning = warnings.Add });

        Assert.Contains(warnings, warning => warning.Code == "chart-not-drawn");
    }

    static byte[] ChartSheet(params OpenXmlElement[] pageSetup) => Build(workbookPart =>
    {
        workbookPart.Workbook = new Workbook(new Sheets(new Sheet { Id = "rId1", SheetId = 1, Name = "Chart1" }));
        var sheet = workbookPart.AddNewPart<ChartsheetPart>("rId1");
        var drawings = sheet.AddNewPart<DrawingsPart>("rId1");
        drawings.AddNewPart<ChartPart>("rId1").ChartSpace = Space(new C.PieChart(Series<C.PieChartSeries>("Share", ["A", "B"], [1, 3])));
        sheet.Chartsheet = new Chartsheet(pageSetup.Append(new Drawing { Id = "rId1" }));
    });

    [Fact]
    public void ChartSheet_FillsAPageOfItsOwn()
    {
        var pdf = Converters.XlsxToPdfBytes(ChartSheet());

        var (width, height) = PdfProbe.PageSize(pdf);
        Assert.True(width > height);
        Assert.Contains("Revenue", PdfProbe.Words(pdf));
    }

    [Fact]
    public void ChartSheet_TakesItsMarginsAndHeaderFromItsPageSetup()
    {
        var xlsx = ChartSheet(
            new PageMargins { Left = 2, Right = 1, Top = 1.5, Bottom = 1, Header = 0.5, Footer = 0.5 },
            new HeaderFooter(new OddHeader("&CQuarterly")));

        var section = Model(xlsx).Sections[0];

        Assert.Equal((144.0, 108.0), (section.LeftMargin, section.TopMargin));
        Assert.Contains("Quarterly", PdfProbe.Words(Converters.XlsxToPdfBytes(xlsx)));
    }

    [Fact]
    public void WordChart_IsDrawnInTheParagraph()
    {
        var words = PdfProbe.Words(Converters.DocxToPdfBytes(WordChart(Space(new C.BarChart(
            new C.BarDirection { Val = C.BarDirectionValues.Column },
            Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40]))))));
        Assert.Contains("Revenue", words);
        Assert.All(Regions, region => Assert.Contains(region, words));
    }

    [Fact]
    public void AreaChart_FillsFromItsValuesDownToTheAxis()
    {
        var chart = Chart(new C.AreaChart(Series<C.AreaChartSeries>("Area", Regions, [10, 20, 40])));

        var area = Assert.Single(chart.Items.OfType<RowPolygon>());
        Assert.Equal(FirstAccent, area.Fill);
        Assert.Equal(6, area.Points.Count);
        Assert.Equal(3, (area.Points[5].Y - area.Points[2].Y) / (area.Points[5].Y - area.Points[0].Y) - 1, 0.01);
        Assert.Equal(area.Points[3].Y, area.Points[5].Y, 0.01);
    }

    [Fact]
    public void ScatterChart_PlacesItsPointsByBothValues()
    {
        static C.NumberReference Numbers(params double[] values) => new(new C.NumberingCache(values.Select(
            (value, i) => new C.NumericPoint(new C.NumericValue(value.ToString(CultureInfo.InvariantCulture))) { Index = (uint)i })));
        var chart = Chart(new C.ScatterChart(new C.ScatterStyle { Val = C.ScatterStyleValues.LineMarker },
            new C.ScatterChartSeries(new C.Index { Val = 0 }, new C.Order { Val = 0 },
                new C.XValues(Numbers(1, 2, 4)), new C.YValues(Numbers(10, 20, 40)))));

        var markers = chart.Items.OfType<RowShape>().Where(shape => shape.Fill == FirstAccent && shape.RadiusX > 0).ToList();
        Assert.Equal(3, markers.Count);
        Assert.Equal(2, (markers[2].X - markers[1].X) / (markers[1].X - markers[0].X), 0.01);
        Assert.Equal(2, (markers[1].Y - markers[2].Y) / (markers[0].Y - markers[1].Y), 0.01);
        Assert.Equal(2, chart.Items.OfType<RowLine>().Count(line => line.Color == FirstAccent));
    }

    [Fact]
    public void AxisTitles_AreDrawnBelowThePlotAndTurnedBesideIt()
    {
        static C.Title Title(string text) =>
            new(new C.ChartText(new C.RichText(new A.BodyProperties(), new A.Paragraph(new A.Run(new A.Text(text))))));
        var chart = Chart(new C.BarChart(Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40])),
            new C.CategoryAxis(Title("Region")), new C.ValueAxis(Title("Amount")));

        double Turn(string text) => chart.Items.OfType<RowText>().Single(item => item.Blocks.OfType<Paragraph>()
            .Any(paragraph => paragraph.Inlines.OfType<TextRun>().Any(run => run.Text == text))).Degrees;
        Assert.Equal((0, -90), (Turn("Region"), Turn("Amount")));
    }

    [Fact]
    public void CategoriesWithoutValues_KeepTheirPlaceOnTheAxis()
    {
        var chart = Chart(new C.BarChart(Series<C.BarChartSeries>("Sales", Regions, [10, 20])));

        var labels = chart.Items.OfType<RowText>().SelectMany(item => item.Blocks.OfType<Paragraph>())
            .SelectMany(paragraph => paragraph.Inlines.OfType<TextRun>()).Select(run => run.Text).ToList();
        Assert.Contains("West", labels);
    }

    [Theory]
    [InlineData(false, "2019")]
    [InlineData(true, "2024")]
    public void DateLabels_FollowTheDateSystemOfTheWorkbook(bool date1904, string year)
    {
        var series = Series<C.BarChartSeries>("Sales", [], [43830]);
        var categories = series.GetFirstChild<C.CategoryAxisData>()!;
        categories.RemoveAllChildren();
        categories.Append(new C.NumberReference(new C.NumberingCache(
            new C.FormatCode("\"c\"yyyy"), new C.NumericPoint(new C.NumericValue("43830")) { Index = 0 })));
        series.GetFirstChild<C.Values>()!.Descendants<C.NumberingCache>().Single().PrependChild(new C.FormatCode("\"v\"yyyy"));
        series.Append(new C.DataLabels(new C.ShowValue { Val = true }));

        var chart = ChartRenderer.Render(Space(new C.BarChart(series)), 300, 200, ThemeColors.Office, date1904)!;

        var labels = chart.Items.OfType<RowText>().SelectMany(item => item.Blocks.OfType<Paragraph>())
            .SelectMany(paragraph => paragraph.Inlines.OfType<TextRun>()).Select(run => run.Text).ToList();
        Assert.Contains("c" + year, labels);
        Assert.Contains("v" + year, labels);
    }

    [Fact]
    public void GroupsThatCannotShareThePlot_AreReportedOnce()
    {
        C.BarChart Bars() => new(Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40]));

        Assert.Equal(["chart-group-not-drawn"], Losses(Bars(),
            new C.ScatterChart(Series<C.ScatterChartSeries>("Points", Regions, [1, 2, 3])),
            new C.RadarChart(Series<C.RadarChartSeries>("Radar", Regions, [1, 2, 3]))));
        Assert.Empty(Losses(Bars(), new C.LineChart(Series<C.LineChartSeries>("Trend", Regions, [1, 2, 3]))));
    }

    [Fact]
    public void SeriesOnASecondaryAxis_AreReportedOnce()
    {
        static C.ValueAxis Axis(uint id) => new(new C.AxisId { Val = id });
        static C.LineChart Line(uint axis) =>
            new(Series<C.LineChartSeries>("Trend", Regions, [10, 20, 40]), new C.AxisId { Val = 1 }, new C.AxisId { Val = axis });

        Assert.Equal(["chart-axis-not-drawn"], Losses(Line(2), Line(3), Axis(2), Axis(3)));
        Assert.Empty(Losses(Line(2), Line(2), Axis(2)));
    }

    [Fact]
    public void FurtherRingsOfADoughnut_AreReportedOnce()
    {
        static C.PieChartSeries Ring() => Series<C.PieChartSeries>("Ring", Regions, [1, 2, 3]);

        Assert.Equal(["chart-series-not-drawn"], Losses(new C.DoughnutChart(Ring(), Ring(), Ring())));
        Assert.Empty(Losses(new C.DoughnutChart(Ring())));
    }

    [Theory]
    [InlineData("tx2", "112233")]
    [InlineData("dk2", "112233")]
    [InlineData("bg2", "445566")]
    [InlineData("bg1", "FAFBFC")]
    public void SeriesInASchemeColor_TakesItFromTheTheme(string name, string rgb)
    {
        var scheme = new A.ColorScheme(
            new A.Light1Color(new A.SystemColor { Val = A.SystemColorValues.Window, LastColor = "FAFBFC" }),
            new A.Dark2Color(new A.RgbColorModelHex { Val = "112233" }),
            new A.Light2Color(new A.RgbColorModelHex { Val = "445566" }));
        var series = Series<C.BarChartSeries>("Sales", Regions, [10, 20, 40]);
        series.Append(new C.ChartShapeProperties(new A.SolidFill(new A.SchemeColor { Val = new A.SchemeColorValues(name) })));

        var chart = ChartRenderer.Render(Space(new C.BarChart(series)), 300, 200, ThemeColors.Of(scheme))!;

        var color = SKColor.Parse(rgb);
        Assert.Equal(3, chart.Items.OfType<RowShape>().Count(shape => shape.Fill == color && shape.Height > 10));
    }

    static List<string> Losses(OpenXmlElement group, params OpenXmlElement[] others)
    {
        var warnings = new List<ConversionWarning>();
        Assert.NotNull(ChartRenderer.Render(Space(group, others), 300, 200, ThemeColors.Office, warn: warnings.Add));
        return warnings.Select(warning => warning.Code).ToList();
    }

    static T Series<T>(string name, string[] categories, double[] values) where T : OpenXmlCompositeElement, new()
    {
        var series = new T();
        series.Append(
            new C.Index { Val = 0 },
            new C.Order { Val = 0 },
            new C.SeriesText(new C.StringReference(new C.StringCache(new C.StringPoint(new C.NumericValue(name)) { Index = 0 }))),
            new C.CategoryAxisData(new C.StringReference(new C.StringCache(categories.Select(
                (category, i) => new C.StringPoint(new C.NumericValue(category)) { Index = (uint)i })))),
            new C.Values(new C.NumberReference(new C.NumberingCache(values.Select(
                (value, i) => new C.NumericPoint(new C.NumericValue(value.ToString(CultureInfo.InvariantCulture))) { Index = (uint)i })))));
        return series;
    }

    static C.ChartSpace Space(OpenXmlElement group, params OpenXmlElement[] axes) => new(new C.Chart(
        new C.Title(new C.ChartText(new C.RichText(new A.BodyProperties(), new A.Paragraph(new A.Run(new A.Text("Revenue")))))),
        new C.PlotArea(axes.Prepend(group)),
        new C.Legend(new C.LegendPosition { Val = C.LegendPositionValues.Right })));

    static A.Graphic ChartGraphic() => new(new A.GraphicData(new C.ChartReference { Id = "rIdChart" })
    {
        Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart",
    });

    static byte[] WordChart(C.ChartSpace space) => TestDocx.Create(
        main => main.AddNewPart<ChartPart>("rIdChart").ChartSpace = space,
        new W.Paragraph(new W.Run(new W.Drawing(new Wp.Inline(
            new Wp.Extent { Cx = 300 * 12700, Cy = 200 * 12700 }, new Wp.DocProperties { Id = 1, Name = "Chart" }, ChartGraphic())))));

    static byte[] Workbook(OpenXmlElement group, bool withCell = true, params OpenXmlElement[] axes) =>
        Create(withCell ? [TextRow(1, "cell")] : [], drawings: part =>
        {
            part.AddNewPart<ChartPart>("rIdChart").ChartSpace = Space(group, axes);
            return [new Xdr.TwoCellAnchor(
                Marker<Xdr.FromMarker>(1, 1),
                Marker<Xdr.ToMarker>(7, 16),
                new Xdr.GraphicFrame(
                    new Xdr.NonVisualGraphicFrameProperties(
                        new Xdr.NonVisualDrawingProperties { Id = 2, Name = "Chart 1" },
                        new Xdr.NonVisualGraphicFrameDrawingProperties()),
                    new Xdr.Transform(),
                    ChartGraphic()),
                new Xdr.ClientData())];
        });

    static PDFConverter.Layout.Drawing Chart(OpenXmlElement group, params OpenXmlElement[] axes) =>
        Tables(Workbook(group, true, axes))
            .SelectMany(table => table.Floats).SelectMany(item => item.Items).OfType<RowDrawing>().Single().Drawing;
}
