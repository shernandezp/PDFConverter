using System.Globalization;
using DocumentFormat.OpenXml;
using PDFConverter.Layout;
using SkiaSharp;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace PDFConverter;

/// <summary>Draws column, bar, line, pie and doughnut charts from the values saved in the chart part.</summary>
internal static class ChartRenderer
{
    const double Padding = 8;
    const double LabelSize = 9;
    const double TitleSize = 14;
    const double LineHeight = 1.3;
    const double LabelHeight = LabelSize * LineHeight;
    const double CharacterWidth = LabelSize * 0.55;
    const double SwatchSize = 7;
    const double MarkerSize = 5;
    const double DefaultGapWidth = 150;
    const double DefaultHoleSize = 50;
    const double LargestValue = 1e300;
    const int MaxPoints = 100_000;

    const double TitleGap = 4;
    const double SwatchGap = 4;
    const double LegendEntryGap = 10;
    const double LegendGap = 4;
    const double SideLegendGap = 6;
    const double LabelGap = 2;
    const double SideLabelGap = 4;
    const double SideLabelPadding = 6;
    const double LabelBoxWidth = 60;
    const double ColumnLabelOverhang = 20;
    const double SideWidthDivisor = 3;
    const double MinPlotSize = 10;
    const double PieMargin = 2;
    const double PieLabelReach = 1.3;
    const double OutlineWidth = 0.75;
    const double GridLineWidth = 0.5;
    const double AxisLineWidth = 0.75;
    const double SeriesLineWidth = 1.75;

    static readonly SKColor TextColor = new(0x59, 0x59, 0x59);
    static readonly SKColor GridColor = new(0xD9, 0xD9, 0xD9);
    static readonly SKColor AxisColor = new(0xA6, 0xA6, 0xA6);

    readonly record struct NumberFormat(string? Code, bool Date1904)
    {
        public string Text(double value, int decimals) => IsFormat(Code)
            ? ExcelNumberFormat.Apply(value.ToString("R", CultureInfo.InvariantCulture), Code, Date1904)
            : PlainNumber(value, decimals);
    }

    sealed record Series(string Name, List<string?> Categories, List<double?> Values, SKColor Color, SKColor Accent,
        Dictionary<int, SKColor> PointColors, bool ShowsValue, bool ShowsPercent, NumberFormat ValueFormat)
    {
        public SKColor VisibleColor => Color.Alpha == 0 ? Accent : Color;
        public SKColor ColorAt(int index) => PointColors.TryGetValue(index, out var color) ? color : Color;
    }

    sealed record Group(OpenXmlElement Source, List<Series> Series);

    /// <summary>A group with where each value starts and ends on the value axis, per series and category.</summary>
    sealed record StackedGroup(OpenXmlElement Source, List<Series> Series, List<List<(double From, double To)>> Spans);

    sealed class Area
    {
        public double Left, Top, Right, Bottom;
        public double Width => Right - Left;
        public double Height => Bottom - Top;
    }

    sealed record Scale(double Min, double Max, double Step)
    {
        const int TargetTicks = 5;
        const int MaxTicks = 50;
        static readonly int[] StepFactors = [1, 2, 5, 10];

        public int Decimals => Math.Clamp((int)Math.Ceiling(-Math.Log10(Step) - 1e-9), 0, 10);

        public double Share(double value) => Math.Clamp((value - Min) / (Max - Min), 0, 1);

        public List<double> Ticks() =>
            Enumerable.Range(0, Math.Min((int)Math.Floor((Max - Min) / Step + 1e-9) + 1, MaxTicks)).Select(i => Min + i * Step).ToList();

        public static Scale For(List<double> values, C.ValueAxis? axis)
        {
            var fixedMin = axis?.Scaling?.MinAxisValue?.Val?.Value;
            var fixedMax = axis?.Scaling?.MaxAxisValue?.Val?.Value;
            if (fixedMin >= fixedMax) fixedMin = fixedMax = null;

            var min = fixedMin ?? Math.Min(0, values.Min());
            var max = fixedMax ?? Math.Max(0, values.Max());
            if (max <= min && fixedMax != null) min = max - 1;
            else if (max <= min) max = min + 1;

            var rough = (max - min) / TargetTicks;
            var magnitude = Math.Pow(10, Math.Floor(Math.Log10(rough)));
            var step = StepFactors.Select(factor => factor * magnitude).First(candidate => candidate >= rough);
            return new Scale(fixedMin ?? Math.Floor(min / step) * step, fixedMax ?? Math.Ceiling(max / step) * step, step);
        }
    }

    /// <summary>Maps values and categories to the page, whichever way the bars grow.</summary>
    sealed record Plot(Drawing Drawing, Area Bounds, Scale Scale, int Count, bool Horizontal, bool Reversed, bool OnTicks)
    {
        public double Slot => 1.0 / Count;

        public double Position(int index) => OnTicks ? (double)index / (Count - 1) : (index + 0.5) / Count;

        public double Along(double value) => Horizontal
            ? Bounds.Left + Scale.Share(value) * Bounds.Width
            : Bounds.Bottom - Scale.Share(value) * Bounds.Height;

        public double Across(double share)
        {
            if (Reversed) share = 1 - share;
            return Horizontal ? Bounds.Bottom - share * Bounds.Height : Bounds.Left + share * Bounds.Width;
        }

        public (double X, double Y) Point(int index, double value) => (Across(Position(index)), Along(value));

        public Area Bar(double start, double thickness, (double From, double To) span)
        {
            var (a0, a1) = (Across(start), Across(start + thickness));
            var (v0, v1) = (Along(span.From), Along(span.To));
            var ((x0, x1), (y0, y1)) = Horizontal ? ((v0, v1), (a0, a1)) : ((a0, a1), (v0, v1));
            return new Area { Left = Math.Min(x0, x1), Top = Math.Min(y0, y1), Right = Math.Max(x0, x1), Bottom = Math.Max(y0, y1) };
        }

        public void AddValueLine(double value, SKColor color, double width)
        {
            var at = Along(value);
            Drawing.Items.Add(Horizontal
                ? new RowLine(at, at, Bounds.Top, color, width, Bounds.Bottom)
                : new RowLine(Bounds.Left, Bounds.Right, at, color, width));
        }
    }

    public static Drawing? Render(C.ChartSpace space, double width, double height, IReadOnlyList<string> themeColors,
        bool date1904 = false, Action<ConversionWarning>? warn = null)
    {
        var chart = space.GetFirstChild<C.Chart>();
        var groups = new List<Group>();
        foreach (var source in chart?.PlotArea?.ChildElements.Where(IsSupported) ?? [])
        {
            var first = groups.Sum(group => group.Series.Count);
            var series = SeriesOf(source).Select((item, i) => ReadSeries(source, item, first + i, themeColors, date1904)).ToList();
            if (series.Count > 0) groups.Add(new Group(source, series));
        }
        if (groups.Count == 0 || width <= 4 * Padding || height <= 4 * Padding) return null;

        // Kinds that cannot share one plot: the first group decides which of them is drawn.
        var leading = groups[0];
        var isPie = leading.Source is C.PieChart or C.Pie3DChart or C.DoughnutChart;
        groups = isPie ? [leading]
            : groups.Where(group => group.Source is C.ScatterChart == leading.Source is C.ScatterChart).ToList();
        if (warn != null) ReportLosses(chart!.PlotArea!, groups, warn);

        var drawing = new Drawing(width, height);
        drawing.Items.Add(new RowShape(0, 0, width, height, 0, 0, SKColors.White, new BorderEdge(OutlineWidth, GridColor)));
        var area = new Area { Left = Padding, Top = Padding, Right = width - Padding, Bottom = height - Padding };

        var all = groups.SelectMany(group => group.Series).ToList();
        if (Title(chart!, all) is { } title)
        {
            AddText(drawing, title, 0, area.Top, width, ParagraphAlignment.Center, TitleSize);
            area.Top += TitleSize * LineHeight + TitleGap;
        }

        var entries = isPie
            ? all[0].Values.Select((_, i) => (Category(all[0], i), PieColor(all[0], i, themeColors))).ToList()
            : all.Select(series => (series.Name, series.VisibleColor)).ToList();
        if (chart!.Legend is { } legend && entries.Count > 0) AddLegend(drawing, legend, entries, area);

        if (isPie) DrawPie(drawing, leading.Source, all[0], area, themeColors);
        else if (leading.Source is C.ScatterChart) DrawScatter(drawing, all, chart.PlotArea!, area);
        else DrawAxisCharts(drawing, groups, chart.PlotArea!, area);
        return drawing;
    }

    static bool IsSupported(OpenXmlElement element) =>
        element is C.BarChart or C.Bar3DChart or C.LineChart or C.Line3DChart or C.PieChart or C.Pie3DChart or C.DoughnutChart
            or C.AreaChart or C.Area3DChart or C.ScatterChart;

    static IEnumerable<OpenXmlElement> SeriesOf(OpenXmlElement group) => group.ChildElements.Where(child => child.LocalName == "ser");

    static void ReportLosses(C.PlotArea plotArea, List<Group> drawn, Action<ConversionWarning> warn)
    {
        if (plotArea.ChildElements.Count(element => SeriesOf(element).Any()) > drawn.Count)
            warn(new ConversionWarning("chart-group-not-drawn", "A chart combines kinds that are not drawn together; only some of them are drawn."));

        if (drawn[0].Source is C.DoughnutChart && drawn[0].Series.Count > 1)
            warn(new ConversionWarning("chart-series-not-drawn", "Only the first ring of a doughnut chart is drawn."));

        var valueAxes = plotArea.Elements<C.ValueAxis>().Select(axis => axis.AxisId?.Val?.Value).ToHashSet();
        var used = drawn.SelectMany(group => group.Source.Elements<C.AxisId>()).Select(id => id.Val?.Value)
            .Where(valueAxes.Contains).Distinct().Count();
        if (used > (drawn[0].Source is C.ScatterChart ? 2 : 1))
            warn(new ConversionWarning("chart-axis-not-drawn", "A chart has a secondary value axis; its series are drawn on the primary one."));
    }

    static Series ReadSeries(OpenXmlElement group, OpenXmlElement source, int index, IReadOnlyList<string> themeColors, bool date1904)
    {
        var properties = source.GetFirstChild<C.ChartShapeProperties>();
        OpenXmlElement? paint = group is C.LineChart or C.Line3DChart or C.ScatterChart ? properties?.GetFirstChild<A.Outline>() : properties;
        var labels = source.GetFirstChild<C.DataLabels>() ?? group.GetFirstChild<C.DataLabels>();
        var categories = source.ChildElements.FirstOrDefault(child => child.LocalName is "cat" or "xVal");
        var values = source.ChildElements.FirstOrDefault(child => child.LocalName is "val" or "yVal");
        var accent = Parse(ThemeColors.Accent(themeColors, index));
        var categoryFormat = categories?.Descendants<C.NumberingCache>().FirstOrDefault()?.FormatCode?.Text;

        return new Series(
            source.GetFirstChild<C.SeriesText>()?.Descendants<C.NumericValue>().FirstOrDefault()?.Text
                ?? $"Series {(index + 1).ToString(CultureInfo.InvariantCulture)}",
            Points(categories).Select(name => name != null && IsFormat(categoryFormat) && group is not C.ScatterChart
                ? ExcelNumberFormat.Apply(name, categoryFormat, date1904) : name).ToList(),
            Points(values).Select(value => Units.TryParseDouble(value, out var number) && Math.Abs(number) < LargestValue
                ? number : (double?)null).ToList(),
            Color(paint, themeColors) ?? accent,
            accent,
            PointColors(source, themeColors),
            labels?.GetFirstChild<C.ShowValue>()?.Val?.Value == true,
            labels?.GetFirstChild<C.ShowPercent>()?.Val?.Value == true,
            new NumberFormat(values?.Descendants<C.FormatCode>().FirstOrDefault()?.Text, date1904));
    }

    static bool IsFormat(string? format) =>
        !string.IsNullOrEmpty(format) && !format.Equals("General", StringComparison.OrdinalIgnoreCase);

    static List<string?> Points(OpenXmlElement? source)
    {
        var points = new List<string?>();
        var scope = source?.Descendants<C.Level>().FirstOrDefault() ?? source;
        foreach (var point in scope?.Descendants().Where(element => element.LocalName == "pt") ?? [])
        {
            var index = (long)((point as C.StringPoint)?.Index?.Value ?? (point as C.NumericPoint)?.Index?.Value ?? 0);
            if (index > MaxPoints) continue;
            while (points.Count <= index) points.Add(null);
            points[(int)index] = point.GetFirstChild<C.NumericValue>()?.Text;
        }

        // The stated count covers points at the end that carry no value.
        var stated = Math.Min(scope?.Descendants<C.PointCount>().FirstOrDefault()?.Val?.Value ?? 0, MaxPoints);
        while (points.Count < stated) points.Add(null);
        return points;
    }

    static Dictionary<int, SKColor> PointColors(OpenXmlElement source, IReadOnlyList<string> themeColors)
    {
        var colors = new Dictionary<int, SKColor>();
        foreach (var point in source.Elements<C.DataPoint>())
        {
            if (point.Index?.Val?.Value is { } index && index <= MaxPoints
                && Color(point.GetFirstChild<C.ChartShapeProperties>(), themeColors) is { } color)
                colors[(int)index] = color;
        }
        return colors;
    }

    static SKColor Parse(string rgb) => ColorUtils.TryParse(rgb, out var color) ? color : SKColors.Gray;

    /// <summary>Null when the element states no colour; transparent when it states that nothing is painted.</summary>
    static SKColor? Color(OpenXmlElement? properties, IReadOnlyList<string> themeColors)
    {
        if (properties?.GetFirstChild<A.NoFill>() != null) return SKColors.Transparent;
        return properties?.GetFirstChild<A.SolidFill>() is { } fill && ThemeColors.Resolve(fill, themeColors) is { } rgb ? Parse(rgb) : null;
    }

    static SKColor PieColor(Series series, int index, IReadOnlyList<string> themeColors) =>
        series.PointColors.TryGetValue(index, out var color) ? color : Parse(ThemeColors.Accent(themeColors, index));

    static string Category(Series series, int index) =>
        series.Categories.ElementAtOrDefault(index) ?? (index + 1).ToString(CultureInfo.InvariantCulture);

    static string PlainNumber(double value, int decimals) =>
        value.ToString(decimals > 0 ? "#,##0." + new string('#', decimals) : "#,##0", CultureInfo.CurrentCulture);

    static string Percent(double share) => share.ToString("0%", CultureInfo.CurrentCulture);

    // Without a typed title Excel shows the name of the only series.
    static string? Title(C.Chart chart, List<Series> series)
    {
        if (chart.Title == null || chart.AutoTitleDeleted?.Val?.Value == true) return null;

        var typed = string.Concat(chart.Title.Descendants<A.Text>().Select(text => text.Text));
        if (typed.Length == 0) typed = string.Concat(chart.Title.Descendants<C.NumericValue>().Select(value => value.Text));
        return typed.Length > 0 ? typed : series.Count == 1 ? series[0].Name : null;
    }

    static void AddText(Drawing drawing, string text, double x, double y, double width, ParagraphAlignment alignment,
        double size = LabelSize, double degrees = 0)
    {
        var style = new TextStyle(ExcelTableRenderer.DefaultFontFamily, size, Color: TextColor);
        var paragraph = new Paragraph { Alignment = alignment, DefaultStyle = style, NoWrap = true };
        paragraph.Add(new TextRun(text, style));
        drawing.Items.Add(new RowText(x, y, width, size * LineHeight, VerticalAlignment.Top, [paragraph], degrees));
    }

    static void AddCenteredLabel(Drawing drawing, string text, double centerX, double y) =>
        AddText(drawing, text, centerX - LabelBoxWidth / 2, y, LabelBoxWidth, ParagraphAlignment.Center);

    static void AddSideLabel(Drawing drawing, string text, Area area, Area bounds, double centerY) =>
        AddText(drawing, text, area.Left, centerY - LabelHeight / 2, bounds.Left - area.Left - SideLabelGap, ParagraphAlignment.Right);

    static void AddMarker(Drawing drawing, double x, double y, SKColor color) =>
        drawing.Items.Add(new RowShape(x - MarkerSize / 2, y - MarkerSize / 2, MarkerSize, MarkerSize,
            MarkerSize / 2, MarkerSize / 2, color, null));

    static double TextWidth(string text) => text.Length * CharacterWidth;

    static double SideLabelWidth(IEnumerable<string> labels, Area area) =>
        Math.Min(labels.Max(TextWidth) + SideLabelPadding, area.Width / SideWidthDivisor);

    static double EntryWidth((string Name, SKColor Color) entry) => SwatchSize + SwatchGap + TextWidth(entry.Name) + LegendEntryGap;

    static void AddLegend(Drawing drawing, C.Legend legend, List<(string Name, SKColor Color)> entries, Area area)
    {
        var position = legend.LegendPosition?.Val?.InnerText ?? "r";
        if (position is "b" or "t")
        {
            AddLegendLines(drawing, entries, area, atBottom: position == "b");
            return;
        }

        entries = entries.Take(Math.Max(1, (int)(area.Height / LabelHeight))).ToList();
        var width = Math.Min(entries.Max(EntryWidth), area.Width / SideWidthDivisor);
        var top = area.Top + Math.Max(0, (area.Height - entries.Count * LabelHeight) / 2);
        var left = position == "l" ? area.Left : area.Right - width;
        for (var i = 0; i < entries.Count; i++) AddLegendEntry(drawing, entries[i], left, top + i * LabelHeight);
        if (position == "l") area.Left += width + SideLegendGap;
        else area.Right -= width + SideLegendGap;
    }

    static void AddLegendLines(Drawing drawing, List<(string Name, SKColor Color)> entries, Area area, bool atBottom)
    {
        var lines = new List<List<(string Name, SKColor Color)>> { new() };
        foreach (var entry in entries)
        {
            if (lines[^1].Count > 0 && lines[^1].Sum(EntryWidth) + EntryWidth(entry) > area.Width) lines.Add([]);
            lines[^1].Add(entry);
        }

        // A legend never takes more than half the chart; the entries past that are left out.
        lines = lines.Take(Math.Max(1, (int)(area.Height / 2 / LabelHeight))).ToList();
        var height = lines.Count * LabelHeight;
        var y = atBottom ? area.Bottom - height : area.Top;
        foreach (var line in lines)
        {
            var x = area.Left + Math.Max(0, (area.Width - line.Sum(EntryWidth)) / 2);
            foreach (var entry in line)
            {
                AddLegendEntry(drawing, entry, x, y);
                x += EntryWidth(entry);
            }
            y += LabelHeight;
        }
        if (atBottom) area.Bottom -= height + LegendGap;
        else area.Top += height + LegendGap;
    }

    static void AddLegendEntry(Drawing drawing, (string Name, SKColor Color) entry, double x, double y)
    {
        drawing.Items.Add(new RowShape(x, y + (LabelHeight - SwatchSize) / 2, SwatchSize, SwatchSize, 0, 0, entry.Color, null));
        AddText(drawing, entry.Name, x + SwatchSize + SwatchGap, y, EntryWidth(entry), ParagraphAlignment.Left);
    }

    static void DrawPie(Drawing drawing, OpenXmlElement group, Series series, Area area, IReadOnlyList<string> themeColors)
    {
        var values = series.Values.Select(value => Math.Abs(value ?? 0)).ToList();
        var total = values.Sum();
        var radius = Math.Min(area.Width, area.Height) / 2 - PieMargin;
        if (total <= 0 || radius <= 0) return;

        var (centerX, centerY) = (area.Left + area.Width / 2, area.Top + area.Height / 2);
        var angle = (double)(group.GetFirstChild<C.FirstSliceAngle>()?.Val?.Value ?? 0);
        var hole = group is C.DoughnutChart ? (group.GetFirstChild<C.HoleSize>()?.Val?.Value ?? DefaultHoleSize) / 100.0 : 0;
        var labels = new List<(string Text, double Angle)>();

        for (var i = 0; i < values.Count; i++)
        {
            var sweep = values[i] / total * 360;
            if (sweep <= 0) continue;
            drawing.Items.Add(new RowPie(centerX, centerY, radius, angle, sweep, PieColor(series, i, themeColors),
                new BorderEdge(OutlineWidth, SKColors.White)));
            if (series.ShowsPercent) labels.Add((Percent(values[i] / total), angle + sweep / 2));
            else if (series.ShowsValue) labels.Add((series.ValueFormat.Text(values[i], 2), angle + sweep / 2));
            angle += sweep;
        }

        if (hole > 0)
            drawing.Items.Add(new RowShape(centerX - radius * hole, centerY - radius * hole, 2 * radius * hole, 2 * radius * hole,
                radius * hole, radius * hole, SKColors.White, null));

        var distance = radius * (1 + hole) / 2 * (hole > 0 ? 1 : PieLabelReach);
        foreach (var (text, middle) in labels)
        {
            var radians = middle * Math.PI / 180;
            AddCenteredLabel(drawing, text, centerX + Math.Sin(radians) * distance, centerY - Math.Cos(radians) * distance - LabelHeight / 2);
        }
    }

    static void DrawAxisCharts(Drawing drawing, List<Group> groups, C.PlotArea plotArea, Area area)
    {
        var all = groups.SelectMany(group => group.Series).ToList();
        var count = all.Max(series => Math.Max(series.Values.Count, series.Categories.Count));
        if (count == 0) return;

        var stacked = groups.Select(group => new StackedGroup(group.Source, group.Series, StackedValues(group, count))).ToList();
        var valueAxis = plotArea.Elements<C.ValueAxis>().FirstOrDefault();
        var categoryAxes = plotArea.ChildElements.Where(axis => axis is C.CategoryAxis or C.DateAxis).ToList();
        var ends = stacked.SelectMany(group => group.Spans).SelectMany(spans => spans).SelectMany(span => new[] { span.From, span.To });
        var scale = Scale.For(ends.ToList(), valueAxis);
        var ticks = ValueTicks(scale, all[0].ValueFormat, valueAxis, groups.Any(group => Grouping(group.Source) == "percentStacked"));
        var categories = Enumerable.Range(0, count).Select(i => CategoryLabel(all, i)).ToList();

        var horizontal = groups.Any(group => group.Source.GetFirstChild<C.BarDirection>()?.Val?.InnerText == "bar");
        var (valueTitle, categoryTitle) = (AxisTitle(valueAxis), AxisTitle(categoryAxes.FirstOrDefault()));
        var (below, beside) = horizontal ? (valueTitle, categoryTitle) : (categoryTitle, valueTitle);
        ReserveAxisTitles(area, below, beside);

        var valueLabels = SideLabelWidth(ticks.Select(tick => tick.Text), area);
        var bounds = horizontal
            ? PlotBounds(area, SideLabelWidth(categories, area), valueLabels / 2)
            : PlotBounds(area, valueLabels, 0);
        if (bounds == null) return;
        AddAxisTitles(drawing, area, bounds, below, beside);

        // An area chart, or a line chart whose axis crosses at the categories, puts its points on the tick marks.
        var onTicks = count > 1 && valueAxis?.GetFirstChild<C.CrossBetween>()?.Val?.InnerText == "midCat";
        var reversed = categoryAxes.Any(axis => axis.GetFirstChild<C.Scaling>()?.Orientation?.Val?.InnerText == "maxMin");
        var plot = new Plot(drawing, bounds, scale, count, horizontal, reversed, onTicks);

        DrawValueAxis(plot, ticks, area);
        DrawCategoryLabels(plot, categories, area);
        foreach (var group in stacked.Where(group => group.Source is C.AreaChart or C.Area3DChart)) DrawAreas(plot, group);
        foreach (var group in stacked.Where(group => group.Source is C.BarChart or C.Bar3DChart)) DrawBars(plot, group);
        plot.AddValueLine(0, AxisColor, AxisLineWidth);
        foreach (var group in stacked.Where(group => group.Source is C.LineChart or C.Line3DChart)) DrawLines(plot, group);
    }

    static List<(double Value, string Text)> ValueTicks(Scale scale, NumberFormat seriesFormat, C.ValueAxis? axis, bool percent)
    {
        var format = axis?.NumberingFormat is { } numbering && numbering.SourceLinked?.Value != true
            ? seriesFormat with { Code = numbering.FormatCode?.Value }
            : seriesFormat;
        return scale.Ticks().Select(value => (value, percent ? Percent(value) : format.Text(value, scale.Decimals))).ToList();
    }

    static string CategoryLabel(List<Series> all, int index) =>
        all.Select(series => series.Categories.ElementAtOrDefault(index)).FirstOrDefault(name => name != null)
            ?? (index + 1).ToString(CultureInfo.InvariantCulture);

    static Area? PlotBounds(Area area, double leftInset, double rightInset)
    {
        var bounds = new Area
        {
            Left = area.Left + leftInset,
            Top = area.Top + LabelHeight / 2,
            Right = area.Right - rightInset,
            Bottom = area.Bottom - LabelHeight - LabelGap,
        };
        return bounds.Width < MinPlotSize || bounds.Height < MinPlotSize ? null : bounds;
    }

    static void DrawValueAxis(Plot plot, List<(double Value, string Text)> ticks, Area area)
    {
        foreach (var (value, text) in ticks)
        {
            plot.AddValueLine(value, GridColor, GridLineWidth);
            if (plot.Horizontal) AddCenteredLabel(plot.Drawing, text, plot.Along(value), plot.Bounds.Bottom + LabelGap);
            else AddSideLabel(plot.Drawing, text, area, plot.Bounds, plot.Along(value));
        }
    }

    static void DrawCategoryLabels(Plot plot, List<string> categories, Area area)
    {
        var (needed, available) = plot.Horizontal
            ? (LabelHeight, plot.Slot * plot.Bounds.Height)
            : (categories.Max(TextWidth), plot.Slot * plot.Bounds.Width);
        var every = Math.Max(1, (int)Math.Ceiling(needed / available));
        for (var i = 0; i < plot.Count; i += every)
        {
            var middle = plot.Across(plot.Position(i));
            if (plot.Horizontal) AddSideLabel(plot.Drawing, categories[i], area, plot.Bounds, middle);
            else AddText(plot.Drawing, categories[i], middle - every * available / 2, plot.Bounds.Bottom + LabelGap,
                every * available, ParagraphAlignment.Center);
        }
    }

    static void DrawAreas(Plot plot, StackedGroup group)
    {
        foreach (var (series, spans) in group.Series.Zip(group.Spans))
        {
            var filled = Enumerable.Range(0, series.Values.Count).Where(i => series.Values[i] != null).ToList();
            if (filled.Count < 2) continue;
            var outline = filled.Select(i => plot.Point(i, spans[i].To))
                .Concat(Enumerable.Reverse(filled).Select(i => plot.Point(i, spans[i].From))).ToList();
            plot.Drawing.Items.Add(new RowPolygon(outline, series.Color, null));
        }
    }

    static void DrawBars(Plot plot, StackedGroup group)
    {
        var stacked = IsStacked(Grouping(group.Source));
        var gap = (group.Source.GetFirstChild<C.GapWidth>()?.Val?.Value ?? DefaultGapWidth) / 100.0;
        var thickness = plot.Slot / ((stacked ? 1 : group.Series.Count) + gap);
        for (var s = 0; s < group.Series.Count; s++)
        {
            var series = group.Series[s];
            var offset = gap / 2 * thickness + (stacked ? 0 : s * thickness);
            for (var i = 0; i < series.Values.Count; i++)
            {
                if (series.Values[i] is not { } value || series.ColorAt(i).Alpha == 0) continue;
                var bar = plot.Bar(i * plot.Slot + offset, thickness, group.Spans[s][i]);
                plot.Drawing.Items.Add(new RowShape(bar.Left, bar.Top, bar.Width, bar.Height, 0, 0, series.ColorAt(i), null));
                if (series.ShowsValue) AddBarLabel(plot, bar, ValueLabel(plot, series, value));
            }
        }
    }

    static void AddBarLabel(Plot plot, Area bar, string label)
    {
        if (plot.Horizontal)
            AddText(plot.Drawing, label, bar.Right + LabelGap, bar.Top + bar.Height / 2 - LabelHeight / 2, LabelBoxWidth, ParagraphAlignment.Left);
        else
            AddText(plot.Drawing, label, bar.Left - ColumnLabelOverhang, bar.Top - LabelHeight, bar.Width + 2 * ColumnLabelOverhang,
                ParagraphAlignment.Center);
    }

    static string ValueLabel(Plot plot, Series series, double value) => series.ValueFormat.Text(value, Math.Max(plot.Scale.Decimals, 2));

    static void DrawLines(Plot plot, StackedGroup group)
    {
        foreach (var (series, spans) in group.Series.Zip(group.Spans))
        {
            (double X, double Y)? previous = null;
            for (var i = 0; i < series.Values.Count; i++)
            {
                if (series.Values[i] is not { } value)
                {
                    previous = null;
                    continue;
                }
                var point = plot.Point(i, spans[i].To);
                if (series.Color.Alpha == 0)
                    AddMarker(plot.Drawing, point.X, point.Y, series.Accent);
                else if (previous is { } from)
                    plot.Drawing.Items.Add(new RowLine(from.X, point.X, from.Y, series.Color, SeriesLineWidth, point.Y));
                if (series.ShowsValue)
                    AddCenteredLabel(plot.Drawing, ValueLabel(plot, series, value), point.X, point.Y - LabelHeight - LabelGap);
                previous = point;
            }
        }
    }

    static string? AxisTitle(OpenXmlElement? axis)
    {
        var text = string.Concat(axis?.GetFirstChild<C.Title>()?.Descendants<A.Text>().Select(run => run.Text) ?? []);
        return text.Length > 0 ? text : null;
    }

    static void ReserveAxisTitles(Area area, string? below, string? beside)
    {
        if (below != null) area.Bottom -= LabelHeight + LabelGap;
        if (beside != null) area.Left += LabelHeight + LabelGap;
    }

    // The title beside the plot reads upwards, as Excel turns it.
    static void AddAxisTitles(Drawing drawing, Area area, Area bounds, string? below, string? beside)
    {
        if (below != null) AddText(drawing, below, bounds.Left, area.Bottom + LabelGap, bounds.Width, ParagraphAlignment.Center);
        if (beside != null)
            AddText(drawing, beside, area.Left - LabelHeight - LabelGap, bounds.Bottom, bounds.Height, ParagraphAlignment.Center, degrees: -90);
    }

    static void DrawScatter(Drawing drawing, List<Series> series, C.PlotArea plotArea, Area area)
    {
        var points = series.Select(ScatterPoints).ToList();
        var all = points.SelectMany(list => list).ToList();
        if (all.Count == 0) return;

        var axes = plotArea.Elements<C.ValueAxis>().ToList();
        var across = axes.FirstOrDefault(axis => axis.AxisPosition?.Val?.InnerText is "b" or "t") ?? axes.FirstOrDefault();
        var along = axes.FirstOrDefault(axis => axis != across);
        var xScale = Scale.For(all.Select(point => point.X).ToList(), across);
        var yScale = Scale.For(all.Select(point => point.Y).ToList(), along);

        var (below, beside) = (AxisTitle(across), AxisTitle(along));
        ReserveAxisTitles(area, below, beside);
        var yLabels = yScale.Ticks().Select(tick => PlainNumber(tick, yScale.Decimals));
        var bounds = PlotBounds(area, SideLabelWidth(yLabels, area), TextWidth(PlainNumber(xScale.Max, xScale.Decimals)) / 2);
        if (bounds == null) return;
        AddAxisTitles(drawing, area, bounds, below, beside);

        double X(double value) => bounds.Left + xScale.Share(value) * bounds.Width;
        double Y(double value) => bounds.Bottom - yScale.Share(value) * bounds.Height;

        foreach (var tick in yScale.Ticks())
        {
            drawing.Items.Add(new RowLine(bounds.Left, bounds.Right, Y(tick), GridColor, GridLineWidth));
            AddSideLabel(drawing, PlainNumber(tick, yScale.Decimals), area, bounds, Y(tick));
        }
        foreach (var tick in xScale.Ticks())
            AddCenteredLabel(drawing, PlainNumber(tick, xScale.Decimals), X(tick), bounds.Bottom + LabelGap);
        var (zeroX, zeroY) = (X(Math.Max(xScale.Min, 0)), Y(Math.Max(yScale.Min, 0)));
        drawing.Items.Add(new RowLine(bounds.Left, bounds.Right, zeroY, AxisColor, AxisLineWidth));
        drawing.Items.Add(new RowLine(zeroX, zeroX, bounds.Top, AxisColor, AxisLineWidth, bounds.Bottom));

        var joined = plotArea.Elements<C.ScatterChart>().FirstOrDefault()?.ScatterStyle?.Val?.InnerText is not ("marker" or "none");
        foreach (var (item, values) in series.Zip(points))
        {
            var placed = values.Select(point => (X: X(point.X), Y: Y(point.Y))).ToList();
            for (var i = 0; i < placed.Count; i++)
            {
                if (joined && item.Color.Alpha != 0 && i > 0)
                    drawing.Items.Add(new RowLine(placed[i - 1].X, placed[i].X, placed[i - 1].Y, item.Color, SeriesLineWidth, placed[i].Y));
                AddMarker(drawing, placed[i].X, placed[i].Y, item.VisibleColor);
            }
        }
    }

    static List<(double X, double Y)> ScatterPoints(Series series) => Enumerable.Range(0, series.Values.Count)
        .Where(i => series.Values[i] != null)
        .Select(i => (Units.TryParseDouble(series.Categories.ElementAtOrDefault(i), out var x) ? x : i + 1, series.Values[i]!.Value))
        .ToList();

    static string Grouping(OpenXmlElement group) =>
        group.GetFirstChild<C.BarGrouping>()?.Val?.InnerText ?? group.GetFirstChild<C.Grouping>()?.Val?.InnerText ?? "clustered";

    static bool IsStacked(string grouping) => grouping is "stacked" or "percentStacked";

    static List<List<(double From, double To)>> StackedValues(Group group, int count)
    {
        var grouping = Grouping(group.Source);
        var stacked = IsStacked(grouping);
        var percent = grouping == "percentStacked";
        var positive = new double[count];
        var negative = new double[count];
        var totals = Enumerable.Range(0, count)
            .Select(i => group.Series.Sum(series => Math.Abs(series.Values.ElementAtOrDefault(i) ?? 0))).ToArray();

        var result = new List<List<(double, double)>>();
        foreach (var series in group.Series)
        {
            var spans = new List<(double, double)>();
            for (var i = 0; i < count; i++)
            {
                var value = series.Values.ElementAtOrDefault(i) ?? 0;
                if (percent) value = totals[i] > 0 ? value / totals[i] : 0;
                if (!stacked)
                {
                    spans.Add((0, value));
                    continue;
                }

                // Shares that add up to one whole can overshoot it in the last binary digit.
                var sums = value >= 0 ? positive : negative;
                var end = percent ? Math.Round(sums[i] + value, 9) : sums[i] + value;
                spans.Add((sums[i], end));
                sums[i] = end;
            }
            result.Add(spans);
        }
        return result;
    }
}
