using System.Globalization;

namespace PDFConverter.Layout;

internal sealed class LayoutEngine(FontRegistry fonts, Action<ConversionWarning>? warn = null) : IDisposable
{
    const double FitTolerance = 0.01;
    const double MinimumWrapWidth = 36;
    const int MaxWrapAttempts = 8;
    const double BarInset = 1.5;

    readonly TextMeasurer _measurer = new(fonts, warn);
    int _totalPagesHint = 1;
    (Table Table, RowMeasure[] Rows)? _measuredAhead;

    public void Dispose() => _measurer.Dispose();

    sealed class Flow
    {
        public required Section Section;
        public required double X;
        public required double Width;
        public required List<DrawOp> Ops;
        public double CenteredBy;
        public double HeaderBottom, FooterHeight, ReservedBottom;
        public double Y;
        public double Bottom = double.MaxValue;
        public bool Paginated;
        public bool PageIsEmpty;
        public bool AtExplicitStart;
        public (double X, double Y)? Origin;
        public List<Page>? Pages;
        public Page? Page;
        public Action<Flow>? NewPage;
        public List<Exclusion> Exclusions = [];
        public int? NumberOverride;

        public int PageNumber => NumberOverride ?? Pages?.Count ?? 1;

        public bool EnsureRoom(double height)
        {
            if (!Paginated || PageIsEmpty || Y + height <= Bottom + FitTolerance) return true;
            NewPage!(this);
            return false;
        }
    }

    public List<Page> Layout(Document document)
    {
        var pages = LayoutBody(document);
        if (pages.Count != _totalPagesHint && document.Sections.Any(section => Shows(section.Blocks, FieldKind.NumPages)))
        {
            _totalPagesHint = pages.Count;
            pages = LayoutBody(document);
        }
        _totalPagesHint = pages.Count;
        AddHeadersAndFooters(pages);
        return pages;
    }

    static bool Shows(IEnumerable<Block> blocks, FieldKind field) => blocks.Any(block => block switch
    {
        Paragraph paragraph => paragraph.Inlines.Any(inline => inline is FieldRun run && run.Kind == field),
        Table table => table.Rows.SelectMany(row => row.Cells).OfType<TableCell>().Any(cell => Shows(cell.Blocks, field)),
        FloatingFrame frame => Shows(frame.Blocks, field),
        _ => false,
    });

    List<Page> LayoutBody(Document document)
    {
        var pages = new List<Page>();
        foreach (var section in document.Sections)
        {
            var flow = new Flow
            {
                Section = section,
                X = section.LeftMargin,
                Width = section.ContentWidth,
                Ops = [],
                Paginated = true,
                Pages = pages,
                Origin = (0, 0),
                NewPage = StartPage,
            };
            if (section.BodyClearsHeaders)
            {
                double Reach(double distance, params HeaderFooter[] parts) => parts.Where(part => !part.IsEmpty)
                    .Select(part => distance + LayoutUnpaginated(part.Blocks, section.ContentWidth, 1, section).Height).DefaultIfEmpty(0).Max();
                flow.HeaderBottom = Reach(section.HeaderDistance, section.PrimaryHeader, section.FirstPageHeader, section.EvenPageHeader);
                flow.FooterHeight = Reach(section.FooterDistance, section.PrimaryFooter, section.FirstPageFooter, section.EvenPageFooter);
            }
            StartPage(flow);
            flow.AtExplicitStart = true;
            LayoutBlocks(section.Blocks, flow);
            CenterVertically(flow);
        }
        return pages;
    }

    static void CenterVertically(Flow flow)
    {
        flow.CenteredBy = 0;
        if (!flow.Section.CenterVertically || flow.Page == null || flow.Y >= flow.Bottom) return;
        flow.CenteredBy = (flow.Bottom - flow.Y) / 2;

        var moved = DrawOps.Translate(flow.Page.Body, 0, flow.CenteredBy);
        flow.Page.Body.Clear();
        flow.Page.Body.AddRange(moved);
    }

    static void StartPage(Flow flow)
    {
        CenterVertically(flow);
        var section = flow.Section;
        var page = new Page(section, section.PageWidth, section.PageHeight) { IsFirstOfSection = flow.Page == null };
        foreach (var art in section.Backgrounds)
        {
            page.Background.Add(new ImageOp(art.Image, art.Left, art.Top,
                art.Width > 0 ? art.Width : section.PageWidth,
                art.Height > 0 ? art.Height : section.PageHeight));
        }
        flow.Pages!.Add(page);
        flow.Page = page;
        flow.Ops = page.Body;
        flow.Y = Math.Max(section.TopMargin, flow.HeaderBottom);
        flow.Bottom = section.PageHeight - Math.Max(section.BottomMargin, flow.FooterHeight);
        flow.PageIsEmpty = true;
        flow.AtExplicitStart = false;
        flow.Exclusions.Clear();
        flow.ReservedBottom = 0;
    }

    readonly record struct Exclusion(double Left, double Top, double Right, double Bottom, WrapSide Side);

    static LineGeometry Geometry(Flow flow, double top) => flow.Exclusions.Count == 0
        ? (_, _) => new LineSegment(0, flow.Width)
        : (yOffset, height) => FreeSegment(flow, top + yOffset, height);

    static LineSegment FreeSegment(Flow flow, double y, double height)
    {
        var gap = 0.0;
        for (var attempt = 0; attempt < MaxWrapAttempts; attempt++)
        {
            var (left, right, lowest) = (flow.X, flow.X + flow.Width, 0.0);
            foreach (var exclusion in flow.Exclusions.Where(taken => taken.Bottom > y + gap && taken.Top < y + gap + height))
            {
                var keepsLeftSide = exclusion.Side switch
                {
                    WrapSide.Left => true,
                    WrapSide.Right => false,
                    _ => exclusion.Left - left >= right - exclusion.Right,
                };
                if (keepsLeftSide) right = Math.Min(right, exclusion.Left);
                else left = Math.Max(left, exclusion.Right);
                lowest = Math.Max(lowest, exclusion.Bottom);
            }
            if (right - left >= MinimumWrapWidth || lowest <= y + gap)
                return new LineSegment(left - flow.X, Math.Max(right - left, 1), gap);
            gap = lowest - y;
        }
        return new LineSegment(0, flow.Width, gap);
    }

    string FieldText(FieldKind kind, int pageNumber) =>
        (kind == FieldKind.Page ? pageNumber : _totalPagesHint).ToString(CultureInfo.InvariantCulture);

    void LayoutBlocks(List<Block> blocks, Flow flow)
    {
        for (var i = 0; i < blocks.Count; i++)
        {
            switch (blocks[i])
            {
                case Floating floating:
                    LayoutFloating(floating, flow);
                    continue;
                case Paragraph { KeepWithNext: true } paragraph when flow.Paginated && !flow.PageIsEmpty && i + 1 < blocks.Count:
                    LayoutKeptParagraph(paragraph, blocks[i + 1], flow);
                    break;
                case Paragraph paragraph:
                    LayoutParagraph(paragraph, flow);
                    break;
                case Table table:
                    LayoutTable(table, flow);
                    break;
                case Drawing drawing:
                    flow.EnsureRoom(drawing.Height);
                    PlaceDrawing(drawing, flow.X, flow.Y, flow.Ops, flow.PageNumber);
                    flow.Y += drawing.Height;
                    flow.PageIsEmpty = false;
                    flow.AtExplicitStart = false;
                    break;
            }

            flow.Y = Math.Max(flow.Y, flow.ReservedBottom);
            flow.ReservedBottom = 0;
        }
    }

    void LayoutKeptParagraph(Paragraph paragraph, Block next, Flow flow)
    {
        var pageCount = flow.Pages!.Count;
        var ops = flow.Ops;
        var opsCount = ops.Count;
        var y = flow.Y;

        LayoutParagraph(paragraph, flow);
        if (flow.Pages.Count != pageCount || flow.Y + FirstHeight(next, flow) <= flow.Bottom + FitTolerance) return;

        ops.RemoveRange(opsCount, ops.Count - opsCount);
        flow.Y = y;
        flow.NewPage!(flow);
        LayoutParagraph(paragraph, flow);
    }

    double FirstHeight(Block block, Flow flow)
    {
        if (block is Paragraph paragraph)
            return paragraph.SpaceBefore
                + TextLayout.Layout(paragraph, flow.Width, _measurer, kind => FieldText(kind, flow.PageNumber))[0].Height;
        if (block is not Table { Rows.Count: > 0, ColumnWidths.Count: > 0 } table) return 0;

        var rows = MeasureRows(table, Covered(table), flow.PageNumber);
        _measuredAhead = (table, rows);
        return table.SpaceBefore + rows[0].Height * table.Scale;
    }

    void LayoutParagraph(Paragraph paragraph, Flow flow)
    {
        if (paragraph.PageBreakBefore && flow.Paginated && !flow.PageIsEmpty)
        {
            flow.NewPage!(flow);
            flow.AtExplicitStart = true;
        }

        // Lines made beside a picture keep its outline, so a paragraph that moves to another page is laid out again there.
        var besidePictures = flow.Exclusions.Count > 0;
        List<LaidOutLine> LinesFrom(int atom, double top) => TextLayout.Layout(paragraph, flow.Width, _measurer,
            kind => FieldText(kind, flow.PageNumber), Geometry(flow, top), atom);
        void MoveToNewPage(ref List<LaidOutLine> lines, ref int index)
        {
            flow.NewPage!(flow);
            if (!besidePictures || lines[index].FirstAtom < 0) return;
            (lines, index, besidePictures) = (LinesFrom(lines[index].FirstAtom, flow.Y), 0, false);
        }

        var spaceBefore = flow.Paginated && flow.PageIsEmpty && !flow.AtExplicitStart ? 0 : paragraph.SpaceBefore;
        var lines = LinesFrom(0, flow.Y + spaceBefore);
        if (spaceBefore > 0 && !flow.EnsureRoom(spaceBefore + lines[0].Height))
        {
            spaceBefore = 0;
            if (besidePictures) (lines, besidePictures) = (LinesFrom(0, flow.Y), false);
        }
        flow.Y += spaceBefore;

        var index = 0;
        var firstFragment = true;
        while (index < lines.Count)
        {
            var count = flow.Paginated ? FitCount(paragraph, lines, index, flow) : lines.Count - index;
            if (count == 0)
            {
                MoveToNewPage(ref lines, ref index);
                continue;
            }

            var pageBreak = flow.Paginated ? lines.FindIndex(index, count, line => line.EndsPage) : -1;
            if (pageBreak >= 0) count = pageBreak - index + 1;

            var fragmentStart = flow.Y;
            var fragmentIndex = flow.Ops.Count;
            EmitLines(lines.GetRange(index, count), flow);
            index += count;

            Decorate(paragraph, flow, flow.Ops, fragmentIndex, fragmentStart, firstFragment, index == lines.Count);
            firstFragment = false;

            if (pageBreak < 0 || index == lines.Count) continue;
            MoveToNewPage(ref lines, ref index);
            flow.AtExplicitStart = true;
        }

        flow.Y += paragraph.SpaceAfter;
    }

    void EmitLines(List<LaidOutLine> lines, Flow flow)
    {
        var pageNumber = flow.PageNumber;
        foreach (var line in lines)
        {
            var emitted = flow.Ops.Count;
            TextLayout.Emit(line, flow.X, flow.Y, kind => FieldText(kind, pageNumber), _measurer, flow.Ops);
            foreach (var placeholder in flow.Ops.Skip(emitted).OfType<DrawingOp>().ToList())
            {
                flow.Ops.Remove(placeholder);
                PlaceDrawing(placeholder.Drawing, placeholder.X, placeholder.Y, flow.Ops, pageNumber);
            }
            flow.Y += line.Height;
        }
        flow.PageIsEmpty = false;
        flow.AtExplicitStart = false;
    }

    static int FitCount(Paragraph paragraph, List<LaidOutLine> lines, int index, Flow flow)
    {
        var remaining = lines.Count - index;
        var available = flow.Bottom - flow.Y + FitTolerance;
        var fit = 0;
        double used = 0;
        while (fit < remaining && used + lines[index + fit].Height <= available)
        {
            used += lines[index + fit].Height;
            fit++;
        }

        if (fit >= remaining) return remaining;
        if (flow.PageIsEmpty) return Math.Max(fit, 1);
        if (paragraph.KeepTogether) return 0;
        if (!paragraph.WidowControl || remaining < 2) return fit;

        var leavesOneLineBehind = remaining - fit == 1;
        if (leavesOneLineBehind) fit--;
        var startsWithOneLine = fit == 1 && index == 0;
        return startsWithOneLine ? 0 : fit;
    }

    static void Decorate(Paragraph paragraph, Flow flow, List<DrawOp> ops, int insertAt, double top,
        bool first, bool last)
    {
        var bottom = flow.Y;
        if (bottom <= top) return;
        var left = flow.X + paragraph.LeftIndent;
        var width = Math.Max(flow.Width - paragraph.LeftIndent - paragraph.RightIndent, 0);

        if (paragraph.Shading is { } shading)
            ops.Insert(insertAt, new FillRectOp(left, top, width, bottom - top, shading));

        var borders = paragraph.Borders;
        if (borders == null) return;
        if (first) Edge(borders.Top, left, top, left + width, top, ops);
        if (last) Edge(borders.Bottom, left, bottom, left + width, bottom, ops);
        Edge(borders.Left, left, top, left, bottom, ops);
        Edge(borders.Right, left + width, top, left + width, bottom, ops);
    }

    void LayoutFloating(Floating floating, Flow flow)
    {
        if (floating.ReservesSpace && floating.RelativeVertical == RelativeVertical.Paragraph)
            flow.EnsureRoom(Math.Max(floating.Top, 0) + floating.Height);

        var (x, y) = Position(floating, flow);
        var height = Draw(floating, x, y, flow);
        var taken = new Exclusion(x - floating.DistanceLeft, y - floating.DistanceTop,
            x + floating.Width + floating.DistanceRight, y + height + floating.DistanceBottom, floating.WrapSide);

        if (floating.ReservesSpace)
        {
            flow.Exclusions.Add(taken with { Left = flow.X, Right = flow.X + flow.Width });
            flow.ReservedBottom = Math.Max(flow.ReservedBottom, taken.Bottom);
        }
        else if (floating.WrapSide != WrapSide.None)
        {
            flow.Exclusions.Add(taken);
        }
    }

    static (double X, double Y) Position(Floating floating, Flow flow)
    {
        if (flow.Origin is not { } origin) return (flow.X + floating.Left, flow.Y + floating.Top);

        var section = flow.Section;
        var x = (floating.RelativeHorizontal == RelativeHorizontal.Page ? 0 : section.LeftMargin) + floating.Left - origin.X;
        return floating.RelativeVertical switch
        {
            RelativeVertical.Page => (x, floating.Top - origin.Y),
            RelativeVertical.Margin => (x, section.TopMargin + floating.Top - origin.Y),
            _ => (x, flow.Y + floating.Top),
        };
    }

    double Draw(Floating floating, double x, double y, Flow flow)
    {
        switch (floating)
        {
            case FloatingImage image:
                flow.Ops.Add(new ImageOp(image.Image, x, y, image.Width, image.Height));
                if (image.Url != null) flow.Ops.Add(new LinkOp(x, y, image.Width, image.Height, image.Url));
                return image.Height;

            case FloatingShape { Outline: { IsVisible: true } outline } shape:
                flow.Ops.Add(shape.Height > 0
                    ? new ShapeOp(x, y, shape.Width, shape.Height, 0, 0, shape.Fill, outline)
                    : new LineOp(x, y, x + shape.Width, y, outline.Width, outline.Color));
                return shape.Height;

            case FloatingFrame frame:
                var (ops, contentHeight) = LayoutUnpaginated(frame.Blocks,
                    Math.Max(frame.Width - frame.InsetLeft - frame.InsetRight, 1), flow.PageNumber);
                var height = Math.Max(frame.Height, contentHeight + frame.InsetTop);
                if (frame.Fill != null || frame.Outline != null)
                    flow.Ops.Add(new ShapeOp(x, y, frame.Width, frame.Height > 0 ? frame.Height : height, 0, 0, frame.Fill, frame.Outline));
                flow.Ops.AddRange(DrawOps.Translate(ops, x + frame.InsetLeft, y + frame.InsetTop));
                return height;

            default:
                return 0;
        }
    }

    sealed class CellMeasure
    {
        public required int Column;
        public required List<DrawOp> Ops;
        public required double ContentWidth;
        public required double ContentHeight;
        public required int? PageNumberShown;
    }

    sealed class RowMeasure
    {
        public double Height;
        public List<CellMeasure> Cells = [];
    }

    void LayoutTable(Table table, Flow flow)
    {
        if (table.Rows.Count == 0 || table.ColumnWidths.Count == 0) return;

        var covered = Covered(table);
        var rows = _measuredAhead is { } ahead && ReferenceEquals(ahead.Table, table)
            ? ahead.Rows
            : MeasureRows(table, covered, flow.PageNumber);
        _measuredAhead = null;

        var headerEnd = table.HeaderStart;
        while (headerEnd < table.Rows.Count && table.Rows[headerEnd].IsHeader) headerEnd++;

        new TablePlacer(this, table, rows, covered, headerEnd, FitScale(table, rows, headerEnd, flow), flow).Run();
    }

    // Rows are not split and header rows repeat, so the first scale that fits is found by trying each in turn.
    static double FitScale(Table table, RowMeasure[] rows, int headerEnd, Flow flow)
    {
        var scale = table.Scale;
        if (table.FitPagesTall <= 0 || !flow.Paginated) return scale;

        var pageHeight = flow.Bottom - flow.Section.TopMargin;
        foreach (var candidate in table.FitScales.Where(candidate => candidate <= scale))
        {
            scale = candidate;
            if (PagesNeeded(table, rows, headerEnd, scale, pageHeight) <= table.FitPagesTall) break;
        }
        return scale;
    }

    sealed class TablePlacer(LayoutEngine engine, Table table, RowMeasure[] rows, HashSet<(int Row, int Column)> covered,
        int headerEnd, double scale, Flow flow)
    {
        readonly double _x0 = flow.X + (table.Centered ? Math.Max(0, (flow.Width - table.Width * scale) / 2) : table.LeftIndent);
        readonly double[] _rowTops = new double[rows.Length];
        readonly double[] _offsets = new double[rows.Length + 1];
        readonly Queue<(TableFloat Item, int Order)> _pending = new(
            table.Floats.Select((item, order) => (item, order)).OrderBy(entry => entry.item.Row));
        readonly List<(TableFloat Item, int Order)> _open = [];

        public void Run()
        {
            for (var r = 0; r < rows.Length; r++) _offsets[r + 1] = _offsets[r] + rows[r].Height * scale;

            var firstOnPage = 0;
            flow.Y += table.SpaceBefore;
            var bandTop = flow.Y;

            for (var i = 0; i < rows.Length; i++)
            {
                var page = flow.Ops;
                var bandBottom = flow.Y;
                var newPage = table.Rows[i].PageBreakBefore && flow.Paginated && !flow.PageIsEmpty;
                if (newPage) flow.NewPage!(flow);
                else newPage = !flow.EnsureRoom(rows[i].Height * scale);

                if (newPage)
                {
                    // The page left behind may already have been centred, so its drawings move by as much.
                    PlaceFloats(page, firstOnPage, i - 1, bandTop, bandBottom, flow.CenteredBy);
                    if (i >= headerEnd) RepeatHeaderRows();
                    firstOnPage = i;
                    bandTop = flow.Y;
                }

                _rowTops[i] = flow.Y;
                Place(i);
                flow.PageIsEmpty = false;
                flow.AtExplicitStart = false;
            }
            PlaceFloats(flow.Ops, firstOnPage, rows.Length - 1, bandTop, flow.Bottom);
            flow.Y += table.SpaceAfter;
        }

        void RepeatHeaderRows()
        {
            var headerTop = flow.Y;
            for (var h = table.HeaderStart; h < headerEnd; h++) Place(h);
            foreach (var item in table.Floats.Where(item => item.Row >= table.HeaderStart && item.Row < headerEnd))
                DrawFloat(flow.Ops, item, headerTop + _offsets[item.Row] - _offsets[table.HeaderStart], headerTop, flow.Y);
        }

        void Place(int index)
        {
            if (scale == 1)
            {
                engine.PlaceRow(table, rows, covered, index, _x0, flow.Y, flow.Ops, flow.PageNumber);
            }
            else
            {
                var ops = new List<DrawOp>();
                engine.PlaceRow(table, rows, covered, index, 0, 0, ops, flow.PageNumber);
                flow.Ops.Add(new ScaleOp(_x0, flow.Y, scale, ops));
            }
            flow.Y += rows[index].Height * scale;
        }

        // Floats lie over the cells, so each page draws them after its rows, cut to the band those rows take.
        void PlaceFloats(List<DrawOp> page, int first, int last, double top, double bottom, double shift = 0)
        {
            if (last < first) return;
            var added = false;
            while (_pending.Count > 0 && _pending.Peek().Item.Row <= last)
            {
                _open.Add(_pending.Dequeue());
                added = true;
            }
            if (added) _open.Sort((a, b) => a.Order.CompareTo(b.Order));

            var drawn = new List<DrawOp>();
            foreach (var (item, _) in _open)
            {
                var origin = _rowTops[Math.Max(item.Row, first)] - Math.Max(_offsets[first] - _offsets[item.Row], 0);
                var clipTop = item.ClipTopRow is { } limit && limit >= first && limit <= last ? Math.Max(top, _rowTops[limit]) : top;
                DrawFloat(drawn, item, origin, clipTop, bottom);
            }
            page.AddRange(shift == 0 ? drawn : DrawOps.Translate(drawn, 0, shift));
            _open.RemoveAll(entry => _offsets[entry.Item.Row] + (entry.Item.Top + entry.Item.Height) * scale <= _offsets[last + 1]);
        }

        void DrawFloat(List<DrawOp> page, TableFloat item, double origin, double top, double bottom)
        {
            if (origin + (item.Top + item.Height) * scale < top || origin + item.Top * scale > bottom) return;

            var ops = new List<DrawOp>();
            foreach (var part in item.Items) engine.PlaceItem(part, 0, 0, ops, flow.PageNumber);
            var placed = scale == 1 ? DrawOps.Translate(ops, _x0, origin) : [new ScaleOp(_x0, origin, scale, ops)];
            if (!flow.Paginated)
            {
                page.AddRange(placed);
                return;
            }

            var clipLeft = item.MinX is { } min ? _x0 + min * scale : 0;
            var clipRight = item.MaxX is { } max ? _x0 + max * scale : flow.Section.PageWidth;
            page.Add(new ClipOp(clipLeft, top, clipRight - clipLeft, bottom - top, placed));
        }
    }

    static int PagesNeeded(Table table, RowMeasure[] rows, int headerEnd, double scale, double pageHeight)
    {
        double headers = 0;
        for (var h = table.HeaderStart; h < headerEnd; h++) headers += rows[h].Height * scale;

        var pages = 1;
        double used = 0;
        for (var i = 0; i < rows.Length; i++)
        {
            var height = rows[i].Height * scale;
            if (used > 0 && (table.Rows[i].PageBreakBefore || used + height > pageHeight + FitTolerance))
            {
                pages++;
                used = i >= headerEnd ? headers : 0;
            }
            used += height;
        }
        return pages;
    }

    static HashSet<(int Row, int Column)> Covered(Table table)
    {
        var covered = new HashSet<(int, int)>();
        for (var r = 0; r < table.Rows.Count; r++)
        {
            var cells = table.Rows[r].Cells;
            for (var c = 0; c < cells.Length; c++)
            {
                var cell = cells[c];
                if (cell == null || covered.Contains((r, c))) continue;
                for (var dr = 0; dr < cell.RowSpan; dr++)
                    for (var dc = 0; dc < cell.ColumnSpan; dc++)
                        if ((dr > 0 || dc > 0) && r + dr < table.Rows.Count && c + dc < cells.Length)
                            covered.Add((r + dr, c + dc));
            }
        }
        return covered;
    }

    RowMeasure[] MeasureRows(Table table, HashSet<(int Row, int Column)> covered, int pageNumber)
    {
        var rows = new RowMeasure[table.Rows.Count];
        var spanning = new List<(int Row, int Span, double Height)>();

        for (var r = 0; r < table.Rows.Count; r++)
        {
            var row = table.Rows[r];
            var measure = new RowMeasure { Height = row.MinHeight ?? 0 };
            rows[r] = measure;

            for (var c = 0; c < row.Cells.Length; c++)
            {
                var cell = row.Cells[c];
                if (cell == null || covered.Contains((r, c))) continue;

                var padding = table.PaddingOf(cell);
                var contentWidth = Math.Max(
                    table.WidthOf(c, Math.Min(cell.ColumnSpan, row.Cells.Length - c)) - padding.Left - padding.Right, 1);
                var (ops, contentHeight) = LayoutUnpaginated(cell.Blocks, contentWidth, pageNumber);
                measure.Cells.Add(new CellMeasure
                {
                    Column = c, Ops = ops, ContentWidth = contentWidth, ContentHeight = contentHeight,
                    PageNumberShown = Shows(cell.Blocks, FieldKind.Page) ? pageNumber : null,
                });

                var cellHeight = contentHeight + padding.Top + padding.Bottom;
                if (cell.RowSpan > 1)
                    spanning.Add((r, Math.Min(cell.RowSpan, table.Rows.Count - r), cellHeight));
                else if (!row.ExactHeight && cellHeight > (row.MinHeight ?? 0) + row.HeightSlack)
                    measure.Height = Math.Max(measure.Height, cellHeight);
            }

            if (row.ExactHeight && row.MinHeight is { } exact) measure.Height = exact;
        }

        foreach (var (start, span, height) in spanning)
        {
            double total = 0;
            for (var r = start; r < start + span; r++) total += rows[r].Height;
            var last = start + span - 1;
            if (height > total + table.Rows[last].HeightSlack && !table.Rows[last].ExactHeight) rows[last].Height += height - total;
        }
        return rows;
    }

    void PlaceRow(Table table, RowMeasure[] rows, HashSet<(int Row, int Column)> covered, int rowIndex,
        double x0, double y, List<DrawOp> ops, int pageNumber)
    {
        var row = table.Rows[rowIndex];
        var rowHeight = rows[rowIndex].Height;
        var columnX = x0;

        for (var c = 0; c < row.Cells.Length; columnX += table.ColumnWidths[c], c++)
        {
            if (row.Cells[c] is not { } cell) continue;

            var width = table.ColumnWidths[c];
            if (covered.Contains((rowIndex, c)))
            {
                DrawBorders(cell.Borders, columnX, y, width, rowHeight, ops);
                continue;
            }

            var cellWidth = table.WidthOf(c, Math.Min(cell.ColumnSpan, row.Cells.Length - c));
            var cellHeight = rowHeight + rows.Skip(rowIndex + 1).Take(cell.RowSpan - 1).Sum(below => below.Height);

            if (cell.Shading is { } shading)
                ops.Add(new FillRectOp(columnX, y, cellWidth, cellHeight, shading));
            if (cell.Bar is { } bar)
                ops.Add(new FillRectOp(columnX + BarInset, y + BarInset, Math.Max(cellWidth - 2 * BarInset, 0) * bar.Fraction,
                    Math.Max(cellHeight - 2 * BarInset, 0), bar.Color));

            var content = PlaceCellContent(table, cell, rows[rowIndex].Cells.First(measure => measure.Column == c),
                columnX, y, cellHeight, pageNumber);
            if (row.ExactHeight || cell.ClipContent)
                ops.Add(new ClipOp(columnX - cell.OverflowLeft, y, cellWidth + cell.OverflowLeft + cell.OverflowRight, cellHeight, content));
            else
                ops.AddRange(content);

            DrawBorders(cell.Borders, columnX, y, cell.BordersSpanColumns ? cellWidth : width, cellHeight, ops);
        }

        foreach (var line in row.Lines) PlaceItem(line, x0, y, ops, pageNumber);
        foreach (var box in row.Boxes) PlaceBox(box, x0, y, rowHeight, ops);
    }

    List<DrawOp> PlaceCellContent(Table table, TableCell cell, CellMeasure measure, double x, double y, double cellHeight,
        int pageNumber)
    {
        var measuredForAnotherPage = measure.PageNumberShown is { } shown && shown != pageNumber;
        var content = measuredForAnotherPage ? LayoutUnpaginated(cell.Blocks, measure.ContentWidth, pageNumber).Ops : measure.Ops;

        var padding = table.PaddingOf(cell);
        var room = cellHeight - padding.Top - padding.Bottom - measure.ContentHeight;
        if (!cell.AlignsOverflow) room = Math.Max(0, room);
        var offset = cell.VerticalAlignment switch
        {
            VerticalAlignment.Center => room / 2,
            VerticalAlignment.Bottom => room,
            _ => 0,
        };
        return DrawOps.Translate(content, x + padding.Left, y + padding.Top + offset);
    }

    static void PlaceBox(RowBox box, double x0, double y, double rowHeight, List<DrawOp> ops)
    {
        var top = y + Math.Min(box.Top ?? 0, rowHeight);
        var bottom = y + Math.Min(box.Bottom ?? rowHeight, rowHeight);
        var (left, right) = (x0 + box.StartX, x0 + box.EndX);

        if (box.Fill is { } fill) ops.Add(new FillRectOp(left, top, right - left, bottom - top, fill));
        if (box.Top != null) Edge(box.Outline, left, top, right, top, ops);
        if (box.Bottom != null) Edge(box.Outline, left, bottom, right, bottom, ops);
        Edge(box.Outline, left, top, left, bottom, ops);
        Edge(box.Outline, right, top, right, bottom, ops);
    }

    void PlaceDrawing(Drawing drawing, double x, double y, List<DrawOp> ops, int pageNumber)
    {
        var items = new List<DrawOp>();
        foreach (var item in drawing.Items) PlaceItem(item, x, y, items, pageNumber);
        ops.Add(new ClipOp(x, y, drawing.Width, drawing.Height, items));
    }

    void PlaceItem(IDrawingItem item, double x, double y, List<DrawOp> ops, int pageNumber)
    {
        switch (item)
        {
            case RowLine line:
                ops.Add(new LineOp(x + line.StartX, y + line.OffsetY, x + line.EndX, y + (line.EndOffsetY ?? line.OffsetY),
                    line.Width, line.Color));
                break;
            case RowShape shape:
                ops.Add(new ShapeOp(x + shape.X, y + shape.Y, shape.Width, shape.Height, shape.RadiusX, shape.RadiusY,
                    shape.Fill, shape.Outline));
                break;
            case RowImage image:
                ops.Add(new ImageOp(image.Image, x + image.OffsetX, y + image.OffsetY, image.Width, image.Height));
                break;
            case RowDrawing nested:
                PlaceDrawing(nested.Drawing, x + nested.X, y + nested.Y, ops, pageNumber);
                break;
            case RowPolygon polygon:
                ops.Add(new PolygonOp(x, y, polygon.Points, polygon.Fill, polygon.Outline));
                break;
            case RowPie pie:
                ops.Add(new PieOp(x + pie.CenterX, y + pie.CenterY, pie.Radius, pie.StartDegrees, pie.SweepDegrees,
                    pie.Fill, pie.Outline));
                break;
            case RowText text:
                var (textOps, height) = LayoutUnpaginated(text.Blocks, text.Width, pageNumber);
                var offset = text.Anchor switch
                {
                    VerticalAlignment.Center => Math.Max(0, (text.Height - height) / 2),
                    VerticalAlignment.Bottom => Math.Max(0, text.Height - height),
                    _ => 0,
                };
                if (text.Degrees == 0)
                    ops.AddRange(DrawOps.Translate(textOps, x + text.X, y + text.Y + offset));
                else
                    ops.Add(new ScaleOp(x + text.X, y + text.Y, 1, DrawOps.Translate(textOps, 0, offset), text.Degrees));
                break;
        }
    }

    static void DrawBorders(Borders borders, double x, double y, double width, double height, List<DrawOp> ops)
    {
        var above = borders.Joined && borders.Top is { IsVisible: true } upper ? upper.Width / 2 : 0;
        var below = borders.Joined && borders.Bottom is { IsVisible: true } lower ? lower.Width / 2 : 0;

        Edge(borders.Top, x, y, x + width, y, ops);
        Edge(borders.Bottom, x, y + height, x + width, y + height, ops);
        Edge(borders.Left, x, y - above, x, y + height + below, ops);
        Edge(borders.Right, x + width, y - above, x + width, y + height + below, ops);
    }

    static void Edge(BorderEdge? edge, double x1, double y1, double x2, double y2, List<DrawOp> ops)
    {
        if (edge is not { IsVisible: true } visible) return;
        if (!visible.Double)
        {
            ops.Add(new LineOp(x1, y1, x2, y2, visible.Width, visible.Color, visible.Pattern, visible.Dashes));
            return;
        }

        var third = visible.Width / 3;
        var (dx, dy) = y1 == y2 ? (0.0, third) : (third, 0.0);
        ops.Add(new LineOp(x1 - dx, y1 - dy, x2 - dx, y2 - dy, third, visible.Color));
        ops.Add(new LineOp(x1 + dx, y1 + dy, x2 + dx, y2 + dy, third, visible.Color));
    }

    (List<DrawOp> Ops, double Height) LayoutUnpaginated(List<Block> blocks, double width, int pageNumber,
        Section? section = null, (double X, double Y)? origin = null)
    {
        var flow = new Flow
        {
            Section = section ?? new Section(),
            X = 0,
            Width = width,
            Ops = [],
            Origin = origin,
            NumberOverride = pageNumber,
        };
        LayoutBlocks(blocks, flow);
        return (flow.Ops, flow.Y);
    }

    void AddHeadersAndFooters(List<Page> pages)
    {
        var pageNumber = 0;
        foreach (var page in pages)
        {
            var section = page.Section;
            pageNumber = page.IsFirstOfSection && section.FirstPageNumber is { } first ? first : pageNumber + 1;

            var header = Select(section, page.IsFirstOfSection, pageNumber,
                section.FirstPageHeader, section.EvenPageHeader, section.PrimaryHeader);
            if (!header.IsEmpty)
            {
                var (ops, _) = LayoutUnpaginated(header.Blocks, section.ContentWidth, pageNumber, section,
                    (section.LeftMargin, section.HeaderDistance));
                page.HeadersAndFooters.AddRange(DrawOps.Translate(ops, section.LeftMargin, section.HeaderDistance));
            }

            var footer = Select(section, page.IsFirstOfSection, pageNumber,
                section.FirstPageFooter, section.EvenPageFooter, section.PrimaryFooter);
            if (!footer.IsEmpty)
            {
                var (ops, height) = LayoutUnpaginated(footer.Blocks, section.ContentWidth, pageNumber, section);
                var top = section.PageHeight - section.FooterDistance - height;
                page.HeadersAndFooters.AddRange(DrawOps.Translate(ops, section.LeftMargin, top));
            }
        }
    }

    static HeaderFooter Select(Section section, bool firstOfSection, int pageNumber,
        HeaderFooter first, HeaderFooter even, HeaderFooter primary)
    {
        if (firstOfSection && section.DifferentFirstPage) return first;
        if (section.OddAndEvenPages && pageNumber % 2 == 0) return even;
        return primary;
    }
}
