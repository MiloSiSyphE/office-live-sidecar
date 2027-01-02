namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    static string? PivotName(Com chart) => chart.Maybe("PivotLayout")?.Object("PivotTable").Text("Name");

    static object? VisualValue(Com item, string key) => VisualRead<object>(() => item.Get(key)!);
    static int? VisualNumber(Com item, string key) =>
        VisualValue(item, key) is int value ? value : null;

    static (int Kind, int Group) AxisIds(string axis) => axis switch
    {
        "category" => (1, 1),
        "value" => (2, 1),
        "secondary_value" => (2, 2),
        _ => throw new ArgumentException("Invalid axis.")
    };

    static object? DescribeAxis(Com chart, string name)
    {
        var (kind, group) = AxisIds(name);
        if (VisualRead<object>(() => chart.Get("HasAxis", kind, group)!) is not true) return null;
        var axis = chart.Object("Axes", kind, group);
        return new
        {
            axis = name,
            title = axis.Get("HasTitle") is true ? axis.Object("AxisTitle").Text("Text") : null,
            numberFormat = VisualRead(() => axis.Object("TickLabels").Text("NumberFormat")),
            minimum = kind == 2 ? VisualValue(axis, "MinimumScale") : null,
            maximum = kind == 2 ? VisualValue(axis, "MaximumScale") : null,
            minimumAuto = kind == 2 ? VisualValue(axis, "MinimumScaleIsAuto") : null,
            maximumAuto = kind == 2 ? VisualValue(axis, "MaximumScaleIsAuto") : null,
            gridlines = VisualValue(axis, "HasMajorGridlines")
        };
    }

    object DescribeChart(Com frame)
    {
        var chart = frame.Object("Chart");
        var data = chart.Object("SeriesCollection");
        int index = 0;
        var series = Enumerate(data, s =>
        {
            int? typeId = VisualNumber(s, "ChartType");
            return new
            {
                index = ++index,
                name = s.Text("Name"),
                formula = VisualRead(() => s.Text("Formula")),
                points = s.Object("Points").Int("Count"),
                typeId,
                chartType = VisualRules.Label(VisualRules.Types, typeId),
                colorHex = VisualRules.SeriesLayer(typeId) is string part
                    ? Probe(() => DrawingColor(s.Object("Format").Object(part))) : null,
                lineWidth = VisualRules.SeriesLayer(typeId) == "Line"
                    ? VisualRead<object>(() => s.Object("Format").Object("Line").Get("Weight")!) : null,
                axisGroup = VisualNumber(s, "AxisGroup") switch { 1 => "primary", 2 => "secondary", _ => null },
                dataLabels = VisualValue(s, "HasDataLabels"),
                labelFormat = VisualRead(() => s.Object("DataLabels").Text("NumberFormat"))
            };
        });
        int? kind = VisualNumber(chart, "ChartType");
        var source = chart.Maybe("PivotLayout")?.Object("PivotTable");
        int? legendId = chart.Get("HasLegend") is true ? VisualNumber(chart.Object("Legend"), "Position") : 0;
        var axes = new[] { "category", "value", "secondary_value" }
            .Select(axis => DescribeAxis(chart, axis)).Where(a => a != null).ToArray();
        return new
        {
            name = frame.Text("Name"),
            typeId = kind,
            chartType = VisualRules.Label(VisualRules.Types, kind),
            title = chart.Get("HasTitle") is true ? chart.Object("ChartTitle").Text("Text") : null,
            legend = VisualRules.Label(VisualRules.Legends, legendId),
            legendId,
            axes,
            anchor = frame.Object("TopLeftCell").Address(),
            bottomRight = frame.Object("BottomRightCell").Address(),
            width = frame.Get("Width"),
            height = frame.Get("Height"),
            pivot = source?.Text("Name"),
            pivotSheet = source?.Object("Parent").Text("Name"),
            pivotRange = source?.Object("TableRange2").Address(),
            series
        };
    }

    object ListCharts()
    {
        var sheet = Sheet(Arg("sheet"));
        return new
        {
            workbook = Workbook,
            sheet = sheet.Text("Name"),
            charts = Enumerate(sheet.Object("ChartObjects"), DescribeChart)
        };
    }

    (double Left, double Top, double Width, double Height) VisualArea(Com dst, string address, string name, bool moving)
    {
        var (a, b) = Cell.Rectangle(address);
        if ((long)(b.Row - a.Row + 1) * (b.Col - a.Col + 1) > 50000)
            throw new ArgumentException("Chart placement is too large.");
        var area = dst.Range(address);
        if (Convert.ToDouble(app.Object("WorksheetFunction").Call("CountA", area.Raw)) != 0)
            throw new InvalidOperationException("Destination contains data. Choose an empty chart rectangle.");
        double left = Convert.ToDouble(area.Get("Left")), top = Convert.ToDouble(area.Get("Top"));
        double width = Convert.ToDouble(area.Get("Width")), height = Convert.ToDouble(area.Get("Height"));
        if (width < 120 || height < 90)
            throw new ArgumentException("Choose a larger rectangle, for example B4:K21.");
        var shapes = dst.Object("Shapes");
        int count = shapes.Int("Count");
        for (int i = 1; i <= count; i++)
        {
            using var batch = scope.Batch();
            var shape = shapes.Item(i);
            if (StringComparer.OrdinalIgnoreCase.Equals(name, shape.Text("Name")))
            {
                if (moving) continue;
                throw new ArgumentException("Chart name already in use on this sheet.");
            }
            double x = Convert.ToDouble(shape.Get("Left")), y = Convert.ToDouble(shape.Get("Top"));
            if (x < left + width && x + Convert.ToDouble(shape.Get("Width")) > left &&
                y < top + height && y + Convert.ToDouble(shape.Get("Height")) > top)
                throw new InvalidOperationException("Destination overlaps an existing drawing.");
        }
        return (left, top, width, height);
    }

    object CreateChart()
    {
        string? sourceRange = Opt("source_range"), pivotName = Opt("pivot_name");
        string kind = Arg("chart_type"), name = Arg("chart_name"), title = Arg("title");
        var src = Sheet(Arg("source_sheet"));
        var dst = Sheet(Arg("dest_sheet"));
        var data = pivotName == null ? null : src.Object("PivotTables", pivotName).Object("TableRange1");
        var (start,end) = sourceRange == null ? default : Cell.Rectangle(sourceRange);
        var columns = sourceRange == null ? [] : ChartColumns(src,start,end,ChartRules.Strings(args,"series_names"));
        var (left, top, width, height) = VisualArea(dst, Arg("dest_range"), name, false);
        var frame = dst.Object("ChartObjects").Object("Add", left, top, width, height);
        try
        {
            var chart = frame.Object("Chart");
            if (sourceRange == null)
            {
                chart.Call("SetSourceData", data!.Raw, 2); // xlColumns on a PivotTable
            }
            else
            {
                // Excel can mistake a numeric category (e.g. a year) for another
                // series. Set the exact bindings, including the header reference.
                var labels = src.Range($"{new Cell(start.Row + 1, start.Col)}:{new Cell(end.Row, start.Col)}");
                var collection = chart.Object("SeriesCollection");
                for (int i = collection.Int("Count"); i > 0; i--) collection.Item(i).Call("Delete");
                foreach (int col in columns)
                {
                    using var batch = scope.Batch();
                    var entry = collection.Object("NewSeries");
                    entry.Set("Name", "=" + src.Range(new Cell(start.Row, col).ToString()).Text("Address", true, true, 1, true));
                    entry.Set("XValues", labels.Raw);
                    entry.Set("Values", src.Range($"{new Cell(start.Row + 1, col)}:{new Cell(end.Row, col)}").Raw);
                }
            }
            chart.Set("ChartType", ChartRules.TypeId(kind));
            if (!StringComparer.OrdinalIgnoreCase.Equals(pivotName, PivotName(chart)))
                throw new InvalidOperationException("Excel did not create the requested PivotTable binding.");
            if (pivotName != null && !StringComparer.OrdinalIgnoreCase.Equals(
                chart.Object("PivotLayout").Object("PivotTable").Object("Parent").Text("Name"), src.Text("Name")))
                throw new InvalidOperationException("Excel linked a different worksheet.");
            int series = chart.Object("SeriesCollection").Int("Count");
            if (series < 1 || kind == "pie" && series != 1)
                throw new InvalidOperationException("Excel did not bind the requested series.");
            var colors = ChartRules.Strings(args,"series_colors");
            if (colors != null || HasVisual("line_width"))
            {
                string layer = VisualRules.SeriesLayer(ChartRules.TypeId(kind))!;
                var seriesCollection = chart.Object("SeriesCollection");
                if (series != columns.Length) throw new InvalidOperationException("Unexpected chart series count.");
                for (int i = 0; i < series; i++)
                {
                    using var batch = scope.Batch();
                    var part = seriesCollection.Item(i + 1).Object("Format").Object(layer);
                    if (colors != null) DrawColor(part, Cells.OleColor(colors[i]), layer == "Fill");
                    if (args.TryGetProperty("line_width", out var weight)) part.Set("Weight", weight.GetSingle());
                }
            }
            if (HasVisual("axis_format") || HasVisual("axis_title") || HasVisual("gridlines"))
            {
                var axis = chart.Object("Axes",2,1);
                if (Opt("axis_title") is string axisTitle)
                {
                    axis.Set("HasTitle", true);
                    axis.Object("AxisTitle").Set("Text", axisTitle);
                }
                if (Opt("axis_format") is string format) axis.Object("TickLabels").Set("NumberFormat",format);
                if (VisualFlag("gridlines") is bool lines) axis.Set("HasMajorGridlines",lines);
            }
            frame.Object("ShapeRange").Item(1).Set("Name", name);
            chart.Set("HasTitle", true);
            chart.Object("ChartTitle").Set("Text", title);
            string? legend = Opt("legend");
            chart.Set("HasLegend", legend == null ? series > 1 : legend != "none");
            if (legend != null && legend != "none") chart.Object("Legend").Set("Position",VisualRules.Legends[legend]);
            if (sourceRange != null) CheckSeries(chart.Object("SeriesCollection"),src.Text("Name"),start,end,columns);
            return new { workbook = Workbook, sheet = dst.Text("Name"), chart = DescribeChart(frame),
                bindingsVerified = sourceRange != null, valueColumns = columns.Select(Cell.Column).ToArray() };
        }
        catch (Exception error)
        {
            try { frame.Call("Delete"); }
            catch (Exception cleanup)
            {
                throw new InvalidOperationException($"Chart setup failed: {error.Message}. Check the new object; cleanup failed: {cleanup.Message}", error);
            }
            throw;
        }
    }
}
