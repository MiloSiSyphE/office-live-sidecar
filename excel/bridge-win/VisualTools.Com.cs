namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    internal object RunVisual(string name)
    {
        if (Opt("expected_workbook") is string expected && !VisualSame(expected, Workbook))
            throw new InvalidOperationException("Pinned workbook changed. Inspect the current context before editing.");
        var sheet = Sheet(Arg("sheet"));
        if (!VisualSame(sheet.Text("Name"), Arg("sheet"))) throw new InvalidOperationException("Worksheet name mismatch.");
        if (name == "list_pivots")
            return new
            {
                workbook = Workbook,
                sheet = sheet.Text("Name"),
                pivots = Enumerate(sheet.Object("PivotTables"), p =>
                new { name = p.Text("Name"), range = p.Object("TableRange2").Address(), cacheIndex = p.Int("CacheIndex") })
            };
        if (name is "describe_chart" or "modify_chart")
        {
            var frame = NamedChart(sheet,Arg("chart_name"));
            if (name == "modify_chart") ModifyChart(sheet, frame);
            return new { workbook = Workbook, sheet = sheet.Text("Name"), chart = DescribeChart(frame) };
        }
        if (name is "describe_pivot" or "modify_pivot")
        {
            var pivot = VisualNamed(sheet.Object("PivotTables"), Arg("pivot_name"));
            if (name == "modify_pivot") ModifyPivot(sheet, pivot);
            return new { workbook = Workbook, sheet = sheet.Text("Name"), pivot = DescribePivot(pivot) };
        }
        throw new ArgumentException("Unknown visual operation.");
    }
    Com NamedChart(Com sheet, string chartName)
    {
        // A pasted drawing can share its name with an existing chart.
        // Excel's Item(name) silently returns the first matching object.
        var shapes = sheet.Object("Shapes");
        int count = shapes.Int("Count"), matches = 0;
        for (int i = 1; i <= count; i++)
        {
            using var batch = scope.Batch();
            if (VisualSame(shapes.Item(i).Text("Name"), chartName)) matches++;
        }
        if (matches != 1)
            throw new ArgumentException($"Expected one drawing named {chartName}, found {matches}. Check list_charts and assign a unique name.");
        return VisualNamed(sheet.Object("ChartObjects"), chartName);
    }

    static bool VisualSame(string? a, string? b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    static Com VisualNamed(Com collection, string name)
    {
        var item = collection.Item(name);
        if (!VisualSame(item.Text("Name"), name)) throw new InvalidOperationException($"Unexpected object returned for {name}.");
        return item;
    }
    bool HasVisual(string key) => args.TryGetProperty(key, out _);
    bool? VisualFlag(string key) => args.TryGetProperty(key, out var e) ? e.GetBoolean() : null;
    int? VisualIndex(string key) => args.TryGetProperty(key, out var e) ? e.GetInt32() : null;
    // Missing optional metadata (e.g. secondary axes, OLAP series formulas)
    // never selects a replacement object or suppresses a write failure.
    static T? VisualRead<T>(Func<T> getter) where T : class
    {
        try { return getter(); }
        catch (Exception e) when (e is InvalidOperationException or System.Runtime.InteropServices.COMException or MissingMemberException) { return null; }
    }
}
