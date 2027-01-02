namespace ExcelLive;

internal static partial class ChartRules
{
    public static int TypeId(string kind) => VisualRules.Types.TryGetValue(kind,out int id)
        ? id : throw new ArgumentException("Use an Excel chart type declared in tools/list.");

    public static void Source(string? range, string? pivot, string kind, int? selected = null)
    {
        if ((range == null) == (pivot == null))
            throw new ArgumentException("Supply exactly one of source_range and pivot_name.");
        if (range == null) return;
        var (a, b) = Cell.Rectangle(range);
        int series = b.Col - a.Col;
        if (b.Row == a.Row || series is < 1 or > 255 || b.Row - a.Row > 32000)
            throw new ArgumentException("Use a header, a category column and 1 to 255 series with 1 to 32000 rows.");
        if (selected is < 1 || selected > series) throw new ArgumentException("Not enough value columns in source_range.");
        if (kind == "pie" && (selected ?? series) != 1)
            throw new ArgumentException("Pie charts require a single series.");
    }
}
