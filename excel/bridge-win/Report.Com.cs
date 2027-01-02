namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    static int[] ChartColumns(Com source, Cell first, Cell last, string[]? names)
    {
        var row = source.Range($"{first}:{new Cell(first.Row,last.Col)}").Get("Value2");
        return ChartRules.Columns(first.Col,Cells.Matrix(row,1,last.Col-first.Col+1)[0],names);
    }

    void CheckSeries(Com collection, string sourceName, Cell first, Cell last, int[] columns)
    {
        if (collection.Int("Count") != columns.Length)
            throw new InvalidOperationException($"Expected {columns.Length} chart series, found {collection.Int("Count")}.");
        var workbook = Workbook;
        for (int i=0;i<columns.Length;i++)
        {
            using var lease = scope.Batch();
            var series = collection.Item(i+1);
            if (series.Object("Points").Int("Count") != last.Row-first.Row)
                throw new InvalidOperationException($"Series {i+1} has an unexpected point count. Check filters or hidden rows.");
            if (!ChartRules.Bound(series.Text("Formula"),workbook,sourceName,first,last,columns[i],i+1))
                throw new InvalidOperationException($"Series {i+1} does not match the expected header, categories and source column {Cell.Column(columns[i])}.");
        }
    }

    object VerifyReport()
    {
        var source = Sheet(Arg("sheet"));
        var (first,last) = Cell.Rectangle(Arg("range"));
        int rows = last.Row-first.Row+1, cols = last.Col-first.Col+1;
        var area = source.Range(Arg("range"));
        var raw = area.Get("Value2");
        var formulas = area.Get("HasFormula") is false ? null : area.Get("Formula");
        var values = Cells.Matrix(raw,rows,cols);
        int formulaCount = 0;
        var errors = new List<string>();
        var samples = new List<object>();
        var expected = ChartRules.Strings(args,"formula_columns");
        if (expected != null)
        {
            if (rows < 2) throw new ArgumentException("Supply headers and data rows for formula_columns.");
            foreach (var col in ChartRules.Columns(first.Col,values[0],expected))
            {
                string address = $"{new Cell(first.Row+1,col)}:{new Cell(last.Row,col)}";
                if (source.Range(address).Get("HasFormula") is not true)
                    errors.Add($"{address} contains blank or hard-coded cells. Expected formulas in every row.");
            }
        }
        for (int r=0;r<rows;r++)
        for (int c=0;c<cols;c++)
        {
            string address = new Cell(first.Row+r,first.Col+c).ToString();
            if (Cells.Error(Cells.At(raw,r,c)) is string error) errors.Add($"{address} {error}");
            if (formulas == null || Cells.At(formulas,r,c) is not string formula || !formula.StartsWith('=')) continue;
            formulaCount++;
            if (samples.Count < 12) samples.Add(new {address,formula=Clip(formula,360)});
            if (QuotedText.Replace(formula,"").Contains("#REF!",StringComparison.OrdinalIgnoreCase))
                errors.Add($"{address} broken formula reference");
        }
        bool? chartVerified = null;
        object? chart = null;
        if (Opt("chart_name") is string name)
        {
            var host = Opt("chart_sheet") is string tab ? Sheet(tab) : source;
            var frame = NamedChart(host,name);
            chart = DescribeChart(frame);
            if (ChartRules.Strings(args,"expected_series") is { } names)
            {
                chartVerified = false;
                try
                {
                    var columns = ChartRules.Columns(first.Col,values[0],names);
                    CheckSeries(frame.Object("Chart").Object("SeriesCollection"),source.Text("Name"),first,last,columns);
                    chartVerified = true;
                }
                catch (Exception e) when (e is ArgumentException or InvalidOperationException) { errors.Add(e.Message); }
            }
        }
        bool calculationPending = app.Int("CalculationState") != 0;
        if (calculationPending) errors.Add("Excel calculation is pending. Recheck after calculation finishes.");
        return new { workbook = Workbook, sheet = source.Text("Name"), range = area.Address(),
            ok = errors.Count == 0, errors, values, formulaCount, formulaSamples = samples, chart, chartVerified, calculationPending };
    }
}
