using System.Text.Json;

namespace ExcelLive;

// The only legal dispatch sequences are edges of this graph. No arbitrary
// dispatch names, parent/application hops, formulas, filenames or callbacks.
internal static class NativeRules
{
    internal sealed record Node(string Iid, string Children = "", string Read = "", string Write = "", string Methods = "")
    {
        public string[] Paths => Tokens(Children);
        public string[] Writable => Tokens(Write);
        public string[] Readable => Tokens(Read).Concat(Writable).ToArray();
        public string[] Calls => Tokens(Methods);
        static string[] Tokens(string s) => s.Split(' ', StringSplitOptions.RemoveEmptyEntries);
    }

    const string Color = "Color ColorIndex TintAndShade ThemeColor";
    const string Position = "Left Top Width Height";
    const string Title = "Text Left Top Orientation";
    const string Format = "Format";
    const string Labels = "ShowCategoryName ShowSeriesName ShowValue ShowPercentage ShowLegendKey NumberFormat NumberFormatLinked Position Orientation";
    const string Dimensions = "Format Font";
    // GUID prefixes from Excel and Office type libraries. Every step must
    // support its expected interface, including sheet vs. chart sheet roots.
    internal static readonly Dictionary<string, Node> Types = new()
    {
        ["Workbook"] = new("000208da", "Worksheets:Worksheet:name Charts:Chart:name", "Name ReadOnly Saved HasVBProject ProtectStructure Date1904"),
        ["Worksheet"] = new("000208d8", "Range:Range:a1 ChartObjects:ChartObject:name Shapes:Shape:name PivotTables:PivotTable:name ListObjects:ListObject:name PageSetup Tab", "Name Index Visible ProtectContents AutoFilterMode FilterMode", "DisplayPageBreaks"),
        ["ChartObject"] = new("000208cf", "Chart", "Name", Position + " Placement PrintObject Visible"),
        ["Chart"] = new("000208d6", "SeriesCollection:Series:index Axes:Axis:axes ChartGroups:ChartGroup:index ChartTitle ChartArea PlotArea Legend PivotLayout Shapes:Shape:name", "Name", "HasTitle HasLegend ChartType ChartStyle ChartColor DisplayBlanksAs PlotVisibleOnly ShowAllFieldButtons", "Refresh"),
        ["ChartGroup"] = new("00020859", "", "Index", "GapWidth Overlap DoughnutHoleSize FirstSliceAngle VaryByCategories"),
        ["PivotLayout"] = new("0002444a", "PivotTable"),
        ["Series"] = new("0002086b", "Points:Point:index DataLabels Trendlines:Trendline:index Format", "Name Formula PlotOrder", "ChartType AxisGroup HasDataLabels MarkerStyle MarkerSize MarkerForegroundColor MarkerBackgroundColor Smooth Explosion InvertIfNegative", "ApplyDataLabels"),
        ["Point"] = new("0002086a", "Format DataLabel", "Left Top Width Height", "HasDataLabel MarkerStyle MarkerSize MarkerForegroundColor MarkerBackgroundColor Explosion InvertIfNegative", "ApplyDataLabels"),
        ["Trendline"] = new("000208be", "Format DataLabel", "Name", "Type Order Period DisplayEquation DisplayRSquared Forward Backward"),
        ["DataLabels"] = new("000208b3", "Format Font Item:DataLabel:index", "Count", Labels),
        ["DataLabel"] = new("000208b2", Dimensions, "Text", Labels + " Left Top"),
        ["Axis"] = new("00020848", "Format AxisTitle TickLabels MajorGridlines:Gridlines MinorGridlines:Gridlines", "Type AxisGroup",
            "HasTitle HasMajorGridlines HasMinorGridlines MinimumScale MaximumScale MinimumScaleIsAuto MaximumScaleIsAuto MajorUnit MinorUnit MajorUnitIsAuto MinorUnitIsAuto TickLabelSpacing TickLabelPosition MajorTickMark MinorTickMark Crosses CrossesAt ReversePlotOrder ScaleType LogBase DisplayUnit CategoryType"),
        ["AxisTitle"] = new("0002084a", Dimensions, "", Title),
        ["ChartTitle"] = new("00020849", Dimensions, "", Title),
        ["TickLabels"] = new("000208c9", Dimensions, "", "NumberFormat NumberFormatLinked Orientation Alignment Offset"),
        ["Gridlines"] = new("000208c3", Format),
        ["ChartArea"] = new("000208cc", Dimensions, "Width Height", "RoundedCorners"),
        ["PlotArea"] = new("000208cb", Format, "", Position + " InsideLeft InsideTop InsideWidth InsideHeight"),
        ["Legend"] = new("000208cd", "Format Font LegendEntries:LegendEntry:index", "", Position + " Position IncludeInLayout"),
        ["LegendEntry"] = new("000208ba", "LegendKey Font", "Index"),
        ["LegendKey"] = new("000208bc", Format, "", "MarkerStyle MarkerSize MarkerForegroundColor MarkerBackgroundColor"),
        ["Shape"] = new("00024439", "Line Fill Shadow TextFrame2", "Name Type", "Left Top Width Height Rotation LockAspectRatio Visible AlternativeText"),
        ["Format"] = new("000244b2", "Line Fill Shadow TextFrame2"),
        ["Line"] = new("000c0317", "ForeColor:Color BackColor:Color", "", "Visible Weight DashStyle Style Transparency BeginArrowheadStyle EndArrowheadStyle"),
        ["Fill"] = new("000c0314", "ForeColor:Color BackColor:Color", "Type", "Visible Transparency", "Solid Patterned"),
        ["Shadow"] = new("000c031b", "ForeColor:Color", "", "Visible Transparency Blur OffsetX OffsetY Size"),
        ["Color"] = new("000c0312", "", "Type", "RGB TintAndShade ObjectThemeColor Brightness"),
        ["TextFrame2"] = new("000c0398", "TextRange:TextRange2", "HasText", "AutoSize WordWrap VerticalAnchor MarginLeft MarginRight MarginTop MarginBottom"),
        ["TextRange2"] = new("000c0397", "Font:Font2", "Text Length"),
        ["Font2"] = new("000c039a", "Fill Line Shadow", "", "Name Size Bold Italic UnderlineStyle Spacing"),
        ["Font"] = new("0002084d", "", "", "Name Size Bold Italic Underline Strikethrough " + Color),
        ["Range"] = new("00020846", "Interior Font Borders:Border:border", "Address Row Column Width Height HasFormula Text Formula Value2 MergeCells", "NumberFormat HorizontalAlignment VerticalAlignment Orientation WrapText ShrinkToFit IndentLevel ColumnWidth RowHeight"),
        ["Interior"] = new("00020870", "", "", "Pattern PatternColor " + Color),
        ["Border"] = new("00020854", "", "", "LineStyle Weight " + Color),
        ["Tab"] = new("00024469", "", "", Color),
        ["PageSetup"] = new("000208b4", "", "PrintArea PrintTitleRows PrintTitleColumns", "Orientation Zoom FitToPagesWide FitToPagesTall CenterHorizontally CenterVertically PrintGridlines PrintHeadings TopMargin BottomMargin LeftMargin RightMargin"),
        ["PivotTable"] = new("00020872", "PivotFields:PivotField:name DataFields:PivotField:name", "Name CacheIndex", "RowGrand ColumnGrand ShowDrillIndicators ShowTableStyleRowStripes ShowTableStyleColumnStripes DisplayFieldCaptions TableStyle2"),
        ["PivotField"] = new("00020874", "PivotItems:PivotItem:name", "Name SourceName Orientation Position Function AllItemsVisible", "NumberFormat ShowAllItems"),
        ["PivotItem"] = new("00020876", "", "Name Position Visible"),
        ["ListObject"] = new("00024471", "ListColumns:ListColumn:name", "Name DisplayName SourceType", "TableStyle ShowTableStyleRowStripes ShowTableStyleColumnStripes ShowTableStyleFirstColumn ShowTableStyleLastColumn"),
        ["ListColumn"] = new("00024473", "", "Name Index TotalsCalculation")
    };
    public static string Iid(string kind) => Types[kind].Iid + "-0000-0000-c000-000000000046";
    public static (string Member, string Kind, object[] Values) Step(string kind, JsonElement input)
    {
        if (input.ValueKind != JsonValueKind.Array || input.GetArrayLength() is < 1 or > 3 ||
            input[0].ValueKind != JsonValueKind.String) throw new ArgumentException("Expected [member, ...arguments].");
        string member = input[0].GetString()!;
        var edge = Types[kind].Paths.Select(s => s.Split(':')).SingleOrDefault(e => e[0] == member)
            ?? throw new ArgumentException($"Unsupported path {kind}.{member}. Use capabilities.");
        int n = input.GetArrayLength() - 1;
        object[] values;
        string? text = n == 1 && input[1].ValueKind == JsonValueKind.String ? input[1].GetString() : null;
        int Integer(int i, int lo, int hi) => input[i].ValueKind == JsonValueKind.Number && input[i].TryGetInt32(out var j) && j >= lo && j <= hi
            ? j : throw new ArgumentException($"Expected an integer in {lo}..{hi}.");
        switch (edge.Length == 3 ? edge[2] : "")
        {
            case "" when n == 0: values = []; break;
            case "name" when text?.Length is > 0 and <= 255 && !text.Any(char.IsControl): values = [text]; break;
            case "index" when n == 1: values = [Integer(1, 1, 1000000)]; break;
            case "border" when n == 1: values = [Integer(1, 5, 12)]; break;
            case "axes" when n is 1 or 2: values = [Integer(1, 1, 3), n == 1 ? 1 : Integer(2, 1, 2)]; break;
            case "a1" when text?.Length is > 0 and <= 32:
                var (a, b) = Cell.Rectangle(text);
                if ((long)(b.Row - a.Row + 1) * (b.Col - a.Col + 1) > 10000) throw new ArgumentException("Range exceeds 10,000 cells.");
                values = [text]; break;
            default: throw new ArgumentException($"Invalid arguments for {edge[^1]} path.");
        }
        return (member, edge.Length == 1 ? member : edge[1], values);
    }
    public static object[] Arguments(string kind, string action, string member, object?[] input)
    {
        Node node = Types[kind];
        if (action == "get" && node.Readable.Contains(member) && input.Length == 0) return [];
        if (action == "call" && node.Calls.Contains(member))
        {
            if (member == "Patterned" && input is [double pattern] && pattern is >= 1 and <= 54 && Math.Truncate(pattern) == pattern)
                return [(int)pattern];
            if (member != "Patterned" && input.Length == 0) return [];
        }
        if (action == "set" && node.Writable.Contains(member) && input.Length == 1)
        {
            if (member is "Text" or "Name" or "NumberFormat" or "TableStyle2" or "TableStyle" or "AlternativeText")
            {
                if (input[0] is string s && s.Length is > 0 and <= 255 && !s.Any(char.IsControl) && !s.TrimStart().StartsWith('=')) return [s];
            }
            else if ((member == "RGB" || member.EndsWith("Color", StringComparison.Ordinal)) && input[0] is string color)
                return [Cells.OleColor(color)];
            else if (input[0] is bool b) return [b];
            else if (input[0] is double d && double.IsFinite(d))
                return [d is >= int.MinValue and <= int.MaxValue && d == Math.Truncate(d) ? (object)(int)d : d];
        }
        throw new ArgumentException($"Unsupported {action} or arguments for {kind}.{member}. Inspect capabilities.");
    }
}
