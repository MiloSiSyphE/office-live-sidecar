using System.Globalization;
using System.Text.Json;

namespace ExcelLive;

// Pure validation and enum mappings, also usable by protocol tests without Excel.
internal static class VisualRules
{
    public static readonly Dictionary<string, int> Types = new()
    {
        ["line"] = 4,
        ["line_markers"] = 65,
        ["column"] = 51,
        ["stacked_column"] = 52,
        ["bar"] = 57,
        ["stacked_bar"] = 58,
        ["area"] = 1,
        ["pie"] = 5,
        ["doughnut"] = -4120
    };
    public static string? SeriesLayer(int? typeId) => typeId switch
    {
        4 or 65 => "Line", // line / line with markers
        51 or 52 or 57 or 58 or 1 => "Fill", // columns, bars, area
        _ => null // do not flatten pie slices or unknown series into one color
    };
    public static readonly Dictionary<string, int> Legends = new()
    { ["none"] = 0, ["top"] = -4160, ["right"] = -4152, ["left"] = -4131, ["bottom"] = -4107 };
    public static readonly Dictionary<string, int> Orientations = new()
    { ["hidden"] = 0, ["row"] = 1, ["column"] = 2, ["page"] = 3 };
    public static readonly Dictionary<string, int> Aggregations = new()
    {
        ["sum"] = -4157,
        ["count"] = -4112,
        ["average"] = -4106,
        ["min"] = -4139,
        ["max"] = -4136,
        ["count_numbers"] = -4113,
        ["product"] = -4149,
        ["stdev"] = -4155
    };
    public static readonly Dictionary<string, int> Layouts = new()
    { ["compact"] = 0, ["tabular"] = 1, ["outline"] = 2 };
    public static string? Label(Dictionary<string, int> mapping, int? value) =>
        mapping.FirstOrDefault(pair => pair.Value == value).Key;
    public static double? Scale(string? s)
    {
        if (s == null || s == "auto") return null;
        if (!double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var n) || !double.IsFinite(n))
            throw new ArgumentException("Use a finite invariant decimal string or auto for an axis limit.");
        return n;
    }
    public static void RequireActions(JsonElement input, string[] allowed, params string[] required)
    {
        foreach (var p in input.EnumerateObject())
            if (p.Name is not ("sheet" or "pivot_name" or "action" or "expected_workbook") && !allowed.Contains(p.Name))
                throw new ArgumentException($"Parameter {p.Name} does not apply to this pivot action.");
        foreach (var field in required)
            if (!input.TryGetProperty(field, out _)) throw new ArgumentException($"Provide {field} for this pivot action.");
    }
}

internal static class VisualTools
{
    internal static readonly Tool[] All =
    [
        new("describe_chart", "Inspect an embedded chart, range bindings, series, axes, placement and actual linked PivotTable.", false,
            new("sheet","Host worksheet"), new("chart_name","Exact embedded chart name, from list_charts")),
        new("modify_chart", "Edit a named chart in place. Inspect first. Supply only changes. To rebind a regular chart, use a separate call with a header/category rectangle and the same number of series. For PivotCharts edit the linked pivot to change data.", true,
            new("sheet","Host worksheet"), new("chart_name","Existing embedded chart name"),
            new("expected_workbook","Require this pinned workbook name before editing",Optional:true),
            new("title","Chart title",Optional:true), new("show_title","Show or hide chart title","boolean",true),
            new("chart_type","Change all series",Optional:true,Choices:VisualRules.Types.Keys.ToArray()),
            new("series_index","One-based visible series index from describe_chart","integer",true),
            new("series_name","Verify this exact displayed series name at series_index",Optional:true),
            new("line_width","Line width in points (0.25–10) for a named regular line. Requires series_index and series_name.","number",true),
            new("series_color_hex","Set line or solid fill color (#RRGGBB) of one regular line, column, bar or area series. Require series_index, verify series_name first. No change to point overrides.",Optional:true),
            new("series_type","Set the type of one regular series for a combination chart",Optional:true,Choices:["line","line_markers","column","stacked_column","area"]),
            new("axis_group","Regular series axis group",Optional:true,Choices:["primary","secondary"]),
            new("data_labels","Show or hide values on a selected series or all series","boolean",true),
            new("label_format","Number format of visible data labels, for example 0.0%",Optional:true),
            new("legend","Hide or move legend",Optional:true,Choices:VisualRules.Legends.Keys.ToArray()),
            new("axis","Which axis to format",Optional:true,Choices:["category","value","secondary_value"]),
            new("axis_title","Axis title",Optional:true), new("axis_format","Tick label number format",Optional:true),
            new("axis_min","Value axis lower bound, as text, or auto",Optional:true),
            new("axis_max","Value axis upper bound, as text, or auto",Optional:true),
            new("gridlines","Show or hide major gridlines","boolean",true),
            new("dest_range","Move and resize to empty A1 rectangle on this sheet",Optional:true),
            new("source_sheet","Worksheet for source_range, defaults to host",Optional:true),
            new("source_range","New A1 rectangle, header row and first column categories. No other edits in this call.",Optional:true)),
        new("list_pivots","List PivotTables and their current locations on a worksheet.",false,
            new Field("sheet","Host worksheet")),
        new("describe_pivot","Read current report range, cache, source, fields, orientations, aggregations and active filters. Use item_field for item names and visibility.",false,
            new("sheet","Host worksheet"),new("pivot_name","Exact PivotTable name"),
            new("item_field","Optional exact field name to inspect items",Optional:true),
            new("offset","Zero-based item offset, up to 100 per page","integer",true)),
        new("modify_pivot","Edit a named worksheet PivotTable in place. Inspect first. One operation per call. Back up before changing layout and allow room for expansion. Refresh may affect reports sharing its cache.",true,
            new("sheet","Host worksheet"),new("pivot_name","Exact existing PivotTable name"),
            new("expected_workbook","Require this pinned workbook name before editing",Optional:true),
            new("action","One operation",Choices:["refresh","move_field","swap_fields","add_value","set_value","layout","filter","clear_filters","move"]),
            new("field","Existing field name. For set_value use the current value field caption. Omit on clear_filters only to clear the whole report.",Optional:true),
            new("other_field","Second row/column field for swap_fields",Optional:true),
            new("orientation","Destination for move_field; page means report filter",Optional:true,Choices:VisualRules.Orientations.Keys.ToArray()),
            new("position","Optional one-based field position","integer",true),
            new("aggregation","For add_value (default sum) or set_value",Optional:true,Choices:VisualRules.Aggregations.Keys.ToArray()),
            new("caption","New display caption for the value field",Optional:true),
            new("number_format","Value field Excel format, e.g. #,##0.00",Optional:true),
            new("layout","Row layout",Optional:true,Choices:VisualRules.Layouts.Keys.ToArray()),
            new("row_grand","Show grand totals for rows","boolean",true),
            new("column_grand","Show grand totals for columns","boolean",true),
            new("item","Single exact item to keep visible, replacing this field's prior filters",Optional:true),
            new("dest_cell","Move report to an empty area starting at this A1 cell on the same worksheet",Optional:true))
    ];
}
