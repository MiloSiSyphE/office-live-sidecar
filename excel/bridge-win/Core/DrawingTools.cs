namespace ExcelLive;

internal static class DrawingTools
{
    internal static readonly Tool[] All =
    [
        new("list_shapes", "Inspect named drawings, pictures, text boxes and their anchors. Up to 100 per page.", false,
            new("sheet", "Worksheet"), new("shape_name", "Exact name for one drawing", Optional:true),
            new("offset", "Zero-based offset when listing", "integer", true)),
        new("modify_shape", "Edit a named shape or add a horizontal text box. Use list_shapes first. Position pictures with dest_range, preserving locked proportions. Use specialized tools for charts and slicers.", true,
            new("sheet", "Worksheet"), new("shape_name", "Exact existing name or unique name for a new text box"),
            new("action", "Default update. add_textbox requires text and dest_range", Optional:true, Choices:["update","add_textbox"]),
            new("expected_workbook", "Require exact pinned workbook name", Optional:true),
            new("expected_type", "Verify existing numeric shapeType", "integer", true),
            new("dest_range", "Fit inside this empty A1 rectangle on the worksheet", Optional:true),
            new("text", "Replace the text on a text box or AutoShape", Optional:true),
            new("alt_text", "Accessibility description, including for pictures", Optional:true),
            new("font_size", "Text size in points from 1 to 400", "number", true),
            new("font_bold", "Set or clear bold text", "boolean", true),
            new("font_color_hex", "#RRGGBB text color", Optional:true),
            new("fill_color_hex", "#RRGGBB solid background for a text box or AutoShape", Optional:true),
            new("line_color_hex", "#RRGGBB border color", Optional:true)),
        new("list_slicers", "Inspect slicers, shared caches and non-OLAP items (100 per cache per page). Check linked reports before filtering.", false,
            new("sheet", "Only slicers on this worksheet", Optional:true),
            new("slicer_name", "Exact slicer name", Optional:true),
            new("offset", "Zero-based item offset", "integer", true)),
        new("filter_slicer", "Change the shared cache for a named slicer. Applies to ALL connected reports and controls. Supply either items for non-OLAP slicers or clear=true.", true,
            new("sheet", "Host worksheet"), new("slicer_name", "Exact slicer name from list_slicers"),
            new("expected_workbook", "Require exact pinned workbook name", Optional:true),
            new("expected_cache", "Verify cache name from list_slicers", Optional:true),
            new("items", "1 to 30 exact item name strings to select. Replaces previous selection.", "args", true),
            new("clear", "Clear the cache filter", "boolean", true)),
        new("create_slicer", "Create a native Excel slicer from a table (Excel 2013+) or a non-OLAP PivotTable. Specify exactly one source name.", true,
            new("source_sheet", "Worksheet holding the source"),
            new("table_name", "Exact ListObject name", Optional:true),
            new("pivot_name", "Exact PivotTable name", Optional:true),
            new("field", "Exact source column or pivot field name"),
            new("dest_sheet", "Worksheet for the slicer"), new("dest_range", "Empty A1 rectangle, e.g. G2:J16"),
            new("slicer_name", "Unique slicer name"), new("caption", "Defaults to field", Optional:true),
            new("expected_workbook", "Require exact pinned workbook name", Optional:true))
    ];
}
