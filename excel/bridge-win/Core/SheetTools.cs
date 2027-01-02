namespace ExcelLive;

internal static class SheetTools
{
    static Field S(string key,string desc) => new(key,desc);
    static Field O(string key,string desc,string type="string") => new(key,desc,type,true);
    static Field Action(params string[] choices) => new("action","Operation to perform",Choices:choices);
    static readonly Field Sheet=S("sheet","Exact worksheet name");
    static readonly Field Range=S("range","One bounded A1 rectangle");
    static readonly Field FieldIndex=new("field","Column number within range starting at 1","integer");
    static readonly Field Folder=S("path","New absolute local file path in an existing folder. No overwrite.");
    static readonly Field Yes=O("confirm","Set true only after confirming a destructive operation with the user.","boolean");

    internal static readonly Tool[] All = [
        new("workbook_catalog","Inventory pinned workbook objects without scanning cells. Includes charts, shapes, ranges of tables & pivots, queries, connection names, links to slicer caches and chart sheets.",false),
        new("inspect_range","Inspect a range and first cell: formats, formulas, validation, note, dependencies, table or pivot context.",false,Sheet,Range),
        new("find_cells","Search values or formulas locally on one sheet; returns cell coordinates and snippets. Paginated; do not change Excel's Find settings.",false,
            Sheet,S("text","Substring"),O("range","Search within this rectangle, otherwise UsedRange"),O("formulas","Scan formulas instead of values","boolean"),O("case_sensitive","Default false","boolean"),O("offset","Next search start in cells","integer")),
        new("edit_range","Perform native range operations including insert, delete, copy, fill, notes, outline and formatting. Back up before structural changes.",true,
            Sheet,Range,Action("copy","copy_values","clear","clear_contents","clear_formats","fill_down","fill_right","merge","unmerge","insert_down","insert_right","delete_up","delete_left","hide_rows","show_rows","hide_columns","show_columns","autofit_rows","autofit_columns","group_rows","ungroup_rows","group_columns","ungroup_columns","note","remove_note","select","deduplicate"),
            O("dest_sheet","Destination for copy"),O("dest_cell","Top left cell of destination"),O("text","Note text"),O("columns","Dedup keys, 1-based integers. Source includes headers.","args"),Yes),
        new("sort_range","Sort full records by a single field; the range must include each complete row.",true,
            Sheet,Range,FieldIndex,O("descending","Default ascending","boolean"),O("header","Default true","boolean")),
        new("filter_range","Apply native AutoFilter to header + rows, or clear it. Prefer a full table range.",true,
            Sheet,Range,Action("apply","clear"),O("field","1-based field index","integer"),O("criteria","One criterion e.g. >=200 or multiple values e.g. [US,UK]","args")),
        new("modify_table","Manage a named Excel ListObject, including totals, formats, calculated columns and resizing.",true,Sheet,S("table_name","Existing table"),
            Action("rename","style","resize","show_totals","hide_totals","total_function","add_column","calculated_column","clear_filters","band_rows","unlist"),
            O("name","New name or built-in table style"),O("range","New table rectangle including headers"),
            O("column","Column name"),O("formula","Formula for the entire body of a calculated column"),O("function","sum, count, average, min, max, count_numbers or none"),O("enabled","Show row bands","boolean"),Yes),
        new("manage_name","Create a named range, repoint it or delete the workbook-scoped name. Never deletes its cells.",true,
            Action("create","update","delete"),S("name","Workbook-scoped name"),O("sheet","Source sheet"),O("range","A1 address"),Yes),
        new("edit_validation","Apply or clear native input validation, for example a dropdown.",true,
            Sheet,Range,Action("list","whole","decimal","date","length","custom","clear"),O("formula1","List text, =NamedRange, custom formula or lower bound"),O("formula2","Upper bound, inclusive"),O("message","Invalid input message"),Yes),
        new("conditional_format","Add conditional formatting to a range or clear existing rules.",true,
            Sheet,Range,Action("formula","greater","less","equal","data_bar","color_scale","clear"),
            O("formula","Comparison value or Excel expression with ="),O("color","Highlight color #RRGGBB"),Yes),
        new("worksheet_view","Activate or navigate a worksheet, toggle gridlines, zoom, hide/unhide, freeze or unfreeze panes.",true,
            Sheet,Action("activate","goto","freeze","unfreeze","gridlines","zoom","hide","show"),O("cell","Top-left scrollable cell for freeze or address for goto"),O("enabled","Gridlines","boolean"),O("percent","Zoom from 10 to 400","integer")),
        new("sheet_layout","Change print area, orientation, fit to pages and header/footer or sheet tab color.",true,
            Sheet,O("print_area","A1 rectangle or all"),O("landscape","False for portrait","boolean"),O("fit_wide","Pages wide","integer"),O("fit_tall","Pages tall, 0 for automatic","integer"),
            O("header","Center header"),O("footer","Center footer"),O("tab_color","Tab #RRGGBB")),
        new("recalculate","Recalculate one range or worksheet, or all sheets in the current workbook. Does not refresh external connections.",true,
            O("sheet","Worksheet"),O("range","Optional range within sheet")),
        new("save_workbook_copy","Create a full copy including VBA using SaveCopyAs. Preserve file extension and the current workbook. Ask for destination if unclear.",true,Folder),
        new("export_sheet_pdf","Export a worksheet to a new PDF respecting its print area.",true,Sheet,Folder),
        new("excel_object","Advanced native Excel COM access for precise formatting and metadata. Root is workbook or sheet. Use action=capabilities for supported members. Example path [[\"ChartObjects\",\"Chart 1\"],[\"Chart\"],[\"SeriesCollection\",1],[\"Format\"],[\"Line\"]]. Each step is [member, ...arguments]. No script evaluation.",true,
            Action("capabilities","get","set","call"),O("sheet","Omit for workbook root"),O("path","Up to 16 object steps","path"),O("member","Exact supported property or method name"),O("args","Scalar arguments. For set, exactly one value. Color properties accept #RRGGBB.","args"))
    ];
}
