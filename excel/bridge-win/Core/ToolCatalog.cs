using System.Text.Json;

namespace ExcelLive;

// These definitions drive both the public MCP schemas and validation before binding to Excel.
internal sealed record Field(string Name, string Description, string Type = "string",
    bool Optional = false, string[]? Choices = null)
{
    public object Schema()
    {
        if (Type=="advanced_steps") return AdvancedSpec.Schema();
        if (Type=="roles") return new {type="array",description=Description,maxItems=ReferencePlan.MaxReferences,
            items=new {type="string",@enum=new[]{"source","style","target"}}};
        if (Type is "dependencies" or "destinations") return new {type="array",description=Description,maxItems=Type=="destinations"?ReferencePlan.MaxReferences:64,
            items=new {type="string",minLength=1,maxLength=255}};
        if (Type is "blocks" or "formats" or "strings")
            return new
            {
                type = "array", description = Description, minItems = 1,
                maxItems = Type == "strings" ? 255 : BatchRules.MaxItems,
                items = Type == "strings" ? new { type = "string", maxLength = 255 } : BatchRules.Item(Type).InputSchema()
            };
        var schema = new Dictionary<string, object>
        {
            ["description"] = Description,
            ["type"] = Type is "matrix" or "args" or "path" ? "array" : Type
        };
        if (Choices != null) schema["enum"] = Choices;
        if (Type is "matrix" or "args" or "path")
        {
            var scalar = new { type = new[] { "string", "number", "boolean", "null" } };
            if (Type=="path")
            {
                schema["maxItems"]=16;
                schema["items"]=new {type="array",minItems=1,maxItems=3,items=scalar};
                return schema;
            }
            schema["items"] = Type == "matrix" ? new { type = "array", minItems = 1, items = scalar } : scalar;
            if (Type == "matrix") schema["minItems"] = 1;
            else schema["maxItems"] = 30;
        }
        return schema;
    }

    public void Validate(JsonElement v)
    {
        if (Type=="advanced_steps") { AdvancedSpec.ValidateSteps(v); return; }
        bool valid = Type switch
        {
            "blocks" or "formats" => v.ValueKind == JsonValueKind.Array && v.GetArrayLength() is >= 1 and <= BatchRules.MaxItems,
            "roles" or "dependencies" or "destinations" => v.ValueKind==JsonValueKind.Array && v.GetArrayLength()<=64 &&
                v.EnumerateArray().All(x=>x.ValueKind==JsonValueKind.String && !string.IsNullOrWhiteSpace(x.GetString()) && x.GetString()!.Length<=255),
            "strings" => v.ValueKind == JsonValueKind.Array && v.GetArrayLength() is >= 1 and <= 255 &&
                v.EnumerateArray().All(x => x.ValueKind == JsonValueKind.String && !string.IsNullOrWhiteSpace(x.GetString()) && x.GetString()!.Length <= 255),
            "string" => v.ValueKind == JsonValueKind.String && !string.IsNullOrWhiteSpace(v.GetString())
                && (Choices == null || Choices.Contains(v.GetString())),
            "number" => v.ValueKind == JsonValueKind.Number && v.TryGetDouble(out double n) && double.IsFinite(n),
            "path" => v.ValueKind==JsonValueKind.Array && v.GetArrayLength()<=16 && v.EnumerateArray().All(
                x=>x.ValueKind==JsonValueKind.Array && x.GetArrayLength() is >=1 and <=3 && x[0].ValueKind==JsonValueKind.String && x.EnumerateArray().All(IsScalar)),
            "integer" => v.ValueKind == JsonValueKind.Number && v.TryGetInt32(out int num) && num >= 0,
            "boolean" => v.ValueKind is JsonValueKind.True or JsonValueKind.False,
            "matrix" => v.ValueKind == JsonValueKind.Array && v.GetArrayLength() > 0 &&
                v.EnumerateArray().All(row => row.ValueKind == JsonValueKind.Array &&
                    row.GetArrayLength() > 0 && row.GetArrayLength() == v[0].GetArrayLength() &&
                    row.EnumerateArray().All(IsScalar)),
            "args" => v.ValueKind == JsonValueKind.Array && v.GetArrayLength() <= 30 &&
                v.EnumerateArray().All(IsScalar),
            _ => false
        };
        if (!valid) throw new ArgumentException($"Invalid {Name}, expected {Type} as declared in tools/list.");
        if (Type is "blocks" or "formats")
        {
            var spec = BatchRules.Item(Type);
            foreach (var item in v.EnumerateArray()) spec.Validate(item);
        }
    }

    private static bool IsScalar(JsonElement value) => value.ValueKind switch
    {
        JsonValueKind.String => value.GetString()!.Length <= 32767,
        JsonValueKind.Number => value.TryGetDouble(out var d) && double.IsFinite(d),
        JsonValueKind.True or JsonValueKind.False or JsonValueKind.Null => true,
        _ => false
    };
}

internal sealed record Tool(string Name, string Description, bool Mutates, params Field[] Fields)
{
    // Only build static JSON schemas here; dispatch remains Windows/STA only.
#pragma warning disable CA1416
    internal static readonly Tool[] All =
    [
        ReferencePlan.Definition,
        AdvancedSpec.Definition,
        ..DashboardTools.All,
        FilterSpec.Definition,
        PresentationCheck.Definition,
        new("get_active_context", "Pinned workbook, sheet names and pinned references. Selection previews use the pinned window only and are subject to the current turn’s reference plan. Refresh before editing.", false),
        new("read_range", "Read Value2 and Formula matrices for an A1 rectangle (up to 50,000 cells).", false,
            new("sheet", "Worksheet name"), new("range", "A1 or A1:D20")),
        new("write_range", "Write one rectangular block. Back up first, split large edits (max 10,000 cells). Use is_formula=true for formulas.", true,
            new("sheet", "Worksheet name"), new("start_cell", "Top left A1 cell"),
            new("values", "Rectangular array of rows, null clears a cell", "matrix"),
            new("is_formula", "Use Formula instead of literal Value2", "boolean", true)),
        new("format_range", "Apply only requested styling to an A1 rectangle. Does not change values or formulas. Use inspect_range to sample existing styles. AutoFit affects the width or height of whole columns or rows.", true,
            new("sheet", "Worksheet name"), new("range", "A1 or A1:D20"),
            new("bg_color_hex", "#RRGGBB background", Optional:true),
            new("font_bold", "Set or clear bold", "boolean", true),
            new("number_format", "Excel number format e.g. #,##0.00", Optional:true),
            new("font_color_hex", "#RRGGBB font", Optional:true),
            new("font_name", "Installed font family name, up to 31 characters", Optional:true),
            new("font_size", "Font size in points, 1 through 400", "number", true),
            new("font_italic", "Set or clear italic", "boolean", true),
            new("horizontal_align", "Horizontal alignment", Optional:true, Choices:RangeStyle.Horizontal.Keys.ToArray()),
            new("vertical_align", "Vertical alignment", Optional:true, Choices:RangeStyle.Vertical.Keys.ToArray()),
            new("wrap_text", "Set or clear wrap text", "boolean", true),
            new("border", "Thin continuous lines. Only the selected edges change.", Optional:true, Choices:["outline","grid","bottom"]),
            new("border_color_hex", "#RRGGBB line color, requires border", Optional:true),
            new("autofit", "Measure these cells only. Do not include hidden or merged cells.", Optional:true, Choices:["columns","rows","both"])),
        new("batch_write", "Write 1–32 separate blocks on one sheet in a single operation. Empty, unmerged destinations only, 10,000 cells total. Put headers and labels in literal blocks. Formula blocks require = formulas with local A1 references and common built-in functions (SUMIFS, IFERROR, WEEKNUM etc.).", true,
            new("sheet","Existing worksheet name"), new("blocks","Non-overlapping rectangles. All are checked before writing.", "blocks")),
        new("batch_format", "Apply 1–32 ordered style patches to a worksheet in a single operation, 50,000 cells total. Later patches may overlap earlier ones. Put AutoFit last.", true,
            new("sheet","Existing worksheet name"), new("formats","Same options as format_range per item, excluding sheet.", "formats")),
        new("verify_report", "Read back a report (up to 500 cells), formula count, samples and errors. Optionally check a named chart against expected header names, point counts and actual source references. Supply the report rectangle including headers and category column.", false,
            new("sheet","Source worksheet name"), new("range","Report rectangle, e.g. A1:E13"),
            new("formula_columns","Exact value-column headers that require a live formula on every data row.", "strings",true),
            new("chart_sheet","Chart host if different from source",Optional:true),
            new("chart_name","Exact embedded chart name",Optional:true),
            new("expected_series","Expected exact header names in chart order. Requires chart_name.", "strings",true)),
        new("inspect_workbook_structure", "Map sheets, used ranges, defined names, tables, pivots and explicit cross-sheet dependencies.", false),
        new("diagnose_workbook", "Check formula errors, circular references, possible overwrites, hidden rows/columns, dirty values and broken links. Returns scan coverage.", false,
            new("sheet", "Optional single worksheet", Optional:true),
            new("offset", "Use nextOffset for the next page of up to 500 findings", "integer", true)),
        new("manage_sheet", "Create, duplicate for backup, rename, or move before target_sheet.", true,
            new("action", "Sheet operation", Choices:["create","duplicate","rename","move"]),
            new("sheet_name", "New name for create, otherwise source sheet"),
            new("target_sheet", "New name for rename/duplicate, existing sheet for move. Duplicate defaults to timestamped name.", Optional:true)),
        new("create_pivot_or_table", "Create a structured table in place or on an empty destination, or a PivotTable at a separate empty destination.", true,
            new("source_sheet", "Source worksheet"), new("source_range", "Rectangle including unique headers"),
            new("dest_sheet", "Destination worksheet"), new("dest_cell", "Top left cell"),
            new("table_name", "New table or pivot name"),
            new("kind", "Defaults to table", Optional:true, Choices:["table","pivot"]),
            new("row_field", "Pivot category, defaults to first header", Optional:true),
            new("column_field", "Optional second dimension across columns. Distinct from row_field and value_field.", Optional:true),
            new("value_field", "Pivot sum field, defaults to last header", Optional:true)),
        new("list_charts", "Inspect embedded Excel charts, types, titles, series and actual PivotTable links.", false,
            new Field("sheet","Worksheet name")),
        new("create_chart", "Create a native embedded chart on an empty rectangle. Provide exactly one source_range (headers then categories and numeric series) or pivot_name (an existing PivotTable). A requested PivotChart must be verifiably linked to that PivotTable.", true,
            new("source_sheet", "Worksheet holding the data or PivotTable"),
            new("source_range", "Single A1 rectangle including the field labels in its first row, category labels in first column. Exclude totals.", Optional:true),
            new("pivot_name", "Use this PivotTable as source instead of source_range", Optional:true),
            new("dest_sheet", "Existing worksheet to host the chart"),
            new("dest_range", "Unoccupied A1 rectangle for the chart, e.g. B4:K21"),
            new("chart_name", "Unique chart object name"), new("title", "Chart title"),
            new("chart_type", "Native Excel chart type", Choices:VisualRules.Types.Keys.ToArray()),
            new("series_names","For source_range, select only these exact unique column headers in order. E.g. [\"净成交额\"] for one line. Defaults to all value columns.", "strings",true),
            new("series_colors","One #RRGGBB per selected regular line, column, bar or area series.", "strings",true),
            new("line_width","Line width in points (0.25–10) for all selected lines", "number",true),
            new("legend","Hide or position the legend",Optional:true,Choices:VisualRules.Legends.Keys.ToArray()),
            new("axis_title","Primary value axis title",Optional:true),
            new("axis_format","Primary value axis number format",Optional:true),
            new("gridlines","Show major value axis gridlines","boolean",true)),
        new("vba_project_status", "Start here for every VBA inspection. Reads only HasVBProject. Stop on no_project. No module access, code reading, trust changes or execution.", false),
        new("vba_list_modules", "Only after vba_project_status confirms a project and the user explicitly requests source access. List VB components with source. Requires Trust access to the VBA project object model.", false),
        new("vba_upsert_module", "Replace or add a VBA module after backing up. Export original source first. Document modules must exist.", true,
            new("module_name", "VBComponent name"), new("code", "Complete module source"),
            new("module_type", "Defaults to existing component type or standard", Optional:true, Choices:["standard","class","document"])),
        new("vba_run_macro", "Only on explicit user request, run a VBA procedure in the current workbook. This can affect files or external systems.", true,
            new("macro_name", "Procedure or Module.Procedure"), new("args", "Up to 30 positional scalar arguments", "args", true)),
        ..VisualTools.All,
        ..DrawingTools.All,
        ..SheetTools.All
    ];
#pragma warning restore CA1416

    public object InputSchema() => new
    {
        type = "object",
        properties = Fields.ToDictionary(f => f.Name, f => f.Schema()),
        required = Fields.Where(f => !f.Optional).Select(f => f.Name),
        additionalProperties = false
    };

    public object Schema() => new
    {
        name = Name,
        description = Description,
        inputSchema = InputSchema(),
        annotations = new { readOnlyHint = !Mutates, destructiveHint = Mutates, openWorldHint = Name is "vba_run_macro" or "save_workbook_copy" or "export_sheet_pdf" }
    };

    public void Validate(JsonElement args)
    {
        if (args.ValueKind != JsonValueKind.Object) throw new ArgumentException("Expected an arguments object.");
        var seen = new HashSet<string>();
        foreach (var arg in args.EnumerateObject())
        {
            if (!seen.Add(arg.Name)) throw new ArgumentException($"Duplicate argument {arg.Name}.");
            if (!Fields.Any(f => f.Name == arg.Name)) throw new ArgumentException($"Unknown argument {arg.Name}.");
        }
        foreach (var f in Fields)
            if (args.TryGetProperty(f.Name, out var value)) f.Validate(value);
            else if (!f.Optional) throw new ArgumentException($"Missing argument {f.Name}.");
        if (Name=="check_presentation") PresentationCheck.Validate(args);
        if (Name=="plan_task") ReferencePlan.Validate(args);
        if (Name=="set_dashboard_filters") _=FilterSpec.Parse(args);
        if (Name=="advanced_batch") _=AdvancedSpec.Parse(args);
        if (DashboardTools.All.Contains(this)) DashboardTools.Validate(this,args);
        if (Name == "format_range") _ = new RangeStyle(args);
        if (Name is "batch_write" or "batch_format") BatchRules.Validate(args, Name == "batch_write");
        if (Name is "create_chart" or "verify_report") ChartRules.Validate(args, Name == "verify_report");
        if (Name == "modify_chart") ChartRules.LiteralLabels(args, false);
        if (Name == "modify_chart" && args.TryGetProperty("line_width", out var width) &&
            (width.GetDouble() is < 0.25 or > 10 || !args.TryGetProperty("series_index", out var idx) ||
                idx.GetInt32() < 1 || !args.TryGetProperty("series_name", out _)))
            throw new ArgumentException("Set line_width from 0.25 to 10 with series_index and series_name.");
        if (Name == "modify_chart" && args.TryGetProperty("series_color_hex", out var color))
        {
            _ = Cells.OleColor(color.GetString()!);
            if (!args.TryGetProperty("series_index", out var index) || index.GetInt32() < 1)
                throw new ArgumentException("Supply a one-based series_index to set its color.");
        }
    }
}
