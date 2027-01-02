using System.Text.Json;

namespace ExcelLive;

// Journal only location and a catalogued verb, never the tool argument object.
internal readonly record struct Operation(bool Mutating,string Risk,string? Action,string? Sheet,string? Range)
{
    internal static Operation Describe(Tool tool,JsonElement args)
    {
        string? Text(string name) => args.TryGetProperty(name,out var value) && value.ValueKind==JsonValueKind.String
            ? value.GetString() : null;
        string? action=Text("action");
        if (action!=null && !tool.Fields.Any(f=>f.Name=="action" && f.Choices?.Contains(action)==true)) action=null;
        if (tool.Name=="create_pivot_or_table") action=Text("kind")=="pivot" ? "pivot" : "table";
        if (tool.Name=="modify_shape") action??="update";
        bool external=tool.Name is "save_workbook_copy" or "export_sheet_pdf";
        bool mutating=tool.Mutates && !external &&
            !(tool.Name=="excel_object" && action is "get" or "capabilities");
        string risk=external ? "external" : !mutating ? "read" :
            tool.Name is "vba_run_macro" or "vba_upsert_module" ||
                action is "clear" or "clear_contents" or "deduplicate" or "delete" or "delete_up" or "delete_left" or "unlist"
                ? "high" : "write";
        string? sheet=Text("dest_sheet")??Text("sheet")??Text("sheet_name")??Text("source_sheet");
        string? range=Text("dest_range")??Text("dest_cell")??Text("range")??Text("start_cell")??Text("cell")??Text("print_area");
        if (tool.Name=="advanced_batch" && sheet!=null && (args.TryGetProperty("steps",out _) || args.TryGetProperty("restricted_ps",out _)))
        {
            var advancedItems=AdvancedSpec.Parse(args);
            action=args.TryGetProperty("restricted_ps",out _)? "restricted_ps" : "steps";
            if (advancedItems.Count==1) range=advancedItems[0].Range;
        }
        if (tool.Name is "batch_write" or "batch_format" && args.TryGetProperty(tool.Name=="batch_write" ? "blocks" : "formats",out _))
            range=BatchRules.Area(args, tool.Name=="batch_write");
        if (tool.Name=="excel_object" && args.TryGetProperty("path",out var steps))
        {
            foreach(var step in steps.EnumerateArray())
            {
                if(step.GetArrayLength()!=2 || step[1].ValueKind!=JsonValueKind.String)continue;
                if(step[0].GetString()=="Range")range=step[1].GetString();
                if(step[0].GetString() is "Worksheets" or "Charts")sheet=step[1].GetString();
            }
        }
        if (sheet is not {Length:>=1 and <=31} || sheet[0]=='=' || sheet.Any(char.IsControl)
            || sheet.IndexOfAny(['\\','/',':','[',']','*','?'])>=0) sheet=null;
        try
        {
            if(range!=null)
            {
                var (first,last)=Cell.Rectangle(range);
                if (tool.Name=="write_range")
                {
                    var values=args.GetProperty("values");
                    last=new Cell(first.Row+values.GetArrayLength()-1,first.Col+values[0].GetArrayLength()-1);
                }
                else if (tool.Name=="edit_range" && Text("dest_cell")!=null && Text("range") is { } original)
                {
                    var (from,to)=Cell.Rectangle(original);
                    last=new Cell(first.Row+to.Row-from.Row,first.Col+to.Col-from.Col);
                }
                last.Check();
                range=first==last ? first.ToString() : $"{first}:{last}";
            }
        }
        catch(Exception e) when(e is ArgumentException or FormatException or OverflowException) {range=null;}
        if (tool.Name=="set_dashboard_filters" && sheet!=null)
            range=string.Join(",",DashboardPlan.ControlSpec.Where(c=>args.TryGetProperty(c.Cell,out _)).Select(c=>c.Cell));
        return new(mutating,risk,action,sheet,range);
    }
}
