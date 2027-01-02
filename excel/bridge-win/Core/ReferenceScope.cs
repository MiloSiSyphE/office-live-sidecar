using System.Text.Json;

namespace ExcelLive;

// Validate *every* write destination against the pinned roles. No resolution
// by active sheet/selection. A protected reference wins even if another
// overlapping reference grants write access.
internal static class ReferenceScope
{
    static bool Same(string? x,string? y)=>StringComparer.OrdinalIgnoreCase.Equals(x,y);
    static InvalidOperationException Blocked()=>new("此操作超出已固定的修改目标，或会影响数据源、样式参考。请明确重新绑定修改目标，不能改写当前选区。");

    internal static void Authorize(BoundReference[] refs,Tool tool,JsonElement args,Func<string,bool> created,DeclaredTarget[]? declared=null)
    {
        if (refs.Length==0) return;
        string? Arg(string key)=>BoundReference.Text(args,key);
        var op=Operation.Describe(tool,args);
        if (!op.Mutating) return;
        string sheet=Arg("sheet")??"";
        bool Fresh(string name)=>!refs.Any(r=>Same(r.Sheet,name)) && name.Length>0 && created(name);
        void Protect(string on,string address,bool rows=false,bool columns=false)
        {
            var (a,b)=BoundReference.Bounds(address);
            bool Touches(string area)
            {
                var (from,to)=BoundReference.Bounds(area);
                bool commonRows=from.Row<=b.Row && to.Row>=a.Row;
                bool commonCols=from.Col<=b.Col && to.Col>=a.Col;
                return (commonRows && commonCols) || (rows && commonRows) || (columns && commonCols);
            }
            foreach(var r in refs.Where(r=>Same(r.Sheet,on) && r.Role!="target"))
            {
                var area=r.ObjectRange??r.Address;
                if (area.Length==0 || Touches(area) || (r.Address.Length>0 && area!=r.Address && Touches(r.Address)))
                    throw Blocked();
            }
        }
        void Named(string on,string? name,params string[] kinds)
        {
            if (Fresh(on)) return;
            var matches=refs.Where(r=>Same(r.Sheet,on) && Same(r.Name,name)).ToArray();
            if (matches.Length==0 || !matches.All(r=>r.Role=="target" && kinds.Contains(r.Kind))) throw Blocked();
            // These objects can grow or shift unrelated rows. Protect the old
            // footprint as well as the new one, including native member writes.
            if (matches[0].Kind=="pivotTable") SheetOnly(on);
            if (matches[0].Kind=="table")
            {
                Protect(on,matches[0].ObjectRange??throw Blocked());
                if (tool.Name=="modify_table" && Arg("action")=="resize") Protect(on,Arg("range")??throw Blocked());
                if (Arg("action") is "show_totals" or "hide_totals" or "total_function" or "add_column" or "clear_filters" ||
                    Arg("member")=="TotalsCalculation") SheetOnly(on);
            }
            if (Arg("dest_range") is string destination) Protect(on,destination);
        }
        void Rectangle(string on,string? address,bool rows=false,bool columns=false)
        {
            if (Fresh(on)) return;
            if (address==null) throw Blocked();
            if(declared!=null && !declared.Any(t=>t.Covers(on,address)))
                throw new InvalidOperationException($"请先把 {on}!{address} 与其他修改范围一并列入 plan_task.write_targets。");
            Protect(on,address,rows,columns);
            var (a,b)=Cell.Rectangle(address);
            foreach (var r in refs.Where(r=>Same(r.Sheet,on) && r.Role=="target" && r.Address.Length>0))
            {
                var (from,to)=BoundReference.Bounds(r.Address);
                if (from.Row<=a.Row && from.Col<=a.Col && to.Row>=b.Row && to.Col>=b.Col) return;
            }
            throw Blocked();
        }
        void SheetOnly(string on)
        {
            if (Fresh(on)) return;
            var tab=refs.Where(r=>Same(r.Sheet,on)).ToArray();
            if (tab.Length==0 || tab.Any(r=>r.Role!="target")) throw Blocked();
        }
        void Native()
        {
            if (!args.TryGetProperty("path",out var path) || path.GetArrayLength()==0) throw Blocked();
            var edges=path.EnumerateArray().ToArray();
            if (edges.Any(e=>e[0].GetString()=="PivotLayout")) throw Blocked();
            int at=0;
            string on=sheet;
            if (sheet=="" && edges[0][0].GetString()=="Worksheets") {on=edges[0][1].GetString()!;at++;}
            if (at>=edges.Length) throw Blocked();
            var edge=edges[at];
            string? name=edge.GetArrayLength()==2 && edge[1].ValueKind==JsonValueKind.String?edge[1].GetString():null;
            switch(edge[0].GetString()) {
                case "Range": Rectangle(on,name,Arg("member")=="RowHeight",Arg("member")=="ColumnWidth");break;
                case "ChartObjects": Named(on,name,"chart","pivotChart");break;
                case "Shapes": Named(on,name,"shape");break;
                case "PivotTables": Named(on,name,"pivotTable");break;
                case "ListObjects": Named(on,name,"table");break;
                case "Charts": Named(name??"",name,"chartSheet");break;
                case "PageSetup": SheetOnly(on);break;
                default: throw Blocked();
            }
        }
        switch(tool.Name)
        {
            case "manage_sheet" when Arg("action") is "create" or "duplicate":
            case "build_live_dashboard": // these tools reject existing names
            case "worksheet_view" when Arg("action") is "activate" or "goto":
                return;
            case "set_dashboard_filters":
                if(declared!=null && DashboardPlan.ControlSpec.Any(c=>declared.Any(t=>Same(t.Sheet,sheet) && t.Address==c.Cell)
                    && !args.TryGetProperty(c.Cell,out _)))
                    throw new InvalidOperationException("请一次提交计划内的全部看板筛选项，未写入任何输入格。");
                foreach (var change in FilterSpec.Parse(args)) Rectangle(sheet,change.Control.Cell);
                return;
            case "batch_write":
            case "batch_format":
                bool write=tool.Name=="batch_write";
                foreach(var item in args.GetProperty(write?"blocks":"formats").EnumerateArray())
                {
                    var (a,b)=BatchRules.Bounds(item,write);
                    var fit=BoundReference.Text(item,"autofit");
                    Rectangle(sheet,$"{a}:{b}",fit is "rows" or "both",fit is "columns" or "both");
                }
                return;
            case "advanced_batch":
                foreach(var step in AdvancedSpec.Parse(args))
                {
                    if (step.Action=="series_axis") Named(step.Sheet,step.Chart,"chart","pivotChart");
                    else {
                        Rectangle(step.Sheet,step.Range,step.Action=="row_height",step.Action=="column_width");
                        if (step.Action=="one_page") SheetOnly(step.Sheet);
                    }
                }
                return;
            case "modify_chart":Named(sheet,Arg("chart_name"),"chart","pivotChart");return;
            case "modify_shape" when Arg("action")!="add_textbox":Named(sheet,Arg("shape_name"),"shape");return;
            case "modify_pivot":
                if (Arg("action")=="refresh" && refs.Any(r=>r.Role!="target" && r.Kind=="pivotTable")) throw Blocked();
                Named(sheet,Arg("pivot_name"),"pivotTable");return;
            case "modify_table": Named(sheet,Arg("table_name"),"table");return;
            case "filter_slicer":
                if (refs.Any(r=>r.Role!="target")) throw Blocked(); // shared cache
                Named(sheet,Arg("slicer_name"),"slicer");return;
            case "excel_object": Native();return;
            case "polish_dashboard":
                SheetOnly(sheet);Rectangle(sheet,Arg("range"));return;
            case "sheet_layout": SheetOnly(sheet);return;
            case "create_pivot_or_table":
                if (Fresh(Arg("dest_sheet")!)) return;
                if (Arg("kind")=="pivot") throw Blocked(); // dynamic output dimensions
                var (first,last)=Cell.Rectangle(Arg("source_range")!);
                var start=Cell.Parse(Arg("dest_cell")!);
                var finish=new Cell(start.Row+last.Row-first.Row,start.Col+last.Col-first.Col);
                finish.Check();
                Rectangle(Arg("dest_sheet")!,$"{start}:{finish}");return;
            case "edit_range" when Arg("action") is "delete_up" or "delete_left" or "insert_down" or "insert_right":
                throw Blocked();
            case "edit_range" when Arg("action") is "copy" or "copy_values":
                var dest=Cell.Parse(Arg("dest_cell")??throw Blocked());
                var (source,end)=Cell.Rectangle(Arg("range")!);
                var far=new Cell(dest.Row+end.Row-source.Row,dest.Col+end.Col-source.Col);
                far.Check();
                Rectangle(Arg("dest_sheet")??sheet,$"{dest}:{far}");return;
            case "edit_range":
            case "sort_range":
            case "filter_range":
            case "format_range":
            case "conditional_format":
            case "edit_validation":
                string action=Arg("action")??"";
                Rectangle(sheet,Arg("range"),Arg("autofit") is "rows" or "both" || action.EndsWith("_rows") || tool.Name=="filter_range",
                    Arg("autofit") is "columns" or "both" || action.EndsWith("_columns"));return;
            case "modify_shape": Rectangle(sheet,Arg("dest_range"));return;
            case "create_chart":
            case "create_slicer": Rectangle(Arg("dest_sheet")!,Arg("dest_range"));return;
            case "write_range":Rectangle(sheet,op.Range);return;
            default: throw Blocked();
        }
    }
}
