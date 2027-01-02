namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    bool Flag(string key,bool fallback=false) => args.TryGetProperty(key,out var val)?val.GetBoolean():fallback;
    int Number(string key,int fallback=0) => args.TryGetProperty(key,out var val)?val.GetInt32():fallback;
    string Need(string key) => Opt(key) ?? throw new ArgumentException("Missing "+key);
    void Confirm()
    {
        if (!Flag("confirm")) throw new ArgumentException("This operation can discard data or existing settings. Verify a backup and get confirmation; then set confirm=true.");
    }
    Com RectangleArg(Com sheet,string key="range")
    {
        var reference=Need(key);
        Cell.Rectangle(reference);
        return sheet.Range(reference);
    }
    static int FieldNumber(int n,int width) => n>=1 && n<=width ? n : throw new ArgumentException("Column index outside the supplied range.");
    object?[] Scalars(string key) => args.TryGetProperty(key,out var array) ? array.EnumerateArray().Select(Cells.Scalar).ToArray() : [];

    object SheetDispatch(string tool)
    {
        if(tool=="workbook_catalog")return Catalog();
        if(tool=="save_workbook_copy" || tool=="export_sheet_pdf")return FileOutput(tool);
        if(tool=="excel_object")return NativeObject();
        if(tool=="manage_name")return DefinedName();
        if(tool=="recalculate" && Opt("sheet")==null)
        {
            if(Opt("range")!=null)throw new ArgumentException("Provide sheet for a range.");
            var tabs=book.Object("Worksheets");
            int count=tabs.Int("Count");
            for(int i=1;i<=count;i++) {using var lease=scope.Batch();tabs.Item(i).Call("Calculate");}
            return new {workbook=Workbook,calculated=true};
        }
        var sheet=Sheet(Arg("sheet"));
        if(tool=="find_cells") return FindCells(sheet);
        if(tool=="modify_table")return ModifyTable(sheet);
        if(tool=="worksheet_view")return View(sheet);
        if(tool=="sheet_layout")return Layout(sheet);
        var range=Opt("range")==null ? null : RectangleArg(sheet);
        if(tool=="recalculate")
        {
            (range??sheet).Call("Calculate");
            return new {workbook=Workbook,sheet=Arg("sheet"),range=Opt("range"),calculated=true};
        }
        if(range==null)throw new ArgumentException("Missing range");
        var a=range.Address();
        switch(tool)
        {
            case "inspect_range":return InspectRange(range);
            case "edit_range":return EditRange(sheet,range,a);
            case "sort_range":
                int column=FieldNumber(Number("field"),range.Object("Columns").Int("Count"));
                var key=range.Object("Columns").Item(column);
                range.Call("Sort",key.Raw,Flag("descending")?2:1,Type.Missing,Type.Missing,Type.Missing,Type.Missing,Type.Missing,Flag("header",true)?1:2);
                break;
            case "filter_range":
                if(Arg("action")=="clear")
                {
                    var lo=Probe(()=>range.Object("Cells").Object("Item",1,1).Maybe("ListObject"));
                    if (lo!=null) {
                        var f=lo.Object("AutoFilter");
                        if(f.Get("FilterMode") is true) f.Call("ShowAllData");
                    } else if(sheet.Get("FilterMode") is true) {
                        var f=sheet.Object("AutoFilter");
                        if(f.Object("Range").Address()!=a)throw new ArgumentException("Address the complete filtered range to clear its filters.");
                        f.Call("ShowAllData");
                    }
                }
                else
                {
                    int field=FieldNumber(Number("field"),range.Object("Columns").Int("Count"));
                    var values=Scalars("criteria");
                    if(values.Length==0)throw new ArgumentException("Provide at least one criterion.");
                    if(values.Length==1)range.Call("AutoFilter",field,values[0]);
                    else range.Call("AutoFilter",field,values,7);
                }
                break;
            case "edit_validation": Validation(range);break;
            case "conditional_format":Conditional(range);break;
            default:throw new ArgumentException("Unknown worksheet action");
        }
        return new {workbook=Workbook,sheet=Arg("sheet"),range=a,tool,applied=true};
    }
}
