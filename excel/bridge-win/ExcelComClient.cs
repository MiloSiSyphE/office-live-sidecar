using System.Globalization;
using System.Runtime.Versioning;
using System.Text.Json;

namespace ExcelLive;

[SupportedOSPlatform("windows")]
internal sealed partial class ExcelComClient(ComScope scope, Com app, Com book, JsonElement args)
{
    string Arg(string name) => args.GetProperty(name).GetString()!;
    string? Opt(string name) => args.TryGetProperty(name, out var v) ? v.GetString() : null;
    Com Sheet(string name) => book.Object("Worksheets").Item(name);
    string Workbook => book.Text("Name");

    public static object Call(Tool tool, JsonElement args)
    {
        var turn = TurnJournal.Current();
        var task = ReferencePlan.Load(turn,tool,args);
        using var scope = new ComScope();
        nint root = ExcelWindow.Target(out var expectedBook);
        var app = ExcelWindow.Attach(scope, root);
        bool writing=Operation.Describe(tool,args).Mutating;
        if(writing)WriteReadiness.Wait(()=>app.Get("Ready") is true,()=>CheckWindow(app,root));
        var book = app.Book;
        var client = new ExcelComClient(scope, app, book, args){task=task};
        void CheckTask()
        {
            if (task==null) return;
            client.RecheckReferences(root,turn);
            task.Authorize(tool,args,name=>task.CreatedHere(name,SheetStamp(client.Sheet(name))));
            if (tool.Name is "polish_dashboard" or "build_live_dashboard") _=client.StyleReferences();
        }
        CheckTask();
        void ReadyForWrite()
        {
            WriteReadiness.Wait(()=>app.Get("Ready") is true,()=>{
                if (turn==null) CheckWindow(app,root);
                else {
                    var identity=client.Identity(root,expectedBook);
                    TurnJournal.RequireBinding(turn.Folder,identity);
                    if(TurnJournal.Current()?.Folder!=turn.Folder)
                        throw new InvalidOperationException("原写入轮次已经结束。");
                }
                CheckTask();
            });
        }
        object Execute() => tool.Name switch
        {
            "advanced_batch" => client.AdvancedBatch(root,expectedBook,turn),
            "set_dashboard_filters" => client.SetDashboardFilters(()=>{
                ReadyForWrite();
                CheckWindow(app,root);
                CheckTask();
                if(turn==null || TurnJournal.Current()?.Folder!=turn.Folder)
                    throw new InvalidOperationException("筛选操作必须使用原写入轮次。");
                TurnJournal.RequireBinding(turn.Folder,client.Identity(root,expectedBook));
            }),
            "build_live_dashboard" or "polish_dashboard" => client.DashboardDispatch(tool.Name),
            "get_active_context" => client.Context(root),
            "check_presentation" => client.CheckPresentation(),
            "read_range" => client.Read(),
            "write_range" => client.Write(),
            "format_range" => client.Format(turn,ReadyForWrite),
            "batch_write" => client.BatchWrite(),
            "batch_format" => client.BatchFormat(turn,ReadyForWrite),
            "verify_report" => client.VerifyReport(),
            "inspect_workbook_structure" => client.Inspect(),
            "diagnose_workbook" => client.Diagnose(),
            "manage_sheet" => client.ManageSheet(),
            "create_pivot_or_table" => client.CreateTable(),
            "create_chart" => client.CreateChart(),
            "list_charts" => client.ListCharts(),
            "vba_project_status" => client.ProjectStatus(turn),
            "vba_list_modules" => client.ListModules(),
            "vba_upsert_module" => client.UpsertModule(),
            "vba_run_macro" => client.RunMacro(),
            var name when VisualTools.All.Contains(tool) => client.RunVisual(name),
            var name when DrawingTools.All.Contains(tool) => client.RunDrawing(name),
            var name when SheetTools.All.Contains(tool) => client.SheetDispatch(name),
            _ => throw new ArgumentException("Unknown tool")
        };
        if (turn == null) return Execute();
        var identity = client.Identity(root, expectedBook);
        return turn.Run(tool, args, identity, () => client.Identity(root, expectedBook),
            path => book.Call("SaveCopyAs", path), () => {
                // Rebind following SaveCopyAs: Excel events can fire during the snapshot.
                if (writing) {ReadyForWrite(); CheckTask();}
                var result=Execute();
                if (tool.Name=="build_live_dashboard") {
                    string tab=client.Arg("sheet");
                    turn.Delivered(tab,SheetStamp(client.Sheet(tab)));
                }
                if (task!=null && task.References.Length>0)
                {
                    string? created=tool.Name switch {
                        "build_live_dashboard"=>client.Arg("sheet"),
                        "manage_sheet" when client.Arg("action") is "create" or "duplicate" =>
                            JsonSerializer.SerializeToElement(result).GetProperty("sheet").GetString(),
                        _=>null
                    };
                    if (created!=null) task.Created(created,SheetStamp(client.Sheet(created)));
                    if (tool.Name=="build_live_dashboard")
                    {
                        string calc=client.Opt("calc_sheet")??"联动计算";
                        task.Created(calc,SheetStamp(client.Sheet(calc)));
                    }
                }
                return result;
            });
    }

    WorkbookIdentity Identity(nint root, string? expected)
    {
        // Never allow a standalone Excel fallback for an anchored turn or recovery.
        if (ExcelWindow.Target(out var pinned) != root || pinned != expected)
            throw new InvalidOperationException("Excel 绑定已变更，请重新选择工作簿。");
        CheckWindow(app,root);
        if (!string.IsNullOrEmpty(expected) && app.BoundIdentity.Name!=expected)
            throw new InvalidOperationException(BindingKey.Lost);
        return app.BoundIdentity;
    }

    public static object Checkpoint(string stem)
    {
        using var scope = new ComScope();
        nint root=ExcelWindow.Target(out var expected);
        var app=ExcelWindow.Attach(scope,root);
        var book=app.Book;
        var client=new ExcelComClient(scope,app,book,default);
        WorkbookIdentity Identify() => client.Identity(root,expected);
        var identity=Identify();
        string? turn=Environment.GetEnvironmentVariable("EXCEL_SIDECAR_CHECKPOINT_TURN");
        if (turn!=null) TurnJournal.RequireBinding(turn,identity);
        var path=TurnJournal.Save(stem,identity,Identify,path=>book.Call("SaveCopyAs",path));
        return new {path};
    }

    static void CheckWindow(Com app,nint root) => WorkbookAnchor.Verify(app,root);

    object Context(nint root)
    {
        var all = book.Object("Sheets");
        int count = all.Int("Count");
        var sheets = new List<string>();
        for (int i = 1; i <= count; i++)
        {
            using var batch = scope.Batch();
            sheets.Add(all.Item(i).Text("Name"));
        }
        CheckWindow(app,root);
        string? bindingId=app.BoundIdentity.BindingId;
        string workbookId=app.BoundIdentity.Stamp,targetHwnd=root.ToString(CultureInfo.InvariantCulture);
        if (task is {Follow:false})
            return new { bindingId,workbookId,targetHwnd,workbook=Workbook, sheet=app.Frame.Object("ActiveSheet").Text("Name"), sheets,
                references=task.References.Select(r=>new {sheet=r.Sheet,address=r.Address,kind=r.Kind,name=r.Name,role=r.Role}) };
        object? selection = null;
        string? selectionError = null;
        try { selection = Selection(app, root); }
        catch (Exception e) { selectionError = e.Message; }
        CheckWindow(app,root);
        return new { bindingId,workbookId,targetHwnd,workbook = Workbook, sheet = app.Frame.Object("ActiveSheet").Text("Name"), sheets, selection, selectionError };
    }

    object Read()
    {
        var (a, b) = Cell.Rectangle(Arg("range"));
        int rows = b.Row - a.Row + 1, cols = b.Col - a.Col + 1;
        if ((long)rows * cols > 50000) throw new ArgumentException("Read up to 50,000 cells at once.");
        var range = Sheet(Arg("sheet")).Range(Arg("range"));
        return new
        {
            workbook = Workbook, sheet = Arg("sheet"), range = range.Address(),
            values = Cells.Matrix(range.Get("Value2"), rows, cols),
            formulas = Cells.Matrix(range.Get("Formula"), rows, cols),
            merged = range.Get("MergeCells")
        };
    }

    object Write()
    {
        Cell start = Cell.Parse(Arg("start_cell"));
        bool formula = args.TryGetProperty("is_formula", out var f) && f.GetBoolean();
        var matrix = Cells.Input(args.GetProperty("values"), formula);
        int rows = matrix.GetLength(0), cols = matrix.GetLength(1);
        var end = new Cell(start.Row + rows - 1, start.Col + cols - 1);
        end.Check();
        var target=Sheet(Arg("sheet"));
        // Once a template is live, registration, validation and rollback for
        // its six controls must stay together in set_dashboard_filters.
        if(task!=null && start.Row<=3 && end.Row>=3 && DashboardPlan.ControlSpec.Any(c=>
            DeclaredTarget.Contains($"{start}:{end}",c.Cell)) && IsLiveDashboard(target))
            throw new InvalidOperationException("请通过 set_dashboard_filters 一次提交本轮全部筛选项，不要拆分写入看板控件。");
        var range = target.Range($"{start}:{end}");
        range.Set(formula ? "Formula" : "Value2", rows == 1 && cols == 1 ? matrix[0, 0] : matrix);
        return new { workbook = Workbook, sheet = Arg("sheet"), range = range.Address(), rows, cols, formula };
    }

    object Format(TurnJournal? turn,Action ready)
    {
        var style = new RangeStyle(args);
        var tab=Sheet(Arg("sheet"));
        var range=tab.Range(Arg("range"));
        bool retained=TurnJournal.KeepCardFormat(turn?.IsDelivered(Arg("sheet"),()=>SheetStamp(tab))==true,Arg("range"),style);
        ValidateFit(range,style);
        ready();
        ApplyStyle(range,style);
        if(retained)return new{workbook=Workbook,sheet=Arg("sheet"),range=range.Address(),numberFormatPreserved=true,note=TurnJournal.FormatNote};
        return new { workbook = Workbook, sheet = Arg("sheet"), range = range.Address(), formatted = true };
    }

    static void ValidateFit(Com range, RangeStyle style)
    {
        if (style.Fit.Count > 0)
        {
            if (range.Get("MergeCells") is not false)
                throw new ArgumentException("AutoFit needs an unmerged range. Apply formatting separately.");
            foreach (string dimension in style.Fit)
                if (range.Object(dimension == "Columns" ? "EntireColumn" : "EntireRow").Get("Hidden") is not false)
                    throw new ArgumentException("AutoFit could reveal hidden rows or columns. Select visible spans only.");
        }
    }

    static void ApplyStyle(Com range, RangeStyle style)
    {
        foreach (var (member, value) in style.Range) range.Set(member, value);
        if (style.Background is int bg) range.Object("Interior").Set("Color", bg);
        if (style.Font.Count > 0)
        {
            var font = range.Object("Font");
            foreach (var (member, value) in style.Font) font.Set(member, value);
        }
        if (style.Borders.Count > 0)
        {
            var borders = range.Object("Borders");
            foreach (int index in style.Borders)
            {
                var edge = borders.Item(index);
                edge.Set("LineStyle", 1); // xlContinuous
                edge.Set("Weight", 2);    // xlThin
                if (style.BorderColor is int color) edge.Set("Color", color);
            }
        }
        if (style.Highlight is { } highlight)
        {
            var rule = range.Object("FormatConditions").Object("Add", 1, 5, highlight.Threshold); // xlCellValue, xlGreater
            rule.Object("Interior").Set("Color", highlight.Color);
            rule.Set("StopIfTrue", false);
        }
        foreach (string dimension in style.Fit) range.Object(dimension).Call("AutoFit");
    }
}
