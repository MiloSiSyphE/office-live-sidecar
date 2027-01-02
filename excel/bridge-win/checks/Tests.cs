using System.Reflection.Metadata;
using ExcelLive;
using System.Text.Json;
using System.Runtime.InteropServices;

internal static class AlgoTests
{
    static int tests;
    static void Check(bool condition, string name)
    {
        tests++;
        if(!condition) throw new Exception(name);
    }
    static void Throws(Action action, string name)
    {
        try { action(); } catch(ArgumentException) { tests++; return; }
        throw new Exception(name);
    }
    static string[] TypeReferences(string assembly)
    {
        using var stream = File.OpenRead(assembly);
        using var pe = new System.Reflection.PortableExecutable.PEReader(stream);
        var metadata = pe.GetMetadataReader();
        return metadata.TypeReferences.Select(handle => {
            var type = metadata.GetTypeReference(handle);
            return metadata.GetString(type.Namespace) + "." + metadata.GetString(type.Name);
        }).ToArray();
    }

    static void CheckSelectionTiming()
    {
        var timing = new SelectionWatchTiming();
        Check(timing.Due(1000, false) && !timing.Observe("chart A", 1000), "first chart sample needs confirmation");
        Check(!timing.Due(1224, false) && timing.Due(1225, false), "new chart uses the fast interval");
        Check(!timing.Observe("chart B", 1225), "changing chart restarts confirmation");
        Check(timing.Observe("chart B", 1450), "two matching chart probes confirm focus");
        Check(timing.Observe("chart B", 2000), "stable chart remains confirmed");
        Check(!timing.Due(2699, false) && timing.Due(2700, false), "stable background uses 700 ms");
        Check(!timing.Due(2224, true) && timing.Due(2225, true), "foreground uses 225 ms");
        timing.Pause(2300);
        Check(!timing.Due(2524, true) && timing.Due(2525, true), "unsafe window defers the next probe");
        Check(!timing.Observe("chart B", 2525) && timing.Observe("chart B", 2750), "resume requires fresh confirmation");
        Check(!timing.Observe(null, 2975) && !timing.Observe(null, 3200), "transient chart focus is never stable");
        var bridge = typeof(Program).Assembly;
        Check(!TypeReferences(bridge.Location).Any(name => name.Contains("IConnectionPoint", StringComparison.Ordinal) ||
            name.EndsWith(".ComEventsHelper", StringComparison.Ordinal)), "bridge contains no COM event subscriptions");
    }

    public static void Main()
    {
        VisualChecks.Run();
        TurnChecks.Run();
        AnchorChecks.Run();
        RegistrationChecks.Run();
        StyleChecks.Run();
        SampleChecks.Run();
        BatchChecks.Run();
        VisibilityChecks.Run();
        ReferenceChecks.Run();
        ScopeChecks.Run();
        AdvancedChecks.Run();
        DashboardChecks.Run();
        DeliveryChecks.Run();
        HostChecks.Run();
        CheckSelectionTiming();
        Check(Tool.All.Length==49 && Tool.All.DistinctBy(t=>t.Name).Count()==49,"all tools");
        Tool Spec(string name)=>Tool.All.Single(t=>t.Name==name);
        JsonElement Json(string json)=>JsonSerializer.Deserialize<JsonElement>(json);
        Spec("excel_object").Validate(Json("""{"action":"get","sheet":"经营总览","member":"ChartType","path":[["ChartObjects","Chart 1"],["Chart"]]}"""));
        Throws(()=>Spec("excel_object").Validate(Json("""{"action":"get","path":[[1]]}""")),"invalid path");
        Throws(()=>Spec("modify_chart").Validate(Json("""{"sheet":"X","chart_name":"Y","series_index":-1}""")),"bad series index");
        Throws(()=>Spec("modify_pivot").Validate(Json("""{"sheet":"X","action":"refresh"}""")),"missing pivot name");
        Throws(()=>Spec("edit_range").Validate(Json("""{"sheet":"X","range":"A1","action":"delete_up","confirm":"yes"}""")),"confirmation must be boolean");
        foreach(var name in new[]{"A1", "Z10000", "AA1", "AZ2", "ZZ7", "AAA999999", "XFD1048576"})
            Check(Cell.Parse(name).ToString() == name, name);
        Check(Cell.Parse("$c$5") == new Cell(5,3),"dollar");
        foreach(var bad in new[]{"", "XFE1","A1048577","A0","XFD1048576:A2","B2:D30:Z4","A1!B3","A1    ","A1\n"})
            Throws(()=> Cell.Rectangle(bad), bad);
        Check(Cells.OleColor("#1122FF") == 0xFF2211, "color");
        Throws(()=> Cells.OleColor("#12FF8"),"color invalid");
        var a=Array.CreateInstance(typeof(object),[2,3],[1,1]);
        a.SetValue(42.0,1,1);a.SetValue(-2146826265,2,3);
        var result=Cells.Matrix(a,2,3);
        Check((double)result[0][0]! == 42.0,"first in 1-based matrix");
        Check((string)result[1][2]! == "#REF!", "last in 1-based matrix");
        Check(Cells.Error(new ErrorWrapper(2023))=="#REF!","error wrapper");
        Check(Cells.Error(-2146826281)=="#DIV/0!","error integer");
        Check(Cells.Error(-2146826273)=="#VALUE!","error integer");
        Check(Cells.Error(-2146826259)=="#NAME?","error integer");
        Check(Cells.Error(-2146826246)=="#N/A","error integer");
        Check(Cells.Error(2023.0)==null, "numeric year");
        Check(Cells.Matrix(null,1,1)[0][0] == null,"null single");
        var matrix=JsonDocument.Parse("[[123,\"=D1\",null],[false,true,\"中文\"]]").RootElement;
        Check((string)Cells.Input(matrix,false)[0,1]! == "'=D1", "literal");
        Check((string)Cells.Input(matrix,true)[0,1]! == "=D1", "formula");
        Check(ChartRules.TypeId("column")==51 && ChartRules.TypeId("line")==4 &&
              ChartRules.TypeId("bar")==57 && ChartRules.TypeId("pie")==5,"chart types");
        Throws(()=> ChartRules.TypeId("scatter"),"unsupported type");
        Throws(()=> ChartRules.Source(null,null,"line"),"absent source");
        Throws(()=> ChartRules.Source("A1:B3","testPivot","bar"),"ambiguous source");
        Throws(()=> ChartRules.Source("A1:C3",null,"pie"),"multi series pie");
        Throws(()=> ChartRules.Source("A1:A4",null,"bar"),"no data series");
        Throws(()=> ChartRules.Source("A1:B1",null,"line"),"header only");
        Throws(()=> ChartRules.Source("A1:B32002",null,"column"),"too many points");
        ChartRules.Source("B2:D14",null,"line");
        ChartRules.Source(null,"Net","column");
#pragma warning disable CA1416
        // The host is intentionally a different process. Excel attachment must
        // stop at its own frame, regardless of who owns the top-level window.
        static (uint, string, nint) Node(nint h) => h switch
        {
            1 => (21, "Tauri", 0),
            2 => (43, "XLMAIN", 1),
            3 => (43, "XLDESK", 2),
            4 => (43, "EXCEL7", 3),
            5 => (55, "EXCEL7", 3),
            6 => (43, "XLMAIN", 0),
            7 => (43, "EXCEL7", 6),
            _ => (0, "", 0)
        };
        Check(ExcelWindow.OwnsPane(2,43,4,Node), "hosted Excel pane");
        Check(ExcelWindow.OwnsPane(6,43,7,Node), "independent Excel pane");
        Check(!ExcelWindow.OwnsPane(1,43,4,Node), "host is not Excel");
        Check(!ExcelWindow.OwnsPane(2,43,5,Node), "foreign pane excluded");
        Check(!ExcelWindow.OwnsPane(2,43,7,Node), "other frame excluded");
        Check(!ExcelWindow.OwnsPane(2,43,3,Node), "only EXCEL7 exposes native OM");
        Check(!ExcelWindow.OwnsPane(2,55,4,Node), "stale process excluded");
        string[] names=ExcelComClient.Dependencies("=SUM('Q3 销售'!B2, Sheet2!A1, 'Who''s here'!C12,明细!A1, \"hidden!A2\", #REF!)").ToArray();
        Console.WriteLine(string.Join('|', names));
        Check(names.SequenceEqual(["Q3 销售","Sheet2","Who's here","明细"]), "references");
#pragma warning restore CA1416
        Console.WriteLine($"{tests} checks passed.");
    }
}
