using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ExcelLive;

internal sealed partial class TurnJournal
{
    internal string Folder => folder;
    // State is local to a numeric, host-created turn directory. Validate both
    // parent and destination with the same checks as the recovery journal.
    internal JsonElement? ReadState(string file)
    {
        if (CurrentFolder()!=folder || Path.GetFileName(file)!=file) throw UnsafePath();
        string path = Path.Combine(folder,file);
        if (!Regular(path)) return null;
        using var input = new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete);
        if (input.Length is <1 or >4*1024*1024) throw UnsafePath();
        using var doc = JsonDocument.Parse(input);
        return doc.RootElement.Clone();
    }

    internal void SetState(string file, object data)
    {
        if (CurrentFolder()!=folder || Path.GetFileName(file)!=file) throw UnsafePath();
        string path = Path.Combine(folder,file);
        string next = Path.Combine(folder,Guid.NewGuid().ToString("N")+".tmp");
        using(var stream=new FileStream(next, FileMode.CreateNew, FileAccess.Write,FileShare.None))
            JsonSerializer.Serialize(stream,data,Program.Json);
        try {
            bool exists=Regular(path);
            if (CurrentFolder()!=folder) throw UnsafePath();
            File.Move(next,path,exists);
        }
        finally { if (Regular(next)) File.Delete(next); }
    }
}

internal sealed record BoundReference(JsonElement Selection,string Role)
{
    internal static string? Text(JsonElement e,string key) =>
        e.ValueKind==JsonValueKind.Object && e.TryGetProperty(key,out var value) && value.ValueKind==JsonValueKind.String ? value.GetString() : null;
    public string Sheet => Text(Selection,"sheet")??"";
    public string Address => Text(Selection,"address")??"";
    public JsonElement Object => Selection.TryGetProperty("object",out var obj)?obj:default;
    public string? Kind => Text(Object,"kind");
    public string? Name => Text(Object,"name");
    public string? ObjectRange => Text(Object,"range");
    internal static (Cell Start,Cell End) Bounds(string address)
    {
        // Excel formats whole-row and whole-column selections as 1:3 and A:C.
        var a = address.Replace("$","");
        if (Regex.IsMatch(a,@"^[A-Za-z]{1,3}:[A-Za-z]{1,3}\z")) {
            var pair=a.Split(':');
            return Cell.Rectangle($"{pair[0]}1:{pair[1]}1048576");
        }
        if (Regex.IsMatch(a,@"^[1-9][0-9]{0,6}:[1-9][0-9]{0,6}\z")) {
            var pair=a.Split(':');
            return Cell.Rectangle($"A{pair[0]}:XFD{pair[1]}");
        }
        return Cell.Rectangle(address);
    }

    internal void VerifyEnvelope()
    {
        if (Selection.ValueKind != JsonValueKind.Object ||
            Text(Selection,"workbookId") is not {Length:64} || Text(Selection,"workbook") is not {Length:>0} ||
            Text(Selection,"targetHwnd") is not {Length:>0} ||
            Sheet.Length is <1 or >31 || Role is not ("auto" or "source" or "style" or "target"))
            throw new ArgumentException("引用不完整，请重新绑定。");
        if (Address.Length>0) Bounds(Address);
        if (Kind!=null) {
            if (Kind is not ("pivotTable" or "table" or "chart" or "pivotChart" or "chartSheet" or "slicer" or "shape")
                || string.IsNullOrWhiteSpace(Name)) throw new ArgumentException("引用对象无效，请重新绑定。");
        }
        else if (Address.Length==0) throw new ArgumentException("缺少引用地址。");
    }

    internal void VerifyBook(WorkbookIdentity id)
    {
        if (Text(Selection,"workbookId")!=id.Stamp || Text(Selection,"bindingId")!=id.BindingId || Text(Selection,"workbook")!=id.Name ||
            Text(Selection,"targetHwnd")!=id.Window.ToString(CultureInfo.InvariantCulture))
            throw new ReferenceChanged("已切换工作簿，请切回原窗口或重新绑定该项。");
    }
}

// The model declares the task and roles. No heuristics in the bridge and no
// change to the CLI permission mode. The role list can only refine 'auto'.
internal sealed partial class ReferencePlan
{
    const string RequestFile="sidecar-request.json", PlanFile="sidecar-plan.json", NewSheetsFile="sidecar-created.json";
    internal const int MaxReferences=32;
    internal static readonly Tool Definition = new("plan_task",
        "First Excel call per Chat turn. Choose standard for simple direct work, advanced for integrated work. Give one sentence explaining the choice. For advanced state dependencies before edits. Optionally assign roles in the exact pinned-reference order. Binding and permissions remain unchanged. On expansion upgrade in place. Before any pinned edit list ALL existing cell destinations for the turn in write_targets. Resolve needs_scope with one AskUserQuestion before requesting authorization.",
        false,
        new("mode","Obey the user's explicit mode, otherwise use judgment.",Choices:["standard","advanced"]),
        new("reason","One sentence in the user's language."),
        new("dependencies","Dependencies in execution order, including source, protected references and verification.","dependencies",true),
        new("roles","One source, style or target per pinned reference in order. Required to resolve auto roles before edits. Never override a user role. AskUserQuestion for ambiguous targets.","roles",true),
        new("write_targets","All existing cell destinations across the turn, as unquoted Sheet!A1 or Sheet!B2:D4 strings, one per rectangle. Include all dashboard filter inputs together, e.g. [\"直播看板!B3\",\"直播看板!E3\"]. With pins this field is mandatory before editing. Use [] for named target objects or new sheets only. Omit for read-only.","destinations",true));

    internal static void Validate(JsonElement args)
    {
        if(args.TryGetProperty("write_targets",out var destinations)) _=DeclaredTarget.Parse(destinations);
        var reason=args.GetProperty("reason").GetString()!;
        if (reason.Length>500 || reason.Any(char.IsControl)) throw new ArgumentException("请用一句话说明执行模式。");
        if (args.TryGetProperty("roles",out var roles) &&
            (roles.GetArrayLength()>MaxReferences || roles.EnumerateArray().Any(r=>r.GetString() is not ("source" or "style" or "target"))))
            throw new ArgumentException("引用用途必须为 source、style 或 target。");
        if (args.TryGetProperty("dependencies",out var deps) &&
            (deps.GetArrayLength()>64 || deps.EnumerateArray().Any(r=>r.GetString()!.Any(char.IsControl))))
            throw new ArgumentException("请精简依赖说明。");
    }

    public string? WorkbookId {get;}
    public bool Follow {get;}
    public string RequestedMode {get;}
    public string? Mode {get;private set;}
    public BoundReference[] References {get;private set;}
    readonly TurnJournal journal;

    ReferencePlan(TurnJournal turn, JsonElement request)
    {
        journal=turn;
        RequestedMode=BoundReference.Text(request,"mode")??"";
        WorkbookId=BoundReference.Text(request,"workbookId");
        BindingKey.RequireTurn(BoundReference.Text(request,"bindingId"),
            Environment.GetEnvironmentVariable(BindingKey.Variable),WorkbookId);
        if (RequestedMode is not ("auto" or "standard" or "advanced") ||
            !request.TryGetProperty("references",out var refs) || refs.ValueKind!=JsonValueKind.Array || refs.GetArrayLength()>MaxReferences)
            throw new ArgumentException("任务模式或引用列表不完整。");
        References=refs.EnumerateArray().Select(r=>new BoundReference(
            r.GetProperty("selection"),BoundReference.Text(r,"role")??"auto")).ToArray();
        // A live cursor can reveal unrelated cell values. A pinned request
        // has its own scope, regardless of the user's default follow setting.
        Follow=References.Length==0 && request.TryGetProperty("follow",out var follow) && follow.ValueKind==JsonValueKind.True;
        foreach (var r in References)
        {
            r.VerifyEnvelope();
            if(WorkbookId!=BoundReference.Text(r.Selection,"workbookId"))
                throw new ReferenceChanged("当前引用不属于本轮固定的工作簿，请重新绑定。");
        }
    }

    static ReferencePlan? Request(TurnJournal? turn)
    {
        if (turn?.ReadState(RequestFile) is JsonElement request) return new(turn,request);
        if (Environment.GetEnvironmentVariable("EXCEL_SIDECAR_REQUIRE_PLAN")=="1")
            throw new InvalidOperationException("缺少当前会话的请求记录，请重新发送。");
        return null; // existing direct Bridge and terminal workflows
    }

    void Apply(JsonElement plan)
    {
        Definition.Validate(plan);
        string mode=plan.GetProperty("mode").GetString()!;
        if (RequestedMode!="auto" && mode!=RequestedMode)
            throw new InvalidOperationException($"请使用用户指定的 {RequestedMode} 模式。");
        if (Mode=="advanced" && mode=="standard")
            throw new InvalidOperationException("本轮已进入高级模式，请在原计划中继续。");
        if (plan.TryGetProperty("roles",out var roles)) {
            if (roles.GetArrayLength()!=References.Length) throw new ArgumentException("请按引用顺序为每项分配用途。");
            for (int i=0;i<References.Length;i++) {
                var r=References[i];
                string role=roles[i].GetString()!;
                if (r.Role!="auto" && r.Role!=role)
                    throw new InvalidOperationException($"第 {i+1} 项用途已固定。请保留原用途。");
                References[i]=r with {Role=role};
            }
        }
        if(plan.TryGetProperty("write_targets",out var destinations)) targets=DeclaredTarget.Parse(destinations);
        Mode=mode;
    }

    // Available before Excel attaches, including while the user edits a cell.
    internal static object Choose(TurnJournal? turn,JsonElement args)
    {
        Definition.Validate(args);
        var request=Request(turn);
        string mode=args.GetProperty("mode").GetString()!, reason=args.GetProperty("reason").GetString()!;
        string[] dependencies=ChartRules.Strings(args,"dependencies") ?? [];
        if (request==null) return new {mode,reason,dependencies};
        if (turn!.ReadState(PlanFile) is JsonElement existing) {
            request.Apply(existing);
            if (dependencies.Length==0) dependencies=ChartRules.Strings(existing,"dependencies")??[];
        }
        request.Apply(args);
        var plan=new Dictionary<string,object>{{"mode",mode},{"reason",reason}};
        if (dependencies.Length>0) plan["dependencies"]=dependencies;
        if (request.References.Length>0 && request.References.All(r=>r.Role!="auto"))
            plan["roles"]=request.References.Select(r=>r.Role).ToArray();
        return request.Publish(plan);
    }

    internal static ReferencePlan? Load(TurnJournal? turn,Tool tool,JsonElement args)
    {
        var task=Request(turn);
        if (task==null) return null;
        if (turn!.ReadState(PlanFile) is not JsonElement plan)
            throw new InvalidOperationException("请先按用户要求调用 plan_task 选择执行模式。");
        task.Apply(plan);
        if (tool.Name is "advanced_batch" or "build_live_dashboard" or "polish_dashboard" && task.Mode!="advanced")
            throw new InvalidOperationException("此操作需要高级模式。请先更新 plan_task 并梳理依赖，保留已完成步骤。");
        var op=Operation.Describe(tool,args);
        if (op.Mutating) {
            if (task.References.Length==0 && task.WorkbookId is not {Length:64})
                throw new InvalidOperationException("发送时未能确认工作簿身份。请退出单元格编辑，核对窗口和工作簿名后重新发送。");
            if (task.Mode=="advanced" && (!plan.TryGetProperty("dependencies",out var deps) || deps.GetArrayLength()==0))
                throw new InvalidOperationException("请先通过 plan_task 提交依赖和核验计划。");
            if (task.References.Any(r=>r.Role=="auto"))
                throw new InvalidOperationException("请先在 plan_task 中按引用顺序明确 roles。目标不清楚时用 AskUserQuestion 核对。");
        }
        task.ValidateScope(op.Mutating);
        return task;
    }

    internal JsonElement[] Styles(JsonElement args)
    {
        if (!args.TryGetProperty("style_refs",out var field)) return [];
        return field.EnumerateArray().Select(index=>{
            if (!int.TryParse(index.GetString(),NumberStyles.None,CultureInfo.InvariantCulture,out int i)
                || i<=0 || i>References.Length || References[i-1].Role!="style")
                throw new ArgumentException("style_refs 只能指定本轮已确认的样式参考序号。");
            return References[i-1].Selection;
        }).ToArray();
    }

    internal void Created(string sheet,string id)
    {
        var created=journal.ReadState(NewSheetsFile)?.Deserialize<Dictionary<string,string>>()??[];
        created[sheet]=id;
        journal.SetState(NewSheetsFile,created);
    }

    internal bool CreatedHere(string sheet,string id) =>
        !string.IsNullOrEmpty(id) && journal.ReadState(NewSheetsFile) is JsonElement created &&
        created.TryGetProperty(sheet,out var prior) && prior.GetString()==id;
}
