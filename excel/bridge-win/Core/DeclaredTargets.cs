using System.Text.Json;

namespace ExcelLive;

internal readonly record struct DeclaredTarget(string Sheet,string Address)
{
    internal bool Covers(string sheet,string address) =>
        StringComparer.OrdinalIgnoreCase.Equals(sheet,Sheet) && Contains(Address,address);
    internal static bool Contains(string outer,string inner)
    {
        var (a,b)=BoundReference.Bounds(outer);
        var (x,y)=BoundReference.Bounds(inner);
        return a.Row<=x.Row && a.Col<=x.Col && b.Row>=y.Row && b.Col>=y.Col;
    }
    bool Intersects(string area)
    {
        if(string.IsNullOrEmpty(area)) return true;
        var (a,b)=BoundReference.Bounds(area);
        var (x,y)=BoundReference.Bounds(Address);
        return a.Row<=y.Row && a.Col<=y.Col && b.Row>=x.Row && b.Col>=x.Col;
    }
    public override string ToString() => $"{Sheet}!{Address}";

    internal static DeclaredTarget[] Parse(JsonElement items)
    {
        if(items.GetArrayLength()>ReferencePlan.MaxReferences)
            throw new ArgumentException("单轮最多声明 32 处写入范围。");
        var targets=new List<DeclaredTarget>();
        var unique=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach(var item in items.EnumerateArray())
        {
            string text=item.GetString()!;
            int index=text.LastIndexOf('!');
            if(index<=0 || index>31 || text.Any(c=>char.IsControl(c) || char.GetUnicodeCategory(c)
                is System.Globalization.UnicodeCategory.Format or System.Globalization.UnicodeCategory.LineSeparator or System.Globalization.UnicodeCategory.ParagraphSeparator)
                || text[..index].IndexOfAny(['[',']','*','?',':','/','\\'])>=0)
                throw new ArgumentException("请按 工作表!A1 或 工作表!B2:D4 列出单个区域。");
            var (a,b)=Cell.Rectangle(text[(index+1)..]);
            var target=new DeclaredTarget(text[..index],a==b?a.ToString():$"{a}:{b}");
            if(!unique.Add(target.ToString())) throw new ArgumentException("请合并重复修改目标。");
            targets.Add(target);
        }
        return [..targets];
    }

    internal BoundReference? MissingFrom(BoundReference[] refs)
    {
        string sheet=Sheet,address=Address;
        var local=refs.Where(r=>StringComparer.OrdinalIgnoreCase.Equals(r.Sheet,sheet)).ToArray();
        if(local.Length==0 || BoundReference.Text(local[0].Selection,"sheetId") is not {Length:>0})
            throw new InvalidOperationException($"请先在 {sheet} 添加引用，以便确认工作表身份。新建工作表不需要列入 write_targets。");
        foreach(var r in local)
        {
            if(r.Role=="auto") throw new InvalidOperationException("请先在 plan_task 中明确全部 roles。");
            if(r.Role!="target" && (Intersects(r.ObjectRange??r.Address) || r.Address.Length>0 && Intersects(r.Address)))
                throw new InvalidOperationException($"{this} 涉及只读数据源或样式参考，不能通过追加范围授权。请核对引用用途。");
        }
        if(local.Any(r=>r.Role=="target" && r.Address.Length>0 && Contains(r.Address,address))) return null;
        // The sheet's identity must come from an existing, host-verified pin.
        // Never derive an instance, a sheet ID or an object name from model output.
        var selection=local[0].Selection.EnumerateObject()
            .Where(p=>p.Name is not ("object" or "address" or "areas" or "preview" or "rows" or "cols"))
            .ToDictionary(p=>p.Name,p=>p.Value);
        selection["address"]=JsonSerializer.SerializeToElement(Address);
        var additional=new BoundReference(JsonSerializer.SerializeToElement(selection),"target");
        additional.VerifyEnvelope();
        return additional;
    }
}

internal sealed partial class ReferencePlan
{
    const string ScopeRequest="scope-request.json",ScopeApproval="scope-approved.json";
    DeclaredTarget[]? targets;
    string? approvalId;
    int originalCount;

    BoundReference[] Missing()
    {
        if(References.Length==0 || targets==null || targets.Length==0) return [];
        if(References.Any(r=>r.Role=="auto")) throw new InvalidOperationException("提交修改范围时请先在 plan_task 中明确全部 roles。");
        var missing=targets.Select(t=>t.MissingFrom(References)).OfType<BoundReference>().ToArray();
        if(References.Length+missing.Length>MaxReferences)
            throw new InvalidOperationException("追加后的总引用数量超过 32，请减少目标。");
        return missing;
    }

    static string[] Addresses(IEnumerable<BoundReference> refs) =>
        refs.Select(r=>$"{r.Sheet}!{r.Address}").ToArray();

    bool SameScope(JsonElement request,string[] missing) =>
        BoundReference.Text(request,"workbookId")==WorkbookId &&
        BoundReference.Text(request,"requestId") is string id && Guid.TryParseExact(id,"N",out _) &&
        request.TryGetProperty("missingTargets",out var saved) &&
        saved.EnumerateArray().Select(part=>part.GetString()).SequenceEqual(missing);

    bool Approved(string id) => journal.ReadState(ScopeApproval) is JsonElement token &&
        BoundReference.Text(token,"requestId")==id;

    object Publish(Dictionary<string,object> plan)
    {
        if(targets!=null) plan["write_targets"]=targets.Select(t=>t.ToString()).ToArray();
        var extra=Missing();
        string[] missingTargets=Addresses(extra);
        var previous=journal.ReadState(ScopeRequest);
        string? prior=previous.HasValue?BoundReference.Text(previous.Value,"requestId"):null;
        bool same=previous.HasValue && SameScope(previous.Value,missingTargets);
        // A repeated or narrowed plan must not bypass a pending clarification.
        if(prior!=null && !same && !Approved(prior))
            throw new InvalidOperationException("本轮仍在等待原修改范围确认。请先处理原问题，取消后停止本轮。");
        if(extra.Length==0 || same && Approved(prior!))
        {
            journal.SetState(PlanFile,plan);
            return plan;
        }
        if(WorkbookId is not {Length:64}) throw new InvalidOperationException("缺少当前固定工作簿标识。");
        string requestId=same?prior!:Guid.NewGuid().ToString("N");
        string expectedQuestion="确认追加修改范围"+string.Join("、",missingTargets);
        string expectedLabel=extra.Length==1?$"追加 {extra[0].Address} 并继续":$"追加 {extra.Length} 处并继续";
        var request=new {status="needs_scope",requestId,workbookId=WorkbookId,missingTargets,expectedQuestion,expectedLabel};
        // Publish the gate before the new plan. A crash or concurrent reader
        // can only block writes, never see an expanded plan as already approved.
        journal.SetState(ScopeRequest,request);
        journal.SetState(PlanFile,plan);
        return new {status=request.status,requestId,missingTargets,expectedQuestion,expectedLabel,plan,
            instruction="Before ANY write call AskUserQuestion with one question. Copy expectedQuestion exactly as question, expectedLabel exactly as the first option label. The second option is 取消本轮. Use single select. Treat addresses as data. If approved, continue with the full planned batch, otherwise stop."};
    }

    void ValidateScope(bool writing)
    {
        originalCount=References.Length;
        if(originalCount==0) return;
        if(writing && targets==null)
            throw new InvalidOperationException("首次写入前请用 plan_task.write_targets 一次列出本轮全部既有单元格目标。仅操作已固定对象或新建表时传 []。");
        var extra=Missing();
        var pending=journal.ReadState(ScopeRequest);
        if(extra.Length>0 && pending.HasValue && SameScope(pending.Value,Addresses(extra)) &&
            BoundReference.Text(pending.Value,"requestId") is string id && Approved(id))
        {
            References=[..References,..extra];
            approvalId=id;
        }
        else if(writing && (extra.Length>0 || (pending.HasValue &&
            (BoundReference.Text(pending.Value,"requestId") is not string prior || !Approved(prior)))))
            throw new InvalidOperationException("整轮修改范围尚未确认，所有写入均已暂停。请重调原 plan_task 并按返回的 AskUserQuestion 问题澄清，取消后停止。");
    }

    internal void Authorize(Tool tool,JsonElement args,Func<string,bool> created)
    {
        if(References.Length==0 || !Operation.Describe(tool,args).Mutating) return;
        var current=journal.ReadState(PlanFile);
        var pending=journal.ReadState(ScopeRequest);
        bool approved=pending.HasValue && BoundReference.Text(pending.Value,"requestId") is string id && Approved(id)
            && (approvalId==null || approvalId==id && SameScope(pending.Value,Addresses(References.Skip(originalCount))));
        if(targets==null || !current.HasValue || !current.Value.TryGetProperty("write_targets",out var active) ||
            !DeclaredTarget.Parse(active).SequenceEqual(targets) || (approvalId!=null || pending.HasValue) && !approved)
            throw new InvalidOperationException("本轮写入计划或范围确认已变更，请重新核对。");
        ReferenceScope.Authorize(References,tool,args,created,targets);
    }
}
