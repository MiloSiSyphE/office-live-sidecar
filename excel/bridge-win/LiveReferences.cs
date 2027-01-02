using System.Runtime.InteropServices;
using System.Text.Json;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    ReferencePlan? task;
    JsonElement[] StyleReferences()
    {
        if (task!=null) return task.Styles(args);
        if (args.TryGetProperty("style_refs",out _)) throw new ArgumentException("样式参考必须由当前对话固定。");
        return [];
    }

    internal static object CheckReferences(nint hwnd,string? line,bool navigate)
    {
        if (line is not {Length:>0 and <=4*1024*1024}) throw new ArgumentException("无效的引用检查请求。");
        using var doc=JsonDocument.Parse(line);
        var input=doc.RootElement.GetProperty("selections");
        if (input.ValueKind!=JsonValueKind.Array || input.GetArrayLength() is <1 or >ReferencePlan.MaxReferences ||
            (navigate && input.GetArrayLength()!=1)) throw new ArgumentException("请提交正确数量的引用。");
        var results=new ReferenceState[input.GetArrayLength()];
        try
        {
            using var owner=new ComScope();
            var app=ExcelWindow.Attach(owner,hwnd);
            if (app.Get("Ready") is false) {Array.Fill(results,ReferenceState.Busy);return new {results};}
            CheckWindow(app,hwnd);
            var active=app.Book;
            var client=new ExcelComClient(owner,app,active,default);
            var identity=app.BoundIdentity;
            for(int i=0;i<results.Length;i++)
            {
                using var batch=owner.Batch();
                try
                {
                    var binding=new BoundReference(input[i],"auto");
                    binding.VerifyEnvelope();
                    var refreshed=client.VerifyLive(binding,identity,navigate,!navigate);
                    results[i]=ReferenceState.Valid with {Selection=refreshed};
                }
                catch(Exception e) { results[i]=ReferenceState.Error(e); }
            }
            CheckWindow(app,hwnd);
        }
        catch(Exception e) { Array.Fill(results,ReferenceState.Error(e)); }
        return new {results};
    }

    void RecheckReferences(nint root,TurnJournal? turn)
    {
        if (task==null) return;
        if (turn==null) throw new ReferenceChanged("当前任务已失效，请重新发送。");
        CheckWindow(app,root);
        var identity=app.BoundIdentity;
        if (!string.IsNullOrEmpty(task.WorkbookId) && task.WorkbookId!=identity.Stamp)
            throw new ReferenceChanged("工作簿绑定已变化，请重新引用。");
        for (int i=0;i<task.References.Length;i++)
        {
            using var batch=scope.Batch();
            try { VerifyLive(task.References[i],identity,false); }
            catch(Exception e) {
                var state=ReferenceState.Error(e);
                throw new InvalidOperationException($"第 {i+1} 项引用：{state.Reason}",e);
            }
        }
        CheckWindow(app,root);
    }

    object? VerifyLive(BoundReference r, WorkbookIdentity id, bool locate, bool refresh=false)
    {
        r.VerifyBook(id);
        var tab=DrawingNamed(book.Object("Sheets"),r.Sheet);
        if (BoundReference.Text(r.Selection,"sheetId") is {Length:>0} sheetId && sheetId!=SheetStamp(tab))
            throw new ReferenceChanged("工作表身份已变更，请重新绑定该项。");
        Com? picked=null;
        string? objectId=null;
        switch (r.Kind)
        {
            case null: break;
            case "pivotTable":
            case "table":
                var item=DrawingNamed(tab.Object(r.Kind=="table"?"ListObjects":"PivotTables"),r.Name!);
                objectId=ObjectStamp(item,r.Kind);
                picked=item.Object(r.Kind=="table"?"Range":"TableRange2");
                // The role guard uses the captured footprint. A manual
                // resize could otherwise put protected cells outside it.
                if (r.ObjectRange is {Length:>0} previous &&
                    (r.Role is "source" or "style" || task?.References.Any(other=>
                        other.Sheet==r.Sheet && other.Role is "source" or "style")==true) &&
                    BoundReference.Bounds(previous)!=BoundReference.Bounds(picked.Address()))
                    throw new ReferenceChanged("同表引用的范围已变化，请确认后重新绑定。");
                break;
            case "chart":
            case "pivotChart":
                picked=NamedChart(tab,r.Name!);
                objectId=ObjectStamp(picked,"chart");
                var chart=picked.Object("Chart");
                bool pivot=Probe(()=>chart.Maybe("PivotLayout")?.Maybe("PivotTable")!=null);
                if (pivot!=(r.Kind=="pivotChart")) throw new ReferenceChanged("图表类型或透视表关联已变更。");
                if (r.Object.TryGetProperty("seriesIndex",out var series) && series.ValueKind==JsonValueKind.Number)
                {
                    var entry=chart.Object("SeriesCollection").Item(series.GetInt32());
                    if (r.Object.TryGetProperty("pointIndex",out var point) && point.ValueKind==JsonValueKind.Number)
                        _=entry.Object("Points").Item(point.GetInt32());
                }
                break;
            case "shape":
            case "slicer":
                var shapeName=r.Kind=="slicer"?BoundReference.Text(r.Object,"shapeName"):r.Name;
                picked=UniqueShape(tab.Object("Shapes"),shapeName??"");
                objectId=ObjectStamp(picked,"shape");
                if (r.Kind=="slicer")
                {
                    var cache=DrawingNamed(book.Object("SlicerCaches"),BoundReference.Text(r.Object,"cache")??"");
                    var linked=DrawingNamed(cache.Object("Slicers"),r.Name!).Object("Shape");
                    if (ObjectStamp(linked,"shape")!=objectId || linked.Object("Parent").Text("Name")!=r.Sheet)
                        throw new ReferenceChanged("切片器已变化，请重新绑定。");
                }
                break;
            case "chartSheet":
                if (tab.Text("Name")!=r.Name || !tab.Is(NativeRules.Iid("Chart"))) throw new ReferenceChanged("图表工作表已变更。");
                objectId=SheetStamp(tab);
                break;
            default: throw new ReferenceChanged("不支持此类型的引用。");
        }
        if (r.Kind!=null && objectId!=BoundReference.Text(r.Object,"id"))
            throw new ReferenceChanged("对象已被替换，请重新绑定该项。");
        if (r.Address.Length>0)
        {
            if (r.Kind is not (null or "table" or "pivotTable")) throw new ReferenceChanged("对象类型与引用地址不符。");
            var range=tab.Range(r.Address);
            if (range.Object("Areas").Int("Count")!=1 || BoundReference.Bounds(range.Address())!=BoundReference.Bounds(r.Address))
                throw new ReferenceChanged("原引用地址已变化，请重新绑定该项。");
            if (picked!=null)
            {
                var (a,b)=BoundReference.Bounds(picked.Address());
                var (origin,_)=BoundReference.Bounds(r.Address);
                if (origin.Row<a.Row || origin.Row>b.Row || origin.Col<a.Col || origin.Col>b.Col)
                    throw new ReferenceChanged("原单元格已离开该表格，请重新绑定。");
            }
            picked=range;
        }
        if(refresh)
        {
            // Work only on the verified range or object. Looking at the current
            // selection here could leak a user's unrelated, newly selected data.
            int Index(string key) => r.Object.ValueKind==JsonValueKind.Object && r.Object.TryGetProperty(key,out var part)
                && part.ValueKind==JsonValueKind.Number ? part.GetInt32():0;
            int series=Index("seriesIndex"), point=Index("pointIndex");
            object? detail=r.Kind switch {
                "table" or "pivotTable"=>RangeObject(picked!),
                "chart" or "pivotChart"=>ChartSelection(picked!.Object("Chart"),null,series,point),
                "chartSheet"=>ChartSelection(tab,null,series,point),
                "shape" or "slicer"=>ShapeSelection(book,picked!,r.Sheet),
                _=>null
            };
            if(r.Kind!=null)
            {
                var obj=JsonSerializer.SerializeToElement(detail,Program.Json);
                if(BoundReference.Text(obj,"kind")!=r.Kind || BoundReference.Text(obj,"id")!=objectId ||
                    BoundReference.Text(obj,"name")!=r.Name)
                    throw new ReferenceChanged("引用对象发生变化，请重新绑定。");
            }
            return BindingSnapshot(id,r.Sheet,SheetStamp(tab),r.Address.Length==0?null:picked,detail);
        }
        if (!locate) return null;
        CheckWindow(app,id.Window);
        if (app.BoundIdentity!=id) throw new ReferenceChanged(BindingKey.Lost);
        WorkbookAnchor.ActivateSheet(app,tab);
        if (r.Kind is "chart" or "pivotChart")
        {
            picked!.Call("Activate");
            if (r.Object.TryGetProperty("seriesIndex",out var index) && index.ValueKind==JsonValueKind.Number)
            {
                var line=picked.Object("Chart").Object("SeriesCollection").Item(index.GetInt32());
                if (r.Object.TryGetProperty("pointIndex",out var point) && point.ValueKind==JsonValueKind.Number)
                    line.Object("Points").Item(point.GetInt32()).Call("Select");
                else line.Call("Select");
            }
        }
        else if (r.Address.Length>0) app.Call("Goto",picked!.Raw,true);
        else picked?.Call("Select");
        return null;
    }
}
