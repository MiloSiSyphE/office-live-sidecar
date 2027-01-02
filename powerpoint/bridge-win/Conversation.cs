using System.Text.Json.Nodes;
using J=System.Text.Json.Nodes.JsonObject;

// Only user-supplied references may resolve local assets. The model never receives an image path.
internal sealed class Conversation
{
    readonly JsonArray? rows;
    readonly string prompt;
    readonly Dictionary<int,J> data=new();
    readonly List<object> dataContext=new();
    readonly string image;
    readonly string source;
    readonly J? pinned;
    readonly int writeTarget;
    public readonly JsonArray references=new();
    public readonly object context;
    public readonly JsonNode? labels;
    public readonly JsonNode? labelsEn;
    public readonly List<object> actions=new();
    public readonly string? initialPath=Office.BoundPath;
    public Conversation(J request,object current,IEnumerable<object> history)
    {
        rows=request["rows"] as JsonArray;
        prompt=request.S("prompt");
        if(request["dataReferences"] is JsonArray attached){
            if(attached.Count>16)throw new ArgumentException("每轮最多引用 16 个 Excel 数据区域。");
            foreach(var item in attached.OfType<J>())AddData(item.I("refNo"),item);
        }
        image=request.S("imagePath");
        source=request.S("source");
        if(source is not ("" or "chart_create" or "excel_chart" or "excel_pair"))throw new ArgumentException("无效的制图来源。");
        labels=request["labels"]?.DeepClone();
        labelsEn=(request["labelsEn"] as JsonArray)?.DeepClone();
        if(request["references"] is JsonArray items){
            if(items.Count>40)throw new ArgumentException("最多保留 40 处引用。");
            foreach(var item in items){
                var target=item!.DeepClone().AsObject();
                int n=target.I("refNo",references.Count+1);
                if(n<=0||data.ContainsKey(n)||references.Any(r=>r!.AsObject().I("refNo")==n))throw new ArgumentException("引用编号重复或无效。");
                target["refNo"]=n;
                try{references.Add(Office.RefreshReference(target));}
                catch(ArgumentException){target["missing"]=true;references.Add(target);}
            }
        }
        foreach(var unavailable in references.OfType<J>().Where(item=>item.B("missing"))){
            int number=unavailable.I("refNo");
            if(references.Count==1||System.Text.RegularExpressions.Regex.IsMatch(prompt,$@"@{number}(?!\d)"))
                throw new ArgumentException($"引用 @{number} 已失效，请重新选择。");
        }
        writeTarget=request.I("resolvedRefNo");
        pinned=writeTarget>0
            ?references.OfType<J>().Single(r=>r.I("refNo")==writeTarget&&!r.B("missing"))
            :references.Count==1?references[0]!.AsObject():request["pinned"] as J;
        object? attachment=null;
        if(rows!=null){
            int n=rows.FirstOrDefault()?.AsArray().Count??0;
            ExcelGrid.CheckSize(rows.Count,n);
            if(rows.Any(r=>r is not JsonArray row||row.Count!=n))throw new ArgumentException("所附区域的列数不一致。");
            var preview=rows.Take(8).Select(r=>r!.AsArray().Take(40).Select(c=>
                c is JsonValue value&&value.TryGetValue<string>(out var str)&&str.Length>160 ? JsonValue.Create(str[..160]+"…") : c).ToArray()).ToArray();
            attachment=new{rowCount=rows.Count,columnCount=n,preview,truncated=rows.Count>8||n>40};
        }
        context=new{current,pinned,references,writeTarget=writeTarget>0?(int?)writeTarget:null,dataReferences=dataContext,source,attachment,image=Path.GetFileName(image),profile=Profile.Public(),history=history.TakeLast(8)};
    }

    public JsonArray Refresh(){
        var result=new JsonArray();
        foreach(var item in references.OfType<J>()){
            try{result.Add(Office.RefreshReference(item));}
            catch{var old=item.DeepClone().AsObject();old["missing"]=true;result.Add(old);}
        }
        return result;
    }
    public object ScriptInput(J a){
        var script=a.S("script");
        if(string.IsNullOrWhiteSpace(script)||script.Length>60000)throw new ArgumentException("脚本不能为空或超过 60000 字符。");
        var target=Office.ScriptTarget(a);
        a["slideId"]=target["slideId"]!.DeepClone();
        a["ids"]=target["ids"]!.DeepClone();
        var refs=references.OfType<J>().Where(r=>!r.B("missing")).Select(r=>new{refNo=r.I("refNo"),slideId=r.I("slideId"),
            ids=r["shapes"]!.AsArray().OfType<J>().Select(o=>o.I("id")).ToArray()}).ToArray();
        return new{script,path=Office.BoundPath,target,refs,rows};
    }

    void AddData(int number,J sheet){
        if(number<1||data.Count>=16||data.ContainsKey(number)||references.OfType<J>().Any(r=>r.I("refNo")==number))
            throw new ArgumentException("数据引用编号重复、无效或超过上限。");
        var rows=sheet["rows"]?.AsArray()??throw new ArgumentException("缺少 Excel 数据区域。");
        _=ExcelGrid.Parse(new J{{"rows",rows.DeepClone()}});
        data.Add(number,sheet);
        dataContext.Add(new{refNo=number,name=sheet.S("name"),sheet=sheet.S("sheet"),range=sheet.S("range"),
            headers=sheet["headers"],columns=sheet["columns"],percentColumns=sheet["percentColumns"],
            rowCount=rows.Count,readAt=sheet["readAt"],preview=sheet["preview"]});
    }
    public object Local(string op,J args){
        string path=args.S("path");
        if(path.Length<5||!prompt.Contains(path,StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("请用户明确选择文件，或在本轮输入完整路径。");
        if(op=="workbook_inspect")return ChartPackage.InspectLocal(path);
        int number=args.I("dataRefNo");
        var sheet=ChartPackage.ReadLocal(args);
        AddData(number,sheet);
        return dataContext[^1];
    }
    JsonArray DataRows(J a){
        int id=a.I("dataRefNo");
        if(id>0)return data.TryGetValue(id,out var workbook)?workbook["rows"]!.AsArray()
            :throw new ArgumentException($"找不到 Excel 数据区域 @{id}。");
        if(rows!=null)return rows;
        if(data.Count==1)return data.Values.First()["rows"]!.AsArray();
        throw new ArgumentException(data.Count>1?"请先指定要使用的数据区域编号。":"本轮没有 Excel 数据。");
    }

    public object Read(J a){
        var rows=DataRows(a);
        int start=a.I("row",1),count=a.I("count",25);
        if(start<1||start>rows.Count||count<1||count>100)throw new ArgumentException("起始行或行数无效，一次最多读取 100 行。");
        return new{row=start,total=rows.Count,rows=rows.Skip(start-1).Take(count).ToArray()};
    }
    public string Resolve(string op,J a){
        if(op=="picture_insert"){
            if(image.Length==0)throw new Exception("请在输入框附加待插入图片。");
            a["path"]=image;op="picture_add";
        }
        if(op=="data_insert"){
            var rows=DataRows(a);
            op=a.S("mode","auto");a.Remove("mode");
            if(op=="auto")op=source==""?Profile.Values.S("source"):source;
            if(op=="")op="chart_create";
            if(op is not ("chart_create" or "excel_pair" or "excel_create" or "table_add" or "chart_update" or "excel_update" or "table_edit"))
                throw new ArgumentException("请指定表格或图表操作。已选中的 Excel 对象请用 excel_chart。");
            int width=rows[0]!.AsArray().Count;
            var cols=a["columns"] is JsonArray columns?columns.Select(c=>c!.GetValue<int>()).ToArray():Enumerable.Range(1,width).ToArray();
            if(cols.Length==0||cols.Distinct().Count()!=cols.Length||cols.Any(i=>i<1||i>width))throw new ArgumentException("列号无效，第一列为 1。");
            var selected=new JsonArray();
            foreach(var row in rows)selected.Add(new JsonArray(cols.Select(i=>row![i-1]?.DeepClone()).ToArray()));
            a["rows"]=selected;a.Remove("columns");
            int region=a.I("dataRefNo");
            if(region==0&&this.rows==null&&data.Count==1)region=data.Keys.First();
            if(data.TryGetValue(region,out var dataset)&&dataset["numberFormats"] is JsonArray formats){
                a["numberFormats"]=new JsonArray(formats.Select(row=>(JsonNode?)new JsonArray(
                    cols.Select(i=>row![i-1]?.DeepClone()).ToArray())).ToArray());
            }
            if(dataset?["percentColumns"] is JsonArray percent){
                var numbers=percent.Select(x=>x!.GetValue<int>()).ToHashSet();
                a["percentColumns"]=new JsonArray(cols.Select((column,index)=>(column,index))
                    .Where(pair=>numbers.Contains(pair.column)).Select(pair=>(JsonNode?)JsonValue.Create(pair.index)).ToArray());
                int secondary=a.I("secondary",a.S("kind")=="combo"?cols.Length-1:0);
                if(secondary>0&&secondary<cols.Length&&numbers.Contains(cols[secondary])&&a["secondaryFormat"]==null)
                    a["secondaryFormat"]="0.00%";
                if(a["numberFormat"]==null&&cols.Skip(1).Where((_,i)=>i+1!=secondary).All(numbers.Contains))
                    a["numberFormat"]="0.00%";
            }
        }
        if(op is "chart_create" or "excel_pair"){
            if(source=="excel_chart")throw new Exception("本轮已选用现有 Excel 对象，请使用 excel_chart。");
            if(source!="")op=source;
        }
        if(writeTarget>0&&((Mcp.Ops.TryGetValue(op,out var spec)&&spec.write)||op is "powershell_com" or "picture_add" or "template_deck")){
            if(a["refNo"]!=null&&a.I("refNo")!=writeTarget)
                throw new ArgumentException($"本轮只可编辑已确认的 @{writeTarget}。");
            if(op=="template_deck"||(op=="delete_slide"&&pinned?["shapes"] is JsonArray {Count:>0}))
                throw new ArgumentException("此操作超出已确认的对象范围。");
            a["refNo"]=writeTarget;
        }
        J? target=null;
        if(a["refNo"]!=null){
            int number=a.I("refNo");
            target=references.OfType<J>().FirstOrDefault(r=>r.I("refNo")==number)
                ??throw new ArgumentException($"未找到引用 @{number}。");
            if(target.B("missing"))throw new ArgumentException($"引用 @{number} 已失效，请重新选取。");
            if((a["slideId"]!=null&&a.I("slideId")!=target.I("slideId"))||
               (a["slideIndex"]!=null&&a.I("slideIndex")!=target.I("slideIndex")))
                throw new ArgumentException("引用和指定页面冲突。");
            if(a["ids"] is JsonArray ids && target["shapes"] is JsonArray {Count:>0} picked){
                var allowed=picked.OfType<J>().Select(x=>x.I("id")).ToHashSet();
                if(ids.Count==0||ids.Any(id=>!allowed.Contains(id!.GetValue<int>())))throw new ArgumentException("对象不在引用范围内。");
            }
        }else if(a["slideId"]==null&&a["slideIndex"]==null&&op is not ("delete_selected" or "delete_slide"))target=pinned;
        if(target?.B("missing")==true)throw new ArgumentException("默认引用已失效，请重新选择。");
        if(target!=null&&target.I("slideId")>0){
            a["slideId"]=target.I("slideId");
            if(op is "style_fast_apply" or "optical_align" && target["shapes"] is JsonArray {Count:>0} opticalShapes){
                var allowed=opticalShapes.OfType<J>().Select(x=>x.I("id")).ToHashSet();
                if(a.S("scope")=="slide" || a["selectedIds"] is JsonArray selected &&
                    (selected.Count==0 || selected.Any(id=>!allowed.Contains(id!.GetValue<int>()))))
                    throw new ArgumentException("对齐范围超出已确认的引用对象。");
            }
            if(a["ids"]==null&&target["shapes"] is JsonArray shapes&&(shapes.Count>0||a["refNo"]!=null))
                a["ids"]=new JsonArray(shapes.Select(s=>s!["id"]!.DeepClone()).ToArray());
        }
        if(op is "delete_selected" or "delete_slide"){
            if(a.I("slideId")<=0)throw new ArgumentException("请提供明确的 slideId 或引用。");
            if(op=="delete_selected"&&a["ids"] is not JsonArray {Count:>0})throw new ArgumentException("删除需要明确指定对象。");
        }
        // "confirmed" is never set here. Only the host sets it, after a verified approval (Session.AuthorizeAgent).
        return op;
    }
    public void Remember(string op,J a,object result){
        if(actions.Count>=24)actions.RemoveAt(0);
        var target=new J();
        foreach(var key in new[]{"refNo","dataRefNo","stepKey","slideId","ids","mode","reference","optical","gap","dx","dy","threshold","kind","start","page","layout","design"})
            if(a[key]!=null)target[key]=a[key]!.DeepClone();
        var r=Wire.Obj(result);
        var output=new J();
        foreach(var key in new[]{"slideId","id","sourceId","range","applied"})if(r[key]!=null)output[key]=r[key]!.DeepClone();
        if(r["source"] is J src)output["sourceId"]=src.I("id");
        if(r["chart"] is J chart)output["chartId"]=chart.I("id");
        actions.Add(new{op,target,output});
    }
}
