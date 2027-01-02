using System.IO.Compression;
using System.Text.Json.Nodes;
using J=System.Text.Json.Nodes.JsonObject;
internal static class Checks
{
    public static void Run(){
        int charts=Charts.SelfTest();int layout=Layout.SelfTest();
        int style=StyleChecks.Run(),solver=SolverChecks.Run(),shadow=ShadowChecks.Run(),optical=OpticalChecks.Run(),security=SecurityChecks.Run();
        int total=0;
        void Check(bool expr){if(!expr)throw new Exception($"check #{total+1} failed");total++;}
        string Rpc(string s)=>Wire.Dump(Mcp.Respond(JsonNode.Parse(s)!.AsObject(),(op,a)=>new{op,a}));
        Check(Rpc("""{"id":7,"method":"initialize"}""").Contains("ppt-live"));
        Check(Rpc("""{"id":"request","method":"tools/call","params":{"name":"chart_create","arguments":{}}}""").Contains("Missing rows"));
        Check(Rpc("""{"id":1,"method":"tools/call","params":{"name":"chart_create","arguments":{"rows":[["a","b"],["A",1]]}}}""").Contains("chart_create"));
        Check(Rpc("""{"id":3,"method":"tools/call","params":{"name":"delete_slide"}}""").Contains("Missing slideId"));
        Check(Rpc("""{"method":"notifications/initialized"}""")=="null");
        Check(Mcp.Ops["excel_pair"].write&&!Mcp.Ops["layout_preview"].write&&Mcp.Ops["chart_sync"].write);
        Check(ChartParts.SelectIndex(["Paid","Net"],new J{{"seriesName","Net"}},true)==2);
        foreach(var args in new[]{new J(),new J{{"seriesName","Net"},{"seriesIndex",1}},new J{{"seriesName","Gross"}}}){
            try{ChartParts.SelectIndex(["Paid","Net"],args,true);Check(false);}
            catch(ArgumentException){Check(true);}
        }
        try{ChartParts.SelectIndex(["Net","Net"],new J{{"seriesName","Net"}},true);Check(false);}
        catch(ArgumentException){Check(true);}
        int attempts=0;
        int retries=0;
        var ok=RevisionJobs.Retry(()=>{
            if(++attempts<3)throw new IOException("test sharing violation",unchecked((int)0x80070020));
            return 140;
        },CancellationToken.None,(_,code)=>{if(code==unchecked((int)0x80070020))retries++;});
        Check(ok==140&&attempts==3&&retries==2);
        using var stop=new CancellationTokenSource();
        try{
            RevisionJobs.Retry<int>(()=>throw new IOException("test sharing violation",unchecked((int)0x80070020)),stop.Token,(_,_)=>stop.Cancel());
            Check(false);
        }catch(OperationCanceledException){Check(true);}
        Check(Session.Clarify(JsonNode.Parse("""
            {"prompt":"把这个改一下","references":[{"refNo":1,"slideIndex":1},{"refNo":3,"slideIndex":2}]}
            """)!.AsObject())?.Contains("@3")==true);
        Check(Session.Clarify(JsonNode.Parse("""
            {"prompt":"把 @1 的样式套到 @3","references":[{"refNo":1},{"refNo":3}]}
            """)!.AsObject())==null);
        var request=JsonNode.Parse("""
            {"prompt":"@2 和 @3 都是我关注的摘要，把这个改成『W28 渠道观察』",
             "pinned":{"shapes":[{"id":4}]},"references":[{"refNo":2,"slideIndex":3},{"refNo":3,"slideIndex":4}]}
            """)!.AsObject();
        Check(Session.Clarify(request)?.Contains("@2")==true);
        request["prompt"]=request.S("prompt")+"\\n用户补充的目标 · @3";
        Check(Session.Clarify(request)==null);
        request["prompt"]="把 @3改成 W28，@2 保持原样。";
        Check(Session.Clarify(request)==null);
        const string ambiguous="@2 和 @3 都是我关注的摘要，把这个改成『W28 渠道观察』";
        const string natural="只改 @3 的第 4 页摘要，使用 text_edit 替换成『W28 渠道观察』。保留原位置、字号和颜色。保持第 4 页标题与 @2 不动。请读回。";
        Check(Clarification.Parse("@3")== (3,true,false));
        Check(Clarification.Parse(natural)==(3,false,false));
        Check(Clarification.Parse("改 @3 或 @2").Target==null);
        Check(Clarification.Parse("改 @3，保持 @3 不动。").Target==null);
        Check(Clarification.Parse("新任务，查看第 2 页。").IsNew);
        request["prompt"]=ambiguous;
        var clarification=Wire.Obj(Session.ClarificationReply(request)!);
        Check(clarification.B("clarification")&&clarification.S("clarificationId").Length>0);
        request["clarificationId"]=clarification.S("clarificationId");
        request["prompt"]="@2 或 @3";
        Check(Wire.Obj(Session.ClarificationReply(request)!).S("clarificationId")==request.S("clarificationId"));
        request["prompt"]=natural;
        Check(Session.ClarificationReply(request)==null&&request.I("resolvedRefNo")==3&&request.S("prompt")==natural);
        request.Remove("clarificationId");
        request["prompt"]=ambiguous;
        request["clarificationId"]=Wire.Obj(Session.ClarificationReply(request)!).S("clarificationId");
        request["prompt"]="@3";
        Check(Session.ClarificationReply(request)==null&&request.I("resolvedRefNo")==3&&request.S("prompt").Contains(ambiguous));
        request.Remove("clarificationId");
        request["prompt"]=ambiguous;
        request["clarificationId"]=Wire.Obj(Session.ClarificationReply(request)!).S("clarificationId");
        request["prompt"]="新任务，查看第 2 页。";
        Check(Session.ClarificationReply(request)==null&&!request.ContainsKey("resolvedRefNo"));
        var editor=new OleEditActivity();
        editor.Begin(0);
        Check(!editor.Observe(OleWindowSignal.Canvas,1000)&&!editor.CanFinish(OleWindowSignal.Canvas,1000));
        Check(!editor.Observe(OleWindowSignal.Canvas,3000)&&editor.Active);
        Check(!editor.Observe(OleWindowSignal.Editor,3500)&&!editor.CanFinish(OleWindowSignal.Editor,3500));
        Check(!editor.Observe(OleWindowSignal.Unknown,5000)&&!editor.CanFinish(OleWindowSignal.Unknown,5000));
        Check(!editor.Observe(OleWindowSignal.Canvas,6000));
        Check(!editor.Observe(OleWindowSignal.Unknown,6800));
        Check(!editor.Observe(OleWindowSignal.Canvas,6900)&&editor.Observe(OleWindowSignal.Canvas,7650));
        editor.Reset();
        Check(!editor.Active&&!editor.Observe(OleWindowSignal.Editor,8000)&&editor.Active);
        Check(!editor.Observe(OleWindowSignal.Canvas,9000)&&!editor.Observe(OleWindowSignal.Editor,11000));
        Check(!editor.Observe(OleWindowSignal.Canvas,11100)&&editor.Observe(OleWindowSignal.Canvas,12000));
        editor.Reset();editor.Begin(13000);
        editor.RequestFinish(16000);
        Check(!editor.Observe(OleWindowSignal.Unknown,16500)&&!editor.Observe(OleWindowSignal.Canvas,17000));
        Check(editor.Observe(OleWindowSignal.Canvas,17750));
        Check(OleEditing.MatchesTitle("Revision-ABC - PowerPoint","Revision-ABC"));
        Check(!OleEditing.MatchesTitle("Revision-ABCD - PowerPoint","Revision-ABC"));
        Check(new ExcelNumberFormat(164,"0.0%").Display(.208901)=="20.9%");
        Check(new ExcelNumberFormat(4).Display(13205.4)=="13,205.40");
        Check(new ExcelNumberFormat(165,"[$¥-804]#,##0.00").Display(13205.4)=="¥13,205.40");

        Check(new ExcelNumberFormat(10).Display(.23611477122995136)=="23.61%");
        Check(new ExcelNumberFormat(164,"#,##0.00").Equivalent(new ExcelNumberFormat(4)));
        Check(new ExcelNumberFormat(164,"0.0%").Display(.208901)=="20.9%");
        Check(!new ExcelNumberFormat(9).Equivalent(new ExcelNumberFormat(10)));
        var finishAttempts=new OleFinishAttempts();
        Check(finishAttempts.Ready(0));
        finishAttempts.Failed(transient:false,now:0);
        Check(Enumerable.Range(0,205).All(n=>!finishAttempts.Ready(n*550)));
        finishAttempts.Reset();
        finishAttempts.Failed(transient:true,now:0);
        Check(!finishAttempts.Ready(1499)&&finishAttempts.Ready(1500));
        finishAttempts.Failed(transient:true,now:1500);
        Check(!finishAttempts.Ready(90000));
        finishAttempts.Reset();
        Check(finishAttempts.Ready(90000));
        CheckAnchorContent(Check);

        foreach(var fault in new[]{"", "cancel_previous", "before_reveal", "after_reveal"}){
            bool previous=true,visibleCandidate=false;
            int peak=1,recovered=0;
            void Count(){peak=Math.Max(peak,(previous?1:0)+(visibleCandidate?1:0));}
            try{
                RevisionHandoff.Commit(()=>{
                    if(fault=="cancel_previous")throw new OperationCanceledException();
                    previous=false;
                    Count();
                },()=>previous,()=>{
                    if(fault=="before_reveal")throw new IOException();
                    visibleCandidate=true;
                    Count();
                    if(fault=="after_reveal")throw new IOException();
                    return 1;
                },()=>{visibleCandidate=false;Count();},()=>{previous=true;recovered++;Count();});
                Check(fault==""&&visibleCandidate&&!previous&&recovered==0);
            }catch(Exception e) when(e is IOException or OperationCanceledException){
                Check(fault.Length>0&&previous&&!visibleCandidate&&recovered==(fault=="cancel_previous"?0:1));
            }
            Check(peak==1);
        }
        foreach(var item in Mcp.Catalog()){
            var o=Wire.Obj(item);var schema=o["inputSchema"]!;
            Check(schema["required"]!.AsArray().All(f=>schema["properties"]![f!.ToString()]!=null));
        }
        Check(Mcp.Ops["style_fast_apply"].write&&Mcp.Ops["optical_align"].write&&!Mcp.Ops["style_profile_read"].write);
        Wire.Send(new{ok=true,charts,layout,style,solver,shadow,optical,security,protocol=total,tools=Mcp.Ops.Count});
    }

    static void CheckAnchorContent(Action<bool> check){
        string file=Path.Combine(Path.GetTempPath(),"pptlive-content-check-"+Guid.NewGuid().ToString("N")+".pptx");
        RevisionContent Snapshot(string modified,string slide="original",string cell="13305.4",string format="4"){
            using(var zip=ZipFile.Open(file,ZipArchiveMode.Create)){
                void Write(ZipArchive target,string part,string text){
                    using var writer=new StreamWriter(target.CreateEntry(part).Open());
                    writer.Write(text);
                }
                Write(zip,"docProps/core.xml",$"""
                    <cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
                      xmlns:d="http://purl.org/dc/terms/"><d:modified>{modified}</d:modified></cp:coreProperties>
                    """);
                Write(zip,"ppt/slides/slide1.xml",$"<slide>{slide}</slide>");
                using var book=new MemoryStream();
                using(var inner=new ZipArchive(book,ZipArchiveMode.Create,leaveOpen:true)){
                    Write(inner,"xl/worksheets/sheet1.xml",$"<cell>{cell}</cell>");
                    Write(inner,"xl/styles.xml",$"<format>{format}</format>");
                }
                using var embedded=zip.CreateEntry("ppt/embeddings/source.xlsx").Open();
                book.WriteTo(embedded);
            }
            try{return RevisionContent.Read(file);}
            finally{File.Delete(file);}
        }
        var anchor=Snapshot("before");
        var metadata=anchor.Compare(Snapshot("after"));
        check(metadata.changedParts.Length==0&&metadata.bookkeepingParts.SequenceEqual(["docProps/core.xml"]));
        check(anchor.Compare(Snapshot("after",slide:"user concurrent edit")).changedParts.SequenceEqual(["ppt/slides/slide1.xml"]));
        check(anchor.Compare(Snapshot("after",cell:"13306")).changedParts.SequenceEqual(["ppt/embeddings/source.xlsx!/xl/worksheets/sheet1.xml"]));
        check(anchor.Compare(Snapshot("after",format:"0")).changedParts.SequenceEqual(["ppt/embeddings/source.xlsx!/xl/styles.xml"]));
    }
}
