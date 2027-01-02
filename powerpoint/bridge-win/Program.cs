using System.Collections.Concurrent;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json.Nodes;
using System.IO.Compression;
using J = System.Text.Json.Nodes.JsonObject;

internal static class Program
{
    static readonly BlockingCollection<Action> work=new();
    static readonly CancellationTokenSource done=new();
    static CancellationTokenSource? chat;
    static CancellationTokenSource? direct;
    internal static CancellationToken ChatToken=>chat?.Token??direct?.Token??done.Token;
    static string last="";
    static DateTime lastGc=DateTime.UtcNow;
    [StructLayout(LayoutKind.Sequential)]struct Msg{public IntPtr window;public uint message;public UIntPtr wParam;public IntPtr lParam;public uint time;public int x,y;public uint reserved;}
    [DllImport("user32")]static extern bool PeekMessage(out Msg msg,IntPtr win,uint min,uint max,uint remove);
    [DllImport("user32")]static extern bool TranslateMessage(ref Msg msg);
    [DllImport("user32")]static extern IntPtr DispatchMessage(ref Msg msg);
    static void Pump(){
        if(OperatingSystem.IsWindows())while(PeekMessage(out var m,IntPtr.Zero,0,0,1)){TranslateMessage(ref m);DispatchMessage(ref m);}
        if((DateTime.UtcNow-lastGc).TotalSeconds>15){
            // Bound document and window stay owned by this STA.
            GC.Collect();lastGc=DateTime.UtcNow;
        }
    }
    /// <summary>Runs <paramref name="f"/> on the COM STA and waits. For worker threads only: never call from the STA itself.</summary>
    internal static T OnSta<T>(Func<T> f,CancellationToken ct){
        var done=new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        work.Add(()=>{
            try{ct.ThrowIfCancellationRequested();done.SetResult(f());}
            catch(Exception e){done.SetException(e);}
        });
        try{return done.Task.WaitAsync(ct).GetAwaiter().GetResult();}
        catch(AggregateException e) when(e.InnerException!=null){throw e.InnerException;}
    }
    /// <summary>Long jobs (model calls, solver) run off the STA. The slot also blocks other ops, like a chat turn.</summary>
    static void Background(string id,Func<CancellationToken,object> job){
        chat=CancellationTokenSource.CreateLinkedTokenSource(done.Token);
        var token=chat.Token;
        _=Task.Run(()=>{
            object? result=null;Exception? failure=null;
            try{result=job(token);}
            catch(Exception e){failure=e is OperationCanceledException?new Exception("已取消，原稿未改动。"):e;}
            work.Add(()=>{chat!.Dispose();chat=null;Reply(id,result,failure);Poll(true);});
        });
    }
    static void Poll(bool force=false){
        var window=chat==null&&OperatingSystem.IsWindows()&&OleEditing.Monitoring?OleEditing.WindowStatus():null;
        if(window is {anchorInputEnabled:false} or {editOwned:true}){
            Session.ObserveOpticalPage(0);
            OleEditing.Poll(null,window);
            return;
        }
        object item;
        try{item=Office.Selection();}
        catch(Office.BindingLostException e){item=new{lost=true,error=e.Message};}
        catch(Exception e){item=new{error=e.Message};}
        if(chat==null&&OperatingSystem.IsWindows()){
            try{
                var binding=Office.BindingId;
                OleEditing.Poll(Wire.Obj(item),window);
                if(Office.BindingId!=binding)item=Office.Selection();
            }
            catch(Exception e){Session.ExcelMonitorError(e);}
        }
        string t=Wire.Dump(item);if(force||t!=last){last=t;Wire.Push("selection",item);}
        Session.ObserveOpticalPage(Wire.Obj(item).I("slideId"));
        Session.SyncPermission();
        if(chat==null)Session.ObserveTweaks();
    }
    static void Reply(string id,object? result=null,Exception? e=null){
        if(e is Office.RevisionException revision)
            Wire.Send(new{id,ok=false,error=e.Message,diagnostic=new{stage=revision.Stage,code=$"0x{e.GetBaseException().HResult:X8}"}});
        else if(e!=null)Wire.Send(new{id,ok=false,error=e.Message});
        else Wire.Send(new{id,ok=true,result});
    }
    static bool scriptBusy;
    static async Task RunScript(string input,J args,CancellationToken token,TaskCompletionSource<object> reply){
        JsonObject? result=null;Exception? failure=null;
        try{result=await PowerShellCom.Run(input,token);}
        catch(Exception e){failure=e;}
        work.Add(()=>{
            scriptBusy=false;
            try{
                if(failure!=null)throw failure;
                token.ThrowIfCancellationRequested();
                reply.SetResult(Session.FinishScript(args,result!));
            }catch(Exception e){
                Session.ScriptError(args,e);
                reply.SetException(e);
            }
        });
    }
    static Task<object> FromAgent(string op,J a,CancellationToken token){
        var t=new TaskCompletionSource<object>(TaskCreationOptions.RunContinuationsAsynchronously);
        work.Add(()=>{
            try{
                token.ThrowIfCancellationRequested();
                if(!Mcp.Ops.ContainsKey(op))throw new Exception("工具不可用");
                Wire.Push("progress",new{op,script=op=="powershell_com"?a.S("script"):null});
                if(op=="powershell_com"){
                    var input=Session.PrepareScript(a);
                    scriptBusy=true;
                    _=Task.Run(()=>RunScript(input,a,token,t));
                }else t.SetResult(Session.Execute(op,a,true));
            }catch(Exception e){t.SetException(e);}
        });
        return t.Task;
    }
    static void Handle(string line)
    {
        string id="";
        try{
            var r=JsonNode.Parse(line)!.AsObject();id=r.S("id");string op=r.S("op");var a=r["args"] as J??new();
            if(op=="style_apply_fast")op="style_fast_apply";
            if(op is "cancel" or "optical_cancel"){chat?.Cancel();Reply(id,new{cancelled=true});return;}
            if(op is "permission_decide" or "permission_revoke" or "permission_full_tools"){Reply(id,Session.PermissionOp(op,a));return;}
            if(chat!=null)throw new Exception("请等本轮对话完成或先停止。");
            if(op=="chat"){
                string prompt=a.S("prompt").Trim();
                if(prompt.Length==0)throw new Exception("请输入问题。");
                if(Session.ClarificationReply(a) is { } question){
                    Reply(id,question);
                    return;
                }
                var info=Session.StartChat(a);chat=CancellationTokenSource.CreateLinkedTokenSource(done.Token);
                var token=chat.Token;
                _=Task.Run(async()=>{
                    string answer="";Exception? failure=null;
                    try{answer=await Agent.Run(info,FromAgent,token);}
                    catch(Exception e){failure=e is OperationCanceledException?new Exception("对话已停止。已执行的修改可通过回退恢复。"):e;}
                    work.Add(()=>{
                        if(failure==null&&Office.BindingLost)failure=new Office.BindingLostException();
                        chat!.Dispose();chat=null;
                        var reply=Session.EndChat(prompt,answer,failure);
                        Reply(id,reply,failure);Poll(true);
                    });
                });
                return;
            }
            if(op=="style_absorb"){Background(id,ct=>Session.Absorb(a,ct));return;}
            if(op=="optical_run"||(op=="optical_align"&&a.B("previewOnly"))){
                if(op=="optical_align")a.Remove("consentUpload");
                if(Office.BoundPath==null)throw new Exception("请先导入或新建演示文稿。");
                Background(id,ct=>Session.RunOptical(a,ct));return;
            }
            using var input=CancellationTokenSource.CreateLinkedTokenSource(done.Token);
            direct=input;
            object result;
            try{result=Session.Execute(op,a,false);}
            finally{direct=null;}
            Reply(id,result);
            if(Office.BoundPath!=null && op!="status")Poll(true);
        }catch(Exception e){Reply(id,null,e);}
    }
#if DEBUG
    static object LocalPairForTest(string file,int page,J args){
        var data=ChartPackage.ReadLocal(args["workbook"]!.AsObject());
        data["refNo"]=7;
        args["dataRefNo"]=7;
        var turn=new Conversation(new J{{"source","excel_pair"},{"dataReferences",new JsonArray(data)}},new{},[]);
        if(turn.Resolve("data_insert",args)!="excel_pair")throw new InvalidOperationException("Expected data_insert to resolve to excel_pair.");
        var grid=ExcelGrid.Parse(args);
        var area=OleSheetPreview.Fit(grid,new(40,120,355,310));
        var source=ChartPackage.AddOle(file,page,grid,area.X,area.Y,area.W,area.H);
        var chart=ChartPackage.Write(file,page,0,source.id,grid,args,420,120,355,310);
        return new{source,chart};
    }
    static RevisionContent.Difference CompareAnchorForTest(string file,int page,int id,J args){
        string later=args.S("later");
        var baseline=args.B("useLiveFrame")?ChartPackage.ReadOleFrame(file,page,id):null;
        var after=args.B("moveLiveFrame")&&baseline!=null?baseline with{X=baseline.X+1}:baseline;
        return RevisionContent.Read(file,page,id,baseline).Compare(RevisionContent.Read(later,page,id,after));
    }
    static ChartPackage.OleData PreviewOleForTest(string file,int page,int id,J options){
        ChartPackage.RefreshOlePreview(file,page,id,new OleEditing.Frame(
            options.F("x",40),options.F("y",120),options.F("w",355),options.F("h",310)));
        return ChartPackage.ReadOle(file,page,id);
    }
#endif
    [STAThread]
    static int Main(string[] args)
    {
        Console.InputEncoding=Console.OutputEncoding=new UTF8Encoding(false);
#if DEBUG
        if(args.Length==3&&args[0]=="--test-dialog"&&!OperatingSystem.IsWindows()){
            Session.TestDialog(args[1]);args=["--host"];
        }
        if(args.Length==2&&args[0]=="--test-chart"){
            // Read JSON from stdin and write only to a caller-created scratch copy.
            var a=JsonNode.Parse(Console.In.ReadToEnd())!.AsObject();
            Wire.Send(ChartPackage.Write(args[1],a.I("slideId",257),a.I("id"),a["sourceId"]?.GetValue<int>(),ExcelGrid.Parse(a),a,40,30,500,300));return 0;
        }
        if(args.Length==2&&args[0]=="--test-workbook"){
            var a=JsonNode.Parse(Console.In.ReadToEnd())!.AsObject();
            a["path"]=Path.GetFullPath(args[1]);
            try{
                Wire.Send(a.Count==1?ChartPackage.InspectLocal(a.S("path")):ChartPackage.ReadLocal(a));
                return 0;
            }catch(Exception e){Wire.Send(new{error=e.Message});return 1;}
        }
        if(args.Length==2&&args[0]=="--test-revision"){
            var a=JsonNode.Parse(Console.In.ReadToEnd())!.AsObject();
            int page=a.I("slideId"),id=a.I("id");
            try{
                object result=a.S("op") switch{
                    "preview_ole"=>PreviewOleForTest(args[1],page,id,a),
                    "pair_local"=>LocalPairForTest(args[1],page,a),
                    "compare_anchor"=>CompareAnchorForTest(args[1],page,id,a),
                    "add_ole"=>ChartPackage.AddOle(args[1],page,ExcelGrid.Parse(a),40,120,355,310),
                    "seed_native_ole"=>ChartPackage.SeedNativeOle(args[1],page,id,ExcelGrid.Parse(a)),
                    "read_ole"=>ChartPackage.ReadOle(args[1],page,id),
                    "write_ole"=>ChartPackage.WriteOle(args[1],page,id,ExcelGrid.Parse(a),a),
                    "restyle"=>ChartPackage.Restyle(args[1],page,id,a),
                    _=>throw new ArgumentException("Unknown test operation.")
                };
                Wire.Send(result);return 0;
            }catch(Exception e){Wire.Send(new{error=e.Message});return 1;}
        }
        if(args.Length==2&&args[0]=="--test-qa"){QaChecks.Run(args[1]);return 0;}
        if(args.Length==2&&args[0]=="--test-pipe"){
            var input=new Agent.Input(args[1],"test","{}","",PermissionMode.ReadOnly);
            var answer=Agent.Run(input,(op,a,ct)=>Task.FromResult<object>(new{hello=true}),CancellationToken.None).GetAwaiter().GetResult();
            if(answer!="verified relay")return 1;
            Console.WriteLine("Test CLI, MCP relay and read-only gate verified.");
            return 0;
        }
#endif
        if(args.Length==4&&args[0]=="--inspect-chart"){
            try{Wire.Send(ChartPackage.Read(args[1],int.Parse(args[2]),int.Parse(args[3])));return 0;}
            catch(Exception e){Wire.Send(new{error=e.Message});return 1;}
        }
        if(args.Length>=3&&args[0]=="--style-absorb"){
            // Offline Layer 1 only: deterministic extraction, no model call, nothing written but the output file.
            try{
                var profile=StyleAbsorber.Absorb(args.Skip(2).Select(Path.GetFullPath).ToList(),null,null,CancellationToken.None);
                File.WriteAllText(args[1],Wire.Dump(profile));return 0;
            }catch(Exception e){Wire.Send(new{error=e.Message});return 1;}
        }
        if(args.Contains("--self-test")){Checks.Run();return 0;}
        if(args.Contains("--mcp")){
            int i=Array.IndexOf(args,"--pipe");Mcp.Serve(i<0?null:args[i+1]);return 0;
        }
        int qa=Array.IndexOf(args,"--qa-root");
        if(qa>=0)Session.ConfigureQaRoot(args[qa+1]);
        bool watch=args.Contains("--watch");
        if(!watch&&!args.Contains("--host")){Console.Error.WriteLine("PowerPointComBridge --host | --mcp | --watch | --self-test");return 2;}
        Console.CancelKeyPress+=(_,e)=>{e.Cancel=true;done.Cancel();};
        if(!watch)_=Task.Run(()=>{
            try{
                while(Console.ReadLine() is string line){
                    var copy=line;
                    // Cancellation must also reach long transactions on the COM STA.
                    try{
                        if(JsonNode.Parse(line) is J message&&message.S("op") is "cancel" or "optical_cancel")
                            (Volatile.Read(ref chat)??Volatile.Read(ref direct))?.Cancel();
                    }catch(System.Text.Json.JsonException){}catch(ObjectDisposedException){}
                    work.Add(()=>Handle(copy));
                }
            }
            finally{
                // Also interrupt an active transaction while the STA is busy.
                try{(Volatile.Read(ref chat)??Volatile.Read(ref direct))?.Cancel();}
                catch(ObjectDisposedException){}
                work.Add(()=>done.Cancel());
            }
        });
        long next=0;
        while(!done.IsCancellationRequested){
            Pump();if(work.TryTake(out var a,50))a();
            if(!scriptBusy && Environment.TickCount64>next && (watch||Office.BoundPath!=null)){Poll();next=Environment.TickCount64+550;}
        }
        chat?.Cancel();
        if(Session.QaRoot!=null)Office.CloseQaWindows(Session.QaRoot);
        return 0;
    }
}

internal static partial class Session
{
    public static readonly string Root=DataRoot();
    static string DataRoot(){
#if DEBUG
        if(Environment.GetEnvironmentVariable("PPTLIVE_QA_DATA_ROOT") is {Length:>0} qaDataRoot)
            return Path.GetFullPath(qaDataRoot);
#endif
        return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"PowerPointLive");
    }
    static string Prefs=>Path.Combine(Root,"PowerPoint_Preferences.md");
    static string folder="";
    internal static string? QaRoot{get;private set;}
    static string qaPrefix="";
    static string qaFault="";
    internal static string ManagedName(string name)=>qaPrefix+name;
    internal static void ConfigureQaRoot(string path){
        string root=Path.GetFullPath(path);
        string leaf=Path.GetFileName(root);
        if(!System.Text.RegularExpressions.Regex.IsMatch(leaf,@"^PPLQA-[0-9a-f]{12}$")||
           !Directory.Exists(root)||Directory.EnumerateFileSystemEntries(root).Any())
            throw new ArgumentException("QA 需要运行级唯一空目录。");
        QaRoot=root;
        qaPrefix=leaf+"-";
    }
    internal static bool TakeRevisionTestFault(string stage){
        if(QaRoot==null||qaFault!=stage)return false;
        qaFault="";
        return true;
    }
    internal static void CheckRevisionTestFault(string stage){
        if(!TakeRevisionTestFault(stage))return;
        if(stage=="cancel_hidden")throw new OperationCanceledException("QA cancel after hidden validation.");
        throw new IOException("QA injected failure at "+stage);
    }
#if DEBUG
    public static void TestDialog(string path){
        folder=Directory.CreateTempSubdirectory("dialog-").FullName;
        string dest=Unique("test");
        File.Copy(path,dest);
        Office.TestDocument=new QaChecks.TestDeck(dest);
        Office.Bind(Office.TestDocument,dest);
    }
#endif
    record Snapshot(string file,int page,int turns);
    sealed record Receipt(string op,string signature,object result,int page,int[] ids);
    static readonly Dictionary<string,Receipt> completedSteps=new();
    static string Signature(J args)=>Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
        Encoding.UTF8.GetBytes(Wire.Dump(args.OrderBy(k=>k.Key).ToDictionary(k=>k.Key,k=>k.Value)))));
    static bool Trackable(string op)=>op is "slide_add" or "template_add" or "text_add" or "excel_pair";
    static Receipt RecordStep(string op,string signature,J a,object result){
        var output=Wire.Obj(result);
        int page=output.I("slideId",a.I("slideId"));
        if(page<=0)page=Wire.Obj(Office.Selection()).I("slideId");
        int[] ids=op=="excel_pair"?new[]{output["source"]!.AsObject().I("id"),output["chart"]!.AsObject().I("id")}:
            op=="text_add"?new[]{output.I("id")}:Array.Empty<int>();
        return new(op,signature,result,page,ids);
    }
    static bool ReceiptExists(Receipt receipt){
        try{
            var slide=Wire.Obj(Office.Direct("slide_read",new J{{"slideId",receipt.page}}));
            var actual=slide["shapes"]!.AsArray().OfType<J>().Select(x=>x.I("id")).ToHashSet();
            return receipt.ids.All(actual.Contains);
        }catch(COMException){return false;}
    }
    static long lastExcelError;
    public static void ExcelMonitorError(Exception e){
        long now=Environment.TickCount64;
        if(now-lastExcelError<5000)return;
        lastExcelError=now;
        Log("excel_monitor",new J(),"waiting",new{code=$"0x{e.HResult:X8}"});
    }
    public static void ExcelFinishFailure(int page,int id,Exception error,bool interactive,bool paused)
    {
        Log("excel_edit_finish",new J{{"slideId",page},{"ids",new JsonArray(id)}},paused?"paused":"waiting",
            new{interactive,stage=(error as Office.RevisionException)?.Stage,code=$"0x{error.GetBaseException().HResult:X8}"});
    }
    public static object CaptureExcelBaseline(){
        string file=Unique("Before-Excel");
        int page=Office.SaveSnapshot(file);
        return new Snapshot(file,page,history.Count);
    }
    public static void DiscardExcelBaseline(object? checkpoint){
        if(checkpoint is Snapshot snap&&!undo.Contains(snap)){
            try{File.Delete(snap.file);}catch(IOException){}
        }
    }
    public static void AcceptExcelBaseline(object checkpoint){
        if(checkpoint is Snapshot snap&&snap.turns<=history.Count){
            undo.Push(snap);
            Log("snapshot_excel_edit",new J{{"slideId",snap.page}},"ok");
        }
    }
    static readonly Stack<Snapshot> undo=new();
    sealed record ChatHistory(string ask,string answer,string[] tools,JsonNode? labels,List<object> actions,JsonNode? labelsEn,bool error);
    static readonly List<ChatHistory> history=new();
    static bool agentSnapshot;
    static Conversation? turn;
    static string? turnId,turnBinding;
    static string? pending,pendingOp,pendingInput;
    static readonly Queue<string> diagnostics=new();
    static readonly List<string> usedTools=new();
    public static int Count=>undo.Count;
    static string Unique(string stem)=>Path.Combine(folder,ManagedName(stem)+"-"+DateTime.Now.ToString("HHmmssfff")+"-"+Guid.NewGuid().ToString("N")[..5]+".pptx");
    static object Status()=>new {version="1.4.4",permission=PermissionState(),profile=Profile.Public(),pending,original=Office.Original,bindingId=Office.BindingId,bindingLost=Office.BindingLost,bound=Office.BoundPath!=null,path=Office.BoundPath,undo=Count,history,claude=Agent.Find()!=null,prefs=File.Exists(Prefs)?File.ReadAllText(Prefs):"",tools=Mcp.Ops.Count};
    static void Log(string op,J a,string state,object? extra=null){

        try{
            var row=new {at=DateTimeOffset.Now,bindingId=Office.BindingId,turnId,op,state,slideId=a["slideId"],ids=a["ids"],keys=a.Select(p=>p.Key).ToArray(),extra};
            string line=Wire.Dump(row);
            lock(diagnostics){
                diagnostics.Enqueue(line);while(diagnostics.Count>500)diagnostics.Dequeue();
                if(folder.Length>0)File.AppendAllText(Path.Combine(folder,"operations.jsonl"),line+"\n");
            }
        }catch(Exception e) when(e is IOException or UnauthorizedAccessException){}
    }
    public static void Phase(string state,int page,object? detail=null){
        Log("chart_revision",new J{{"slideId",page}},state,detail);
        Wire.Push("transaction",new{stage=state,slideId=page});
    }
    static void ValidateTurn(){
        if(turn==null||turnBinding!=Office.BindingId)throw new InvalidOperationException("本轮文稿绑定已失效。");
        _=Office.BoundDocument();
    }
    static void SnapshotNow(){
        string file=Unique("Before");
        int page=Office.SaveSnapshot(file);
        undo.Push(new(file,page,history.Count));
        Log("snapshot",new J{{"slideId",page}},"ok",Path.GetFileName(file));
    }
    static object Load(string op,J a){
        string original=a.S("path");
        string dest;
        bool recover=op=="reconnect" || (pending!=null&&pendingOp==op&&pendingInput==original);
        if(recover){
            dest=pending??Office.BoundPath??throw new Exception("没有待重连的工作副本。");
        }else{
            string dir=Path.Combine(QaRoot??Path.Combine(Root,"Work"),DateTime.Now.ToString("yyyyMMdd-HHmmss")+"-"+Guid.NewGuid().ToString("N")[..6]);
            Directory.CreateDirectory(dir);
            string stem=op=="open"?Path.GetFileNameWithoutExtension(original):"Presentation";
            dest=Path.Combine(dir,ManagedName(stem[..Math.Min(70,stem.Length)])+"-Live-"+dir[^6..]+".pptx");
        }
        string? previousBinding=Office.BindingId;
        Office.Binding binding;
        try{binding=Office.Load(recover?"reconnect":op,original,dest);}
        catch(Exception e) when(!recover && File.Exists(dest)){
            if(Office.CanRecover(dest)){
                pending=dest;pendingOp=op;pendingInput=original;
                throw new IOException("副本已生成。可重试固定刚才打开的窗口。"+e.Message,e);
            }
            throw new IOException("副本已保存但无法打开。请从文件菜单重新选择。"+e.Message,e);
        }
        folder=Office.Original?"":Path.GetDirectoryName(dest)!;
        bool recoveredNewDocument=pending!=null&&recover;
        pending=pendingOp=pendingInput=null;
        if(previousBinding!=Office.BindingId){
            SyncPermission();
            OleEditing.Reset();undo.Clear();history.Clear();completedSteps.Clear();clarification=null;
            if(op!="reconnect"||recoveredNewDocument)Profile.ResetTemplate();
        }
        object? audit=null;
        try{audit=Office.Direct("layout_audit",new J());}catch(Exception e){Log("layout_audit",a,"error",new{e.HResult});}
        return new{binding.overview,binding.selection,status=Status(),audit,excelState=OleEditing.CurrentState};
    }
    static object Connect(J a){
        var binding=Office.Connect(a.S("key"));
        folder="";
        SyncPermission();
        OleEditing.Reset();undo.Clear();history.Clear();completedSteps.Clear();clarification=null;
        Profile.ResetTemplate();
        pending=pendingOp=pendingInput=null;
        return new{binding.overview,binding.selection,status=Status()};
    }
    static object Restore(){
        if(!undo.TryPeek(out var snap))throw new Exception("没有可以回退的轮次。");
        if(snap.file.Length==0){
            undo.Pop();history.RemoveRange(snap.turns,history.Count-snap.turns);
            Log("rewind_chat",new J(),"ok");return new{overview=Office.Overview(),selection=Office.Selection(),status=Status()};
        }
        OleEditing.Reset();
        var dest=Unique("Restored");
        var binding=Office.RestoreRevision(snap.file,dest,snap.page);
        SyncPermission();
        undo.Pop();history.RemoveRange(snap.turns,history.Count-snap.turns);
        object selection=binding.selection;
        Log("restore_snapshot",new J(),"ok",Path.GetFileName(snap.file));
        return new{binding.overview,selection,status=Status()};
    }
    static object ExportLog(string path){
        if(!path.EndsWith(".zip",StringComparison.OrdinalIgnoreCase))throw new ArgumentException("请选择 ZIP 路径。");
        using var file=File.Open(path,FileMode.CreateNew);
        using var z=new ZipArchive(file,ZipArchiveMode.Create);
        using(var log=new StreamWriter(z.CreateEntry("operations.jsonl").Open(),new UTF8Encoding(false)))
            foreach(string row in diagnostics)log.WriteLine(row);
        using var info=new StreamWriter(z.CreateEntry("info.json").Open());
        info.Write(Wire.Dump(new{version="1.4.4",bound=Office.BoundPath!=null,pending=pending!=null,os=Environment.OSVersion.ToString(),claude=Agent.Find()!=null,undo=Count}));
        return new{path};
    }
    public static string PrepareScript(J a){
        usedTools.Add("powershell_com");
        try{
            if(turn==null||!agentSnapshot)throw new Exception("需要全工具对话和可回退的副本。");
            ValidateTurn();
            AuthorizeAgent("powershell_com",a);
            Office.RequireScriptActive();
            turn.Resolve("powershell_com",a);
            var body=Wire.Dump(turn.ScriptInput(a));
            Log("powershell_com",a,"start");
            return body;
        }catch(Exception e){ScriptError(a,e);throw;}
    }
    public static void ScriptError(J a,Exception e)=>Log("powershell_com",a,"error",new{type=e.GetType().Name});
    public static object FinishScript(J a,J result){
        ValidateTurn();
        var response=new{slideId=a.I("slideId"),output=result["output"],current=Office.Selection()};
        turn!.Remember("powershell_com",a,response);
        Log("powershell_com",a,"ok");
        return response;
    }
    public static object Execute(string op,J a,bool inAgent){
        if(op=="powershell_com")throw new Exception("PowerShell 仅限全工具对话。");
        if(inAgent)usedTools.Add(op);
        string stepKey="";
        try{
            if(inAgent){
                ValidateTurn();
                AuthorizeAgent(op,a);
                if(op=="workbook_inspect"||op=="workbook_read")return turn!.Local(op,a);
                if(op=="data_read"){var value=turn!.Read(a);Log(op,a,"ok");return value;}
                op=turn!.Resolve(op,a);
            }
            stepKey=a.S("stepKey");
            if(stepKey.Length>100)throw new ArgumentException("步骤标识不得超过 100 字符。");
            string signature=stepKey.Length>0&&Trackable(op)?Signature(a):"";
            if(signature.Length>0&&completedSteps.TryGetValue(stepKey,out var receipt)){
                if(receipt.op!=op||receipt.signature!=signature)throw new ArgumentException("此步骤已用于其他目标或参数，请核对并使用新的标识。");
                if(ReceiptExists(receipt)){
                    if(inAgent)turn!.Remember(op,a,receipt.result);
                    Wire.Push("step",new{op,key=stepKey,state="ok",reused=true});
                    Log(op,a,"reused",new{stepKey});
                    return receipt.result;
                }
                completedSteps.Remove(stepKey);
            }
            var result=Run(op,a,inAgent);
            if(signature.Length>0)completedSteps[stepKey]=RecordStep(op,signature,a,result);
            if(inAgent){
                turn!.Remember(op,a,result);
                Wire.Push("step",new{op,key=stepKey,state="ok"});
            }
            if(op is not ("status" or "tools" or "logs"))Log(op,a,"ok");
            return result;
        }catch(Exception e){
            Exception cause=e.GetBaseException();
            if(inAgent)Wire.Push("step",new{op,key=stepKey,state="error"});
            Log(op,a,"error",new{type=cause.GetType().Name,code=$"0x{cause.HResult:X8}",phase=pending==null?"operation":"binding"});
            throw;
        }
    }
    static object Run(string op,J a,bool inAgent){
        switch(op){
            case "status":return Status();
            case "qa_revision_fault":
                if(QaRoot==null||inAgent)throw new InvalidOperationException("QA only.");
                qaFault=a.S("stage");
                if(qaFault is not ("before_reveal" or "after_reveal" or "cancel_hidden" or "anchor_dirty_flag" or "anchor_content_changed"))
                    throw new ArgumentException("Unknown QA fault stage.");
                return new {stage=qaFault};
            case "qa_probe_ole_handoff":
                if(QaRoot==null||inAgent||Office.BoundPath==null)
                    throw new InvalidOperationException("QA scope only.");
                string relative=Path.GetRelativePath(QaRoot,Office.BoundPath);
                if(Path.IsPathRooted(relative)||relative.Split(Path.DirectorySeparatorChar)[0]=="..")
                    throw new InvalidOperationException("QA scope only.");
                return Office.QaProbeOleHandoff(a.I("slideId"),a.I("id"));
            case "inspect_workbook":return ChartPackage.InspectLocal(a.S("path"));
            case "read_workbook":return ChartPackage.ReadLocal(a);
            case "preferences":
                if(a["profile"] is J changes){changes.Remove("templatePath");Profile.Store(changes);}
                if(a.ContainsKey("text")){Directory.CreateDirectory(Root);File.WriteAllText(Prefs,a.S("text"));}
                return Status();
            case "preferences_read":return Profile.Public();
            case "attach":case "new":case "open":case "reconnect":return Load(op,a);
            case "open_documents": return Office.OpenDocuments();
            case "connect_document": return Connect(a);
            case "cancel_selection": Office.CancelSelection();return new{cancelled=true};
            case "logs":return ExportLog(a.S("path"));
            case "tools":return Mcp.Catalog();
        }
        if(StyleOp(op,a) is { } styleResult)return styleResult;
        if(Office.BoundPath==null)throw new Exception("请先导入或新建演示文稿。");
        if(op=="selection_refs"&&!inAgent)return Office.SelectionReferences();
        if(op=="excel_edit_status"&&!inAgent)return OleEditing.WindowStatus();
        if(op=="excel_edit_finish"&&!inAgent)return OleEditing.Finish()??new OleEditing.State("unlinked",0,0,[]);
        if(op=="resolve_reference"&&!inAgent)return Office.RefreshReference(a);
        if(op=="locate_reference"&&!inAgent){
            var target=Office.RefreshReference(a);
            var ids=new JsonArray(target["shapes"]!.AsArray().Select(x=>x!["id"]!.DeepClone()).ToArray());
            return ids.Count==0?Office.Direct("slide_goto",new J{{"slideId",target.I("slideId")}})
                :Office.Direct("shape_select",new J{{"slideId",target.I("slideId")},{"ids",ids}});
        }
        if(Office.Original&&op is "save" or "export" or "slide_goto" or "shape_select")
            throw new IOException("当前原件只读。此操作需要工作副本。");
        if(op=="template_choose"&&!inAgent)return Templates.Choose(a.S("path"));
        if(op=="rewind")return Restore();
        if((Mcp.Ops.TryGetValue(op,out var capability)&&capability.write)||op=="picture_add")Office.RequireWritable();
        if(OpticalOp(op,a,inAgent) is { } opticalResult)return opticalResult;
        if(op=="style_remember"){
            var style=Wire.Obj(Office.Direct("style_extract",a));
            if(a["fields"] is JsonArray fields){
                var keep=fields.Select(n=>n!.GetValue<string>()).ToHashSet();
                foreach(var k in style.Select(k=>k.Key).ToList())if(!keep.Contains(k))style.Remove(k);
            }
            if(style.Count==0)throw new Exception("没有可保存的样式属性。");
            Profile.Store(new J{{"style",style}});return style;
        }
        if(op=="template_remember"){
            var available=Wire.Obj(Office.Direct("template_read",a))["layouts"]!.AsArray();
            if(!available.OfType<J>().Any(l=>l.I("design")==a.I("design")&&l.I("layout")==a.I("layout")))throw new Exception("没有此版式。");
            Profile.Store(new J{{"design",a.I("design")},{"layout",a.I("layout")},{"useLayout",true}});
            return Profile.Public();
        }

        if(op=="export")return Office.Export(a.S("path"));
        if(op=="save"){Office.RequireWritable();Office.Doc().Save();return new{path=Office.BoundPath};}
        bool write=Mcp.Ops.TryGetValue(op,out var spec)?spec.write:op is "picture_add" or "template_deck" or "delete_selected" or "delete_slide";
        if(write && !(op=="layout_transform"&&a.B("preview"))){
            if(op=="layout_align")Profile.Defaults(op,a);
            Office.CheckTarget(op,a);
            if(!inAgent||!agentSnapshot)SnapshotNow();
            if(inAgent)agentSnapshot=true;
        }
        return Office.Direct(op,a);
    }
    static Clarification? clarification;
    internal static object? ClarificationReply(J request){
        request.Remove("resolvedRefNo");
        string followup=request.S("clarificationId");
        if(followup!=""){
            if(clarification is not { } prior||followup!=prior.Id||prior.Binding!=Office.BindingId){
                clarification=null;
                return new{answer="上一次目标确认已失效，请重新发送完整指令。",clarification=true,tools=Array.Empty<string>()};
            }
            var (target,isBare,isNew)=Clarification.Parse(request.S("prompt"));
            if(!isNew){
                if(target is not int chosen||!prior.SameTarget(request,chosen))
                    return new{answer=prior.Question,clarification=true,clarificationId=prior.Id,tools=Array.Empty<string>()};
                request["resolvedRefNo"]=chosen;
                if(isBare)request["prompt"]=$"已确认只编辑 @{chosen}。请根据原始要求继续：{prior.Original}";
                clarification=null;
                return null;
            }
        }
        clarification=null;
        if(Clarify(request) is not string question)return null;
        if(request["references"]!.AsArray().OfType<J>().Where(r=>!r.B("missing")).Select(r=>r.I("refNo")).Distinct().Count()
            !=request["references"]!.AsArray().OfType<J>().Count(r=>!r.B("missing")))
            throw new ArgumentException("引用编号重复，请重新选择。");
        var current=new Clarification(request,Office.BindingId,question);
        clarification=current;
        return new{answer=question,clarification=true,clarificationId=current.Id,tools=Array.Empty<string>()};
    }
    internal static string? Clarify(J request){
        string ask=request.S("prompt");
        if(request["references"] is not JsonArray {Count:>1} refs)return null;
        const string point=@"(?:这(?:个|一块|处|里)|那(?:个|一块|处|里)|刚才那)";
        const string edit=@"(?:改|编辑|调|移动|替换|删除)";
        bool deictic=System.Text.RegularExpressions.Regex.IsMatch(ask,$@"{point}[^。！？]*{edit}|{edit}[^。！？]*{point}");
        if(!deictic)return null;
        bool picked=System.Text.RegularExpressions.Regex.IsMatch(ask,@"(?:用户补充的目标\s*·|请改|要改|把|将|更新|修改|编辑|移动|删除|套到|应用到)\s*@\d+(?!\d)");
        if(picked||System.Text.RegularExpressions.Regex.IsMatch(ask,@"全部|每个|两处都|(?:把|将|改|修改)\s*第\s*\d+\s*页"))return null;
        var numbers=System.Text.RegularExpressions.Regex.Matches(ask,@"@(\d+)")
            .Select(m=>m.Groups[1].Value).Distinct().ToHashSet();
        bool competing=refs.OfType<J>().Count(r=>numbers.Contains(r.I("refNo").ToString()))>1;
        if(!competing&&(request["pinned"]?["shapes"] is JsonArray {Count:1}||numbers.Count==1))return null;
        var choices=refs.OfType<J>().Take(8).Select(r=>{
            string names=r["shapes"] is JsonArray {Count:>0} shapes
                ?string.Join("、",shapes.OfType<J>().Select(x=>x.S("name","对象 "+x.I("id")))):"整页";
            return $"@{r.I("refNo")} 第 {r.I("slideIndex")} 页的 {names}";
        });
        return $"你要修改哪一处？{string.Join("，",choices)}。回复对应的 @编号即可。";
    }
    public static Agent.Input StartChat(J a){
        if(Office.BoundPath==null)throw new Exception("请先导入或新建演示文稿。");
        if(Agent.Find()==null)throw new Exception("没有找到 Claude Code。请安装并登录后重新打开应用。");
        agentSnapshot=false;usedTools.Clear();
        var mode=ChooseMode(a);
        bool allow=mode!=PermissionMode.ReadOnly;
        var modelHistory=history.Select(t=>new{t.ask,t.answer,t.tools,t.labels,t.actions});
        var conversation=new Conversation(a,Office.Selection(),modelHistory);
        var context=WithStyleProfile(Wire.Dump(conversation.context));
        if(allow){
            Office.RequireWritable();
            SnapshotNow();
            agentSnapshot=true;
        }
        turn=conversation;
        turnId=Guid.NewGuid().ToString("N");
        turnBinding=Office.BindingId;
        gate.BeginTurn(mode,turnBinding,turnId);
        Log("chat",a,"start",new{mode=ModeName(mode)});
        return new(Office.Original?Path.GetTempPath():folder,a.S("prompt"),context,File.Exists(Prefs)?File.ReadAllText(Prefs):"",mode,gate);
    }
    public static object EndChat(string ask,string answer,Exception? error){
        if(error==null||agentSnapshot){
            if(!agentSnapshot)undo.Push(new("",0,history.Count));
            history.Add(new(ask,error?.Message??answer,usedTools.ToArray(),turn!.labels,turn.actions,turn.labelsEn,error!=null));
        }
        foreach(var gone in gate.EndTurn())Wire.Push("permission_cancel",new{id=gone});
        Log("chat",new J(),error==null?"ok":"error");
        var reply=new{answer,undo=Count,references=turn?.Refresh(),tools=usedTools.ToArray(),path=Office.BoundPath,bindingId=Office.BindingId,changed=turn?.initialPath!=Office.BoundPath};
        turn=null;turnId=turnBinding=null;return reply;
    }
}
