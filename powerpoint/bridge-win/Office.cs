using System.Runtime.InteropServices;
using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal static class Office
{
    [DllImport("oleaut32.dll", PreserveSig=false)]
    static extern void GetActiveObject(ref Guid clsid, IntPtr reserved, [MarshalAs(UnmanagedType.IUnknown)]out object result);
    static object? powerPoint;
    sealed record FixedDocument(object? App,object Document,object Window,string Path,string Id,bool Original);
    static FixedDocument? fixedTarget;
    static bool lost;
    static object? pendingDocument,pendingWindow,pendingApp;
    static string? pendingPath;
    static readonly Dictionary<string,(object app,object doc,object window,string path)> candidates=new();
    public static string? BoundPath=>fixedTarget?.Path;
    public static string? BindingId=>fixedTarget?.Id;
    public static bool Original=>fixedTarget?.Original==true;
    public static bool BindingLost=>lost;
    public static bool CanRecover(string path)=>pendingDocument!=null&&pendingPath==path;

    static bool Same(object? a,object? b){
        if(a==null||b==null)return false;
        if(ReferenceEquals(a,b))return true;
        if(!OperatingSystem.IsWindows()||!Marshal.IsComObject(a)||!Marshal.IsComObject(b))return false;
        var first=Marshal.GetIUnknownForObject(a);
        try{
            var second=Marshal.GetIUnknownForObject(b);
            try{return first==second;}
            finally{Marshal.Release(second);}
        }finally{Marshal.Release(first);}
    }
    static bool Contains(dynamic collection,object target){
        for(int i=1;i<=(int)collection.Count;i++)if(Same((object)collection[i],target))return true;
        return false;
    }
    static void Validate(FixedDocument target){
        dynamic d=target.Document;
        if(target.App!=null&&!Contains(((dynamic)target.App).Presentations,target.Document))
            throw new BindingLostException();
        if(!Contains(d.Windows,target.Window)||!string.Equals((string)d.FullName,target.Path,StringComparison.OrdinalIgnoreCase))
            throw new BindingLostException();
    }
    internal sealed class BindingLostException():IOException("固定的文稿或窗口已关闭或更换。请重新选择文稿。");
    internal static dynamic Window(object doc)=>fixedTarget!=null&&Same(doc,fixedTarget.Document)
        ?fixedTarget.Window:((dynamic)doc).Windows[1];
    public static object OpenDocuments(){
        candidates.Clear();
        object app=App();
        dynamic presentations=((dynamic)app).Presentations;
        var list=new List<object>();
        for(int i=1;i<=(int)presentations.Count;i++){
            dynamic doc=presentations[i];
            for(int w=1;w<=(int)doc.Windows.Count;w++){
                object window=doc.Windows[w];
                string key=Guid.NewGuid().ToString("N"),path=(string)doc.FullName;
                candidates[key]=(app,(object)doc,window,path);
                list.Add(new{key,name=(string)doc.Name,path,window=w});
            }
        }
        return list;
    }
    public static Binding Connect(string key){
        if(!candidates.TryGetValue(key,out var pick))throw new ArgumentException("请重新选择已打开的文稿。");
        candidates.Clear();
        return Bind(pick.doc,pick.path,pick.app,pick.window,true);
    }
    public static void CancelSelection()=>candidates.Clear();
    public static void RequireWritable(){
        dynamic doc=Doc();
        if(Original||(int)doc.ReadOnly!=0)throw new IOException("当前文稿为只读连接。请先复制工作副本。");
    }
    public static void RequireScriptActive(){
        RequireWritable();
#if DEBUG
        if(TestDocument!=null)return;
#endif
        if(!Same((object)Doc(),(object)Doc(false)))throw new IOException("PowerShell 需要前台是已固定的工作副本。请切回副本后再执行。");
    }
    internal static object BoundDocument()=>Doc();

    public static dynamic App(bool start=false)
    {
        if(!OperatingSystem.IsWindows())throw new PlatformNotSupportedException("请在 Windows 上运行桌面版 PowerPoint。");
        if(powerPoint!=null){try{_=((dynamic)powerPoint).Version;return powerPoint;}catch(COMException e) when(e.HResult is unchecked((int)0x80010108) or unchecked((int)0x800706BA)){powerPoint=null;}}
        var type=Type.GetTypeFromProgID("PowerPoint.Application")??throw new Exception("找不到 Microsoft PowerPoint，请安装桌面版 Office。");
        var guid=type.GUID;
        try{GetActiveObject(ref guid,IntPtr.Zero,out var app);powerPoint=app;}
        catch(COMException) when(start){powerPoint=Activator.CreateInstance(type)!;((dynamic)powerPoint).Visible=-1;}
        return powerPoint!;
    }
#if DEBUG
    internal static object? TestDocument;
#endif
    public static dynamic Doc(bool check=true)
    {
        if(check&&fixedTarget!=null){
            if(lost)throw new BindingLostException();
            try{Validate(fixedTarget);}
            catch(BindingLostException){lost=true;throw;}
            catch(COMException e) when(e.HResult is unchecked((int)0x80010108) or unchecked((int)0x800706BA)){
                lost=true;
                throw new BindingLostException();
            }
            return fixedTarget.Document;
        }
#if DEBUG
        if(TestDocument!=null)return TestDocument;
#endif
        dynamic app=App();
        if(app.Presentations.Count<1)throw new Exception("请先打开演示文稿。");
        return app.ActivePresentation;
    }
    static dynamic Current(dynamic doc,J a,object? window=null)
    {
        if(a.I("slideId")>0)return doc.Slides.FindBySlideID(a.I("slideId"));
        if(a.I("slideIndex")>0)return doc.Slides[a.I("slideIndex")];
        if((int)doc.Slides.Count==0)throw new Exception("当前文稿没有幻灯片，请先新增一页。");
        dynamic win=window??Window((object)doc);
        try{return doc.Slides.FindBySlideID(win.View.Slide.SlideID);}
        catch(COMException){return win.Selection.SlideRange[1];}
    }
    static List<object> Targets(object d,object s,J args,object? window=null)
    {
        dynamic slide=s,doc=d;
        var list=new List<object>();
        if(args["ids"] is JsonArray ids){
            var byId=new Dictionary<int,object>();
            for(int i=1;i<=(int)slide.Shapes.Count;i++){dynamic sh=slide.Shapes[i];byId[(int)sh.Id]=sh;}
            foreach(var n in ids){
                int id=n!.GetValue<int>();
                if(!byId.TryGetValue(id,out var item))throw new Exception($"找不到对象 #{id}，请重新选取。");
                if(!list.Contains(item))list.Add(item);
            }
        }else{
            dynamic win=window??Window(d);
            dynamic sel=win.Selection;
            if(((int)sel.Type is 2 or 3) && (int)win.View.Slide.SlideID==(int)slide.SlideID){
                dynamic sr=sel.ShapeRange;
                for(int i=1;i<=(int)sr.Count;i++)list.Add(sr[i]);
            }
        }
        return list;
    }
    static string Short(string t,int n=90)=>t.Length<=n?t:t[..n]+"…";
    static string TextOf(object shape)
    {
        dynamic sh=shape;
        try{if(sh.HasTextFrame!=0&&sh.TextFrame.HasText!=0)return (string)sh.TextFrame.TextRange.Text;}catch(COMException){}
        return "";
    }
    static object Describe(object shape,bool full)
    {
        dynamic sh=shape;int ty=(int)sh.Type;
        string kind=ty switch{3=>"图表",6=>"组合",7=>"嵌入对象",10=>"链接对象",11 or 13=>"图片",17=>"文本",19=>"表格",14=>"占位符",_=>"形状"};
        var detail=new J();
        try{
            if(sh.HasChart!=0){
                kind="图表";
                // Enumerating shapes must never activate the embedded chart engine.
                if(full)detail["dataTool"]="chart_read";
            }
            else if(ty==7 && ((string)sh.OLEFormat.ProgID).StartsWith("Excel.Sheet",StringComparison.OrdinalIgnoreCase))kind="Excel 表";
            else if(sh.HasTable!=0){
                kind="表格";
                if(full){
                    dynamic t=sh.Table;var grid=new JsonArray();
                    for(int i=1;i<=Math.Min(100,(int)t.Rows.Count);i++){
                        var row=new JsonArray();for(int j=1;j<=Math.Min(40,(int)t.Columns.Count);j++)row.Add(TextOf((object)t.Cell(i,j).Shape));grid.Add(row);
                    }
                    detail["rows"]=grid;
                }
            }
        }catch(COMException){}
        string? altText=null;
        if(full)try{altText=Short((string)sh.AlternativeText??"",1000);}catch(COMException){}
        return new{id=(int)sh.Id,name=(string)sh.Name,kind,altText,x=(float)sh.Left,y=(float)sh.Top,w=(float)sh.Width,h=(float)sh.Height,text=Short(TextOf(shape),full?8000:80),detail};
    }
    internal static object SlideInfo(object s)
    {
        dynamic slide=s;
        string title="";
        if(slide.Shapes.HasTitle!=0)title=TextOf((object)slide.Shapes.Title);
        for(int j=1;j<=(int)slide.Shapes.Count&&title.Length==0;j++)title=TextOf((object)slide.Shapes[j]);
        return new {slideId=(int)slide.SlideID,slideIndex=(int)slide.SlideIndex,title=Short(title),count=(int)slide.Shapes.Count};
    }
    internal static int SlideIdAt(int index) => (int)((dynamic)Doc()).Slides[index].SlideID;

    internal static bool IsCurrentPage(int slideId)
    {
        object doc = Doc();
        if (fixedTarget?.App is { } app)
        {
            dynamic active = app;
            if (!Same(doc, (object)active.ActivePresentation) || !Same(fixedTarget.Window, (object)active.ActiveWindow)) return false;
        }
        return (int)Current((dynamic)doc, new J()).SlideID == slideId;
    }

    internal static bool HighlightChanges(int slideId, IReadOnlyList<Move> moves)
    {
        try
        {
            if (!IsCurrentPage(slideId)) return false;
            object doc = Doc();
            dynamic slide = Current((dynamic)doc, new J{{"slideId",slideId}});
            var ids = moves.Select(m => m.Id).ToHashSet();
            var indices = new List<object>(ids.Count);
            for (int i = 1; i <= (int)slide.Shapes.Count; i++)
                if (ids.Contains((int)slide.Shapes[i].Id)) indices.Add(i);
            if (indices.Count != ids.Count) return false;
            slide.Shapes.Range(indices.ToArray()).Select();
            return true;
        }
        catch(Exception e) when (e is COMException or IOException or InvalidOperationException) { return false; }
    }

    public static object Selection()=>SelectionOf((object)Doc());
    public static object SelectionReferences(){
        object doc=Doc();
        var current=SelectionOf(doc);
        dynamic sel=Window(doc).Selection;
        if((int)sel.Type!=1)return new{current,targets=new[]{current}};
        dynamic range=sel.SlideRange;
        var targets=new List<object>();
        for(int i=1;i<=(int)range.Count;i++){
            dynamic s=range[i];
            targets.Add(new{slideId=(int)s.SlideID,slideIndex=(int)s.SlideIndex,shapes=Array.Empty<object>()});
        }
        return new{current,targets};
    }
    public static J RefreshReference(J item){
        int number=item.I("refNo"),id=item.I("slideId");
        if(id<=0)throw new ArgumentException("引用缺少 slideId。");
        object doc=Doc();
        try{
            dynamic slide=((dynamic)doc).Slides.FindBySlideID(id);
            var ids=new JsonArray((item["shapes"] as JsonArray??new()).Select(s=>s!["id"]!.DeepClone()).ToArray());
            var selected=Targets(doc,(object)slide,new J{{"ids",ids}});
            return Wire.Obj(new{refNo=number,slideId=id,slideIndex=(int)slide.SlideIndex,shapes=selected.Select(o=>Describe(o,false)).ToArray()});
        }catch(Exception e){
            throw new ArgumentException($"引用 @{number} 的页面或对象不可用。请检查工作副本，移除失效引用后重新选择。"+e.Message,e);
        }
    }
    public static J ScriptTarget(J args){
        object doc=Doc();dynamic slide=Current((dynamic)doc,args);
        var selected=Targets(doc,(object)slide,args);
        return Wire.Obj(new{slideId=(int)slide.SlideID,ids=selected.Select(o=>(int)((dynamic)o).Id).ToArray()});
    }
    internal static object SelectionOf(object document,object? window=null){
        dynamic d=document;dynamic s=Current(d,new J(),window);
        var selected=Targets(document,(object)s,new J(),window);
        // Window discovery belongs exclusively to the native Win32 shell.
        return new {name=(string)d.Name,slideId=(int)s.SlideID,slideIndex=(int)s.SlideIndex,total=(int)d.Slides.Count,
          width=(float)d.PageSetup.SlideWidth,height=(float)d.PageSetup.SlideHeight,shapes=selected.Select(o=>Describe(o,false)).ToArray()};
    }
    public static object Overview()=>OverviewOf((object)Doc());
    internal static object OverviewOf(object document)
    {
        dynamic d=document;var slides=new List<object>();
        for(int i=1;i<=(int)d.Slides.Count;i++)slides.Add(SlideInfo((object)d.Slides[i]));
        return new {name=(string)d.Name,width=(float)d.PageSetup.SlideWidth,height=(float)d.PageSetup.SlideHeight,slides};
    }
    public sealed record Binding(object overview,object selection);
    internal static Binding Bind(object document,string dest,object? app=null,object? window=null,bool original=false,string? id=null)
    {
        dynamic d=document;
        var next=new FixedDocument(app,document,window??(object)d.Windows[1],dest,id??Guid.NewGuid().ToString("N"),original);
        Validate(next);
        if(!original&&(int)d.ReadOnly!=0)throw new IOException("工作副本只读，请检查受保护视图。");
        var result=new Binding(OverviewOf(document),SelectionOf(document,next.Window));
        Validate(next);
        fixedTarget=next;
        lost=false;
        pendingDocument=pendingWindow=pendingApp=null;
        pendingPath=null;
        return result;
    }
    internal static void CloseQaWindows(string root){
        if(powerPoint==null)return;
        dynamic app=powerPoint;
        string prefix=Path.GetFullPath(root)+Path.DirectorySeparatorChar;
        try{
            var matches=new List<(object doc,string path)>();
            for(int i=1;i<=(int)app.Presentations.Count;i++){
                dynamic candidate=app.Presentations[i];
                string path=(string)candidate.FullName;
                if(Path.IsPathFullyQualified(path)&&Path.GetFullPath(path).StartsWith(prefix,StringComparison.OrdinalIgnoreCase))
                    matches.Add(((object)candidate,path));
            }
            foreach(var item in matches){
                try{CloseCandidate(app,item.doc,item.path);}
                catch(Exception e){Session.Phase("qa_cleanup_failed",0,new{code=$"0x{e.HResult:X8}",file=Path.GetFileName(item.path)});}
            }
        }catch(COMException e){Session.Phase("qa_cleanup_failed",0,new{code=$"0x{e.HResult:X8}"});}
    }
    public static Binding Load(string op,string path,string dest)
    {
        if(op=="reconnect"){
            if(CanRecover(dest))return Bind(pendingDocument!,dest,pendingApp,pendingWindow);
            if(BoundPath!=dest)throw new IOException("没有可重试的文稿实例，请从文件菜单重新选择。");
            try{
                object doc=Doc();
                return new Binding(OverviewOf(doc),SelectionOf(doc));
            }catch(BindingLostException) when(fixedTarget is {Original:false} previous){
                return ReopenCopy(previous);
            }
        }
        if(op=="open"&&(!File.Exists(path)||!path.EndsWith(".pptx",StringComparison.OrdinalIgnoreCase)))throw new ArgumentException("请选择有效的 .pptx 文件。");
        if(Session.QaRoot!=null&&fixedTarget is {Original:false,App:not null} current&&op is "open" or "attach"){
            _=Doc();
            dynamic old=current.Document;
            if((int)old.Saved!=-1)old.Save();
            if(op=="attach"){
                old.SaveCopyAs(dest,24);
                return OpenAndReplace(current,dest,0,0,_=>{},Program.ChatToken);
            }
            return ReplaceFromFile(path,dest);
        }
        object app=App(true);
        dynamic presentations=((dynamic)app).Presentations;
        dynamic opened;
        if(op=="new"){
            opened=presentations.Add(-1);
            try{
                opened.Slides.Add(1,12);
                opened.SaveAs(dest,24);
            }catch{
                if(Session.QaRoot!=null)try{opened.Saved=-1;opened.Close();}catch(COMException){}
                throw;
            }
        }else{
            if(op=="attach"){
                dynamic source=Doc(false);
                if(!((string)source.Name).EndsWith(".pptx",StringComparison.OrdinalIgnoreCase))throw new Exception("请先将演示文稿另存为 .pptx。");
                source.SaveCopyAs(dest,24);
            }else{
                File.Copy(path,dest);
                File.SetAttributes(dest,FileAttributes.Normal);
            }
            opened=presentations.Open(dest,0,0,-1);
        }
        pendingPath=dest;
        pendingDocument=opened;
        pendingApp=app;
        pendingWindow=opened.Windows[1];
        if(opened.Slides.Count==0)opened.Slides.Add(1,12);
        return Bind((object)opened,dest,app,pendingWindow);
    }
    static Binding ReopenCopy(FixedDocument previous){
        if(!File.Exists(previous.Path))throw new IOException("工作副本文件已不存在。请从文件菜单重新打开或导入文稿。");
        object application=previous.App??(object)App(true);
        dynamic app=application;
        bool alreadyOpen;
        try{alreadyOpen=ContainsPath(app,previous.Path);}
        catch(COMException e) when(e.HResult is unchecked((int)0x80010108) or unchecked((int)0x800706BA)){
            app=application=App(true);
            alreadyOpen=ContainsPath(app,previous.Path);
        }
        if(alreadyOpen)throw new IOException("工作副本已在其他窗口打开。请关闭该窗口后重试，或从文件菜单重新选择文稿。");
        object document=app.Presentations.Open(previous.Path,0,0,-1);
        try{return Bind(document,previous.Path,application);}
        catch{CloseCandidate(app,document,previous.Path);throw;}
    }

    internal static Binding RestoreRevision(string source,string destination,int preferredPage){
        return ReplaceFromFile(source,destination,preferredPage);
    }

    static Binding ReplaceFromFile(string source,string destination,int preferredPage=0){
        var previous=fixedTarget??throw new BindingLostException();
        _=Doc();
        if(previous.Original)throw new IOException("只读原件不能替换。");
        dynamic old=previous.Document;
        if((int)old.Saved!=-1)old.Save();
        File.Copy(source,destination);
        File.SetAttributes(destination,FileAttributes.Normal);
        return OpenAndReplace(previous,destination,preferredPage,0,_=>{},Program.ChatToken);
    }

    sealed record ViewState(int Page,int[] Shapes);
    static ViewState CaptureView(FixedDocument current){
        var view=Wire.Obj(SelectionOf(current.Document,current.Window));
        var ids=view["shapes"]?.AsArray().OfType<J>().Select(j=>j.I("id")).ToArray()??[];
        return new(view.I("slideId"),ids);
    }
    static bool HasPage(dynamic doc,int id){
        if(id<=0)return false;
        for(int i=1;i<=(int)doc.Slides.Count;i++)if((int)doc.Slides[i].SlideID==id)return true;
        return false;
    }
    static void ApplyView(object document,object window,ViewState view,int fallbackPage,int fallbackShape){
        dynamic doc=document,win=window;
        bool priorPage=HasPage(doc,view.Page);
        int page=priorPage?view.Page:fallbackPage;
        if(!HasPage(doc,page))page=(int)doc.Slides[1].SlideID;
        dynamic target=doc.Slides.FindBySlideID(page);
        win.View.GotoSlide((int)target.SlideIndex);
        var ids=priorPage&&view.Shapes.Length>0?view.Shapes:page==fallbackPage&&fallbackShape>0?[fallbackShape]:[];
        var selected=ids.ToHashSet();
        bool replace=true;
        for(int i=1;i<=(int)target.Shapes.Count;i++){
            dynamic shape=target.Shapes[i];
            if(!selected.Contains((int)shape.Id))continue;
            try{shape.Select(replace?-1:0);replace=false;}
            catch(COMException){}
        }
    }

    static bool ContainsPath(dynamic app,string path){
        for(int i=1;i<=(int)app.Presentations.Count;i++){
            dynamic candidate=app.Presentations[i];
            if(string.Equals((string)candidate.FullName,path,StringComparison.OrdinalIgnoreCase))return true;
        }
        return false;
    }

    static void CloseCandidate(dynamic app,object document,string path){
        if(!ContainsPath(app,path))return;
        if(!Contains(app.Presentations,document))throw new IOException("候选实例已被替换，未自动关闭。");
        dynamic doc=document;
        if(!string.Equals((string)doc.FullName,path,StringComparison.OrdinalIgnoreCase))
            throw new IOException("候选实例的路径已变更，未自动关闭。");
        doc.Saved=-1;
        doc.Close();
        if(ContainsPath(app,path))throw new IOException("候选实例仍打开。");
    }

    static Binding OpenAndReplace(FixedDocument previous,string file,int page,int fallbackShape,
        Action<object> verify,CancellationToken token,RevisionContent? anchorBaseline=null,int anchorSource=0,bool continueTurn=false){
        dynamic app=previous.App??App(),old=previous.Document;
        object? hidden=null;
        object? outsideWindow=null;
        string? failureStage=null;
        bool published=false,oldRetired=false;
        string stage="open_hidden_revision";
        void Stage(string name,object? detail=null){
            stage=name;
            Session.Phase(name,page,detail);
        }
        void VerifyPrevious(){
            Validate(previous);
            if((int)old.Windows.Count!=1)
                throw new IOException("锚定文稿存在多个编辑窗口。请关闭多开的视图后重试。");
        }
        try{
            VerifyPrevious();
            var view=CaptureView(previous);
            try{
                if(!Same((object)app.ActivePresentation,previous.Document))
                    outsideWindow=app.ActiveWindow;
            }catch(COMException){}
            Stage("open_hidden_revision");
            token.ThrowIfCancellationRequested();
            hidden=RevisionJobs.Retry<object>(()=>app.Presentations.Open(file,0,0,0),token);
            dynamic candidate=hidden;
            int hiddenCount=(int)candidate.Windows.Count;
            Stage("hidden_open_result",new{previousWindows=(int)old.Windows.Count,candidateWindows=hiddenCount});
            if(hiddenCount!=0)
                throw new IOException("Office 未以无窗口方式打开候选稿，已停止。");
            Stage("verify_hidden_objects",new{previousWindows=1,candidateWindows=0});
            verify(hidden);
            Session.CheckRevisionTestFault("cancel_hidden");
            token.ThrowIfCancellationRequested();
            Stage("verify_anchor_before_retire");
            VerifyPrevious();
            if(anchorBaseline==null){
                if((int)old.Saved!=-1)
                    throw new IOException("锚定副本在验证期间发生编辑。请重试，现有改动已保留。");
            }else{
                ApplyAnchorQaChange(previous,page);
                CheckAnchorContent(previous,anchorBaseline,page,anchorSource,Stage,token);
            }
            Binding result=RevisionHandoff.Commit<Binding>(() => {
                token.ThrowIfCancellationRequested();
                Stage("retire_previous");
                old.Close();
                oldRetired=true;
            },() => ContainsPath(app,previous.Path),()=>{
                Stage("reveal_verified_revision",new{previousWindows=0,candidateWindows=0});
                Session.CheckRevisionTestFault("before_reveal");
                token.ThrowIfCancellationRequested();
                object window=candidate.NewWindow();
                Stage("verify_visible_revision",new{previousWindows=0,candidateWindows=(int)candidate.Windows.Count});
                Session.CheckRevisionTestFault("after_reveal");
                token.ThrowIfCancellationRequested();
                if((int)candidate.Windows.Count!=1)throw new IOException("候选稿未取得唯一的编辑窗口。");
                ApplyView(hidden,window,view,page,fallbackShape);
                var binding=Bind(hidden,file,(object)app,window);
                published=true;
                return binding;
            },()=>{
                failureStage=stage;
                CloseCandidate(app,hidden,file);
            },()=>{
                Stage("recover_previous",new{path=Path.GetFileName(previous.Path)});
                object recovered=app.Presentations.Open(previous.Path,0,0,-1);
                object win=((dynamic)recovered).Windows[1];
                ApplyView(recovered,win,view,page,0);
                Bind(recovered,previous.Path,(object)app,win,id:previous.Id);
                Stage("recovered_previous");
            });
            if(continueTurn && !previous.Original && !Original && BindingId is { } successor)
                Session.ContinueOnRevision(previous.Id,successor);
            if(outsideWindow!=null)try{
                if(Contains(app.Windows,outsideWindow))((dynamic)outsideWindow).Activate();
            }catch(COMException){}
            Stage("verified_shape");
            Wire.Push("revision",new{name=Path.GetFileName(file),slideId=page,id=fallbackShape});
            return result;
        }catch(Exception e){
            var failed=e.Data["revisionStage"] as string??failureStage??stage;
            if(!published&&hidden!=null){
                try{CloseCandidate(app,hidden,file);}
                catch(COMException close){Session.Phase("candidate_cleanup_failed",page,new{code=$"0x{close.HResult:X8}"});}
                catch(IOException close){Session.Phase("candidate_cleanup_failed",page,new{code=$"0x{close.HResult:X8}"});}
            }
            if(!published)try{File.Delete(file);}catch(IOException){}
            Session.Phase("revision_failed",page,new{atStage=failed,code=$"0x{e.GetBaseException().HResult:X8}",
                previousRetired=oldRetired,published});
            if(e is OperationCanceledException or BindingLostException)throw;
            throw new RevisionException(failed,e);
        }
    }

    static void CheckAnchorContent(FixedDocument previous,RevisionContent baseline,int page,int source,
        Action<string,object?> stage,CancellationToken token)
    {
        dynamic anchor=previous.Document;
        int before=(int)anchor.Saved;
        // The old document stays visible and bound. A probe is a separate
        // file and never overwrites a predecessor or a verified candidate.
        string probe=Path.Combine(Path.GetTempPath(),"pptlive-anchor-"+Guid.NewGuid().ToString("N")+".pptx");
        stage("snapshot_anchor_before_retire",new{saved=before});
        var window=OleEditing.WindowStatus();
        if(window.anchorInputEnabled==false||window.editOwned)
            throw new IOException("锚定窗口正在处理 Office 编辑。请退出编辑后再试。");
        var latest=RevisionJobs.Retry(()=>{
            try{
                anchor.SaveCopyAs(probe,24);
                return RevisionContent.Read(probe,page,source,OleEditing.Position(OleShape(page,source)));
            }finally{if(File.Exists(probe))File.Delete(probe);}
        },token);
        Validate(previous);
        if((int)anchor.Windows.Count!=1)
            throw new IOException("锚定文稿存在多个编辑窗口。请关闭多开的视图后重试。");
        var delta=baseline.Compare(latest);
        stage("verify_anchor_content",new{savedBefore=before,savedAfter=(int)anchor.Saved,
            changedCount=delta.changedParts.Length,changedParts=delta.changedParts.Take(12),
            bookkeepingParts=delta.bookkeepingParts.Take(12),
            slideChangeCount=delta.slideChanges.Length,
            slideChanges=delta.slideChanges.OrderBy(f=>f.allowed).Take(40)});
        if(delta.changedParts.Length>0)
            throw new IOException("锚定副本的内容在验证期间发生变化。现有改动已保留，请核对后重试。");
    }

    static void ApplyAnchorQaChange(FixedDocument target,int page)
    {
        dynamic anchor=target.Document;
        if(Session.TakeRevisionTestFault("anchor_dirty_flag")){
            anchor.Saved=0;
            Session.Phase("qa_anchor_dirty_flag",page);
        }
        if(Session.TakeRevisionTestFault("anchor_content_changed")){
            dynamic marker=anchor.Slides[1].Shapes.AddTextbox(1,12f,12f,150f,20f);
            marker.TextFrame.TextRange.Text="QA concurrent change";
            anchor.Save();
            Session.Phase("qa_anchor_content_changed",page,new{saved=(int)anchor.Saved});
        }
    }

    public static int SaveSnapshot(string path)=>SaveSnapshotOf((object)Doc(),path);
    internal static int SaveSnapshotOf(object document,string path){
        dynamic d=document;
        int page=(int)Current(d,new J()).SlideID;
        d.SaveCopyAs(path,24);
        return page;
    }
    internal static ChartPackage.Data ReadChart(object document,int page,int id,int? sourceId=null)
        =>InDocumentPackage(document,file=>ChartPackage.Read(file,page,id,sourceId));
    internal static object OleShape(int page,int id){
        object doc=Doc();dynamic slide=Current((dynamic)doc,new J{{"slideId",page}});
        var found=Targets(doc,(object)slide,new J{{"ids",new JsonArray(id)}}).Single();
        if((int)((dynamic)found).Type!=7)throw new ArgumentException("当前对象不是嵌入式 Excel 工作表。");
        return found;
    }
    internal static OleEditing.State ExcelState(int page,int source){
        object doc=Doc();dynamic slide=Current((dynamic)doc,new J{{"slideId",page}});
        var charts=new List<int>();
        for(int i=1;i<=(int)slide.Shapes.Count;i++){
            dynamic sh=slide.Shapes[i];
            if((int)sh.HasChart!=0&&int.TryParse((string)sh.Tags.Item("PPT_LIVE_XL_SOURCE"),out int id)&&id==source)
                charts.Add((int)sh.Id);
        }
        return InDocumentPackage(doc,file=>{
            var ole=ChartPackage.ReadOle(file,page,source);
            bool changed=charts.Any(id=>{
                try{
                    var chart=ChartPackage.Read(file,page,id);
                    return !ChartPackage.SameCells(ChartPackage.ChartSourceRows(ole.rows,chart.rows[0]),chart.rows);
                }catch(InvalidDataException){return true;}catch(ArgumentException){return true;}
            });
            return new OleEditing.State(charts.Count==0?"unlinked":changed?"pending":"synced",page,source,charts.ToArray());
        });
    }
    internal static void RestoreOlePresentation(int page,int id,OleEditing.Frame layout,ChartPackage.OleData expected){
        if(Original)return;
        RevisePackage(page,(file,_)=>{
            var source=ChartPackage.ReadOle(file,page,id);
            ChartPackage.CheckOle(ExcelGrid.FromRows(expected.rows,expected.numberFormats),source,formats:true);
            ChartPackage.RefreshOlePreview(file,page,id,layout);
            return source;
        },d=>d.id,7,(probe,d)=>{
            ChartPackage.CheckOle(ExcelGrid.FromRows(expected.rows,expected.numberFormats),ChartPackage.ReadOle(probe,page,id),formats:true);
            if(!OleEditing.SameFrame(layout,ChartPackage.ReadOleFrame(probe,page,id)))
                throw new IOException("PowerPoint 重存后未保留源表的位置和尺寸。");
        },anchorSource:id);
    }

    internal static object QaProbeOleHandoff(int page,int id){
        var layout=OleEditing.Position(OleShape(page,id));
        RestoreOlePresentation(page,id,layout,ReadOle(page,id,snapshot:true));
        return ExcelState(page,id);
    }

    static T InDocumentPackage<T>(object document,Func<string,T> read,bool snapshot=false){
        dynamic d=document;
        string path=(string)d.FullName;
        if(!snapshot&&(int)d.Saved==-1&&path.EndsWith(".pptx",StringComparison.OrdinalIgnoreCase)&&File.Exists(path))
            return read(path);
        string copy=Path.Combine(Path.GetTempPath(),"pptlive-read-"+Guid.NewGuid().ToString("N")+".pptx");
        try{d.SaveCopyAs(copy,24);return read(copy);}
        finally{if(File.Exists(copy))File.Delete(copy);}
    }
    internal static ChartPackage.OleData ReadOle(int page,int id,bool snapshot=false)
        =>InDocumentPackage((object)Doc(),file=>ChartPackage.ReadOle(file,page,id),snapshot);

    internal sealed class RevisionException(string stage,Exception cause)
        :IOException($"{stage} (0x{cause.GetBaseException().HResult:X8}) · {cause.Message}",cause)
    {
        public string Stage=>stage;
    }

    static T RevisePackage<T>(int page,Func<string,Action<string>,T> write,Func<T,int> shapeId,int expectedType,
        Action<string,T>? verifySaved=null,Action<object,T>? verifyNative=null,int anchorSource=0){
        RequireWritable();
        var previous=fixedTarget!;
        var token=Program.ChatToken;
        string file=Path.Combine(Path.GetDirectoryName(previous.Path)!,Session.ManagedName("Revision-Live")+"-"+Guid.NewGuid().ToString("N")[..10]+".pptx");
        dynamic original=previous.Document;
        string stage="save_anchor";
        T result;
        RevisionContent? anchorBaseline=null;
        void Stage(string next){stage=next;Session.Phase(next,page);}
        try{
            Validate(previous);
            if((int)original.Saved!=-1)original.Save();
            result=RevisionJobs.Retry(()=>{
                if(File.Exists(file))File.Delete(file);
                Stage("save_copy");
                var anchorFrame=anchorSource>0?OleEditing.Position(OleShape(page,anchorSource)):null;
                original.SaveCopyAs(file,24);
                token.ThrowIfCancellationRequested();
                if(anchorSource>0){
                    Stage("capture_anchor_content");
                    anchorBaseline=RevisionContent.Read(file,page,anchorSource,anchorFrame);
                }
                Stage("write_package");
                return write(file,Stage);
            },token,(attempt,error)=>Session.Phase("retry_occupied",page,new{stage,attempt,code=$"0x{error:X8}"}));
        }catch(Exception e){
            Session.Phase("package_failed",page,new{atStage=stage,code=$"0x{e.GetBaseException().HResult:X8}"});
            try{File.Delete(file);}catch(IOException){}
            if(e is OperationCanceledException or BindingLostException)throw;
            throw new RevisionException(stage,e);
        }
        int id=shapeId(result);
        _=OpenAndReplace(previous,file,page,id,opened=>{
            dynamic doc=opened;
            dynamic slide=doc.Slides.FindBySlideID(page);
            var resolved=Targets(opened,(object)slide,new J{{"ids",new JsonArray(id)}});
            if(resolved.Count!=1||(expectedType==3?(int)((dynamic)resolved[0]).HasChart==0:
                (int)((dynamic)resolved[0]).Type!=expectedType))
                throw new IOException("PowerPoint 未能重新识别原生对象。");
            verifyNative?.Invoke((object)slide,result);
            if(verifySaved!=null){
                Session.Phase("roundtrip_hidden_revision",page);
                string probe=Path.Combine(Path.GetTempPath(),"pptlive-verify-"+Guid.NewGuid().ToString("N")+".pptx");
                try{doc.SaveCopyAs(probe,24);verifySaved(probe,result);}
                catch(Exception e){e.Data["revisionStage"]="roundtrip_hidden_revision";throw;}
                finally{if(File.Exists(probe))File.Delete(probe);}
                Session.Phase("verified_saved_objects",page);
            }
        },token,anchorBaseline,anchorSource,continueTurn:true);
        return result;
    }

    internal static ChartPackage.Data ChartRevision(int page,int id,int? source,ExcelGrid? grid,J a,float x,float y,float w,float h){
        ChartPackage.OleData? sourceBefore=null;
        return RevisePackage(page,(file,_)=>{
            if(source is int sourceId){
                sourceBefore=ChartPackage.ReadOle(file,page,sourceId);
                var sourceRows=sourceBefore.rows;
                if(id>0){
                    var old=ChartPackage.Read(file,page,id);
                    sourceRows=ChartPackage.ChartSourceRows(sourceRows,old.rows[0]);
                }
                grid=ExcelGrid.FromRows(sourceRows);
            }
            return ChartPackage.Write(file,page,id,source,grid!,a,x,y,w,h);
        },d=>d.id,3,source.HasValue?(probe,d)=>{
            ChartPackage.CheckOle(ExcelGrid.FromRows(sourceBefore!.rows,sourceBefore.numberFormats),ChartPackage.ReadOle(probe,page,source.Value),formats:true);
            var reopened=ChartPackage.Read(probe,page,d.id);
            if(reopened.sourceId!=source||!ChartPackage.SameCells(reopened.rows,d.rows))
                throw new IOException("图表重存后未保留源表关联与数值。");
        }:null,anchorSource:source??0);
    }

    internal static ChartPackage.Data ChartStyleRevision(int page,int id,J options)
        =>RevisePackage(page,(file,_)=>ChartPackage.Restyle(file,page,id,options),d=>d.id,3,
            (probe,d)=>{
                var saved=ChartPackage.Read(probe,page,id);
                if(saved.kind!=d.kind||saved.sourceId!=d.sourceId||saved.range!=d.range||
                   !ChartPackage.SameCells(saved.rows,d.rows))
                    throw new IOException("PowerPoint 重存后的图表类型、数据或源表引用发生变化。");
            });

    internal static ChartPackage.OleData OleRevision(int page,int id,ExcelGrid grid,J options)
        =>RevisePackage(page,(file,_)=>ChartPackage.WriteOle(file,page,id,grid,options),d=>d.id,7,
            (probe,d)=>ChartPackage.CheckOle(ExcelGrid.FromRows(d.rows,d.numberFormats),ChartPackage.ReadOle(probe,page,id),formats:true));

    internal sealed record ExcelRevision(ChartPackage.OleData source,ChartPackage.Data? chart);
    internal static ExcelRevision CreateOleRevision(int page,ExcelGrid grid,
        float x,float y,float w,float h,J? chartOptions=null,float cx=0,float cy=0,float cw=0,float ch=0){
        return RevisePackage(page,(file,phase)=>{
            var source=ChartPackage.AddOle(file,page,grid,x,y,w,h,phase);
            Program.ChatToken.ThrowIfCancellationRequested();
            ChartPackage.Data? chart=null;
            if(chartOptions!=null){
                phase("write_paired_chart");
                chart=ChartPackage.Write(file,page,0,source.id,grid,chartOptions,cx,cy,cw,ch);
            }
            return new ExcelRevision(source,chart);
        },d=>d.chart?.id??d.source.id,chartOptions==null?7:3,(probe,d)=>{
            ChartPackage.CheckOle(grid,ChartPackage.ReadOle(probe,page,d.source.id),formats:true);
            if(d.chart!=null){
                var saved=ChartPackage.Read(probe,page,d.chart.id);
                if(saved.sourceId!=d.source.id||saved.kind!=d.chart.kind||
                   !ChartPackage.SameCells(saved.rows,d.chart.rows))
                    throw new IOException("配对图表重存后未保留原数据与源表引用。");
            }
        },(native,d)=>{
            dynamic shapes=((dynamic)native).Shapes;
            for(int i=1;i<=(int)shapes.Count;i++){
                dynamic shape=shapes[i];
                if((int)shape.Id!=d.source.id)continue;
                if((int)shape.Type==7&&string.Equals((string)shape.OLEFormat.ProgID,"Excel.Sheet.12",StringComparison.OrdinalIgnoreCase))return;
                break;
            }
            throw new IOException("未能核实可双击编辑的 Excel.Sheet.12 源表。");
        });
    }
    public static object Export(string path)
    {
        dynamic d=Doc();
        string ext=Path.GetExtension(path).ToLowerInvariant();
        if(ext is not (".pdf" or ".pptx"))throw new Exception("仅支持导出 PPTX 或 PDF。");
        if(File.Exists(path))throw new IOException("文件已存在。请使用新文件名。");
        d.SaveCopyAs(path,ext==".pdf"?32:24);
        return new{path};
    }
    static void Goto(object doc,object slide)=>Window(doc).View.GotoSlide((int)((dynamic)slide).SlideIndex);
    static object Added(object shape){dynamic sh=shape;try{sh.Select();}catch(COMException){}return Describe(shape,true);}
    static void PutTable(object table,JsonArray rows,int row,int col)
    {
        dynamic t=table;int n=rows[0]!.AsArray().Count;
        if(row<1||col<1||row+rows.Count-1>(int)t.Rows.Count||col+n-1>(int)t.Columns.Count)throw new Exception("数据超出表格边界。");
        for(int i=0;i<rows.Count;i++)for(int j=0;j<n;j++)
            t.Cell(row+i,col+j).Shape.TextFrame.TextRange.Text=rows[i]![j]?.ToString()??"";
    }
    public static void CheckTarget(string op,J a)
    {
        // Validate target identity and common input errors before creating an undo entry.
        if(op is "chart_create" or "excel_pair" or "excel_create"){
            var data=ExcelGrid.Parse(a);
            if(op!="excel_create")data.ValidateChart(a.S("kind","column"));
        }
        if(op.StartsWith("template_"))return;
        if(op is "text_add" or "shape_add" or "picture_add" or "table_add" or "slide_add" or "slide_move"
           or "slide_duplicate" or "delete_slide" or "excel_blank" or "chart_create" or "excel_create" or "excel_pair")return;
        object doc=Doc(),slide=Current(doc,a);
        var list=Targets(doc,slide,a);
        if(list.Count==0)throw new ArgumentException("请先在 PowerPoint 中选中要编辑的对象。");
        if(op.StartsWith("chart_") && (list.Count!=1||(int)((dynamic)list[0]).HasChart==0))
            throw new ArgumentException("请只选择一个原生图表。");
        if(op.StartsWith("excel_") && (list.Count!=1||(int)((dynamic)list[0]).Type!=7))
            throw new ArgumentException("请单击选中一个嵌入式 Excel 对象的外框。");
        if(op=="layout_align" && a.S("reference")!="slide" && list.Count<2)
            throw new ArgumentException("请多选对象，或将参考范围改为幻灯片。");
    }

    public static object Direct(string op,J a)
    {
        if(op=="preferences_read")return Profile.Public();
        op=Profile.Defaults(op,a);
        if(op=="presentation_read")return Overview();
        if(op is "selection_read" or "selection")return Selection();
        dynamic d=Doc();dynamic s=Current(d,a);object slide=s,doc=d;
        if(op.StartsWith("template_"))return Templates.Run(op,doc,slide,a);
        float width=d.PageSetup.SlideWidth,height=d.PageSetup.SlideHeight;
        switch(op){
            case "slide_read":
                var items=new List<object>();for(int i=1;i<=(int)s.Shapes.Count;i++)items.Add(Describe((object)s.Shapes[i],true));
                return new{slide=SlideInfo(slide),width,height,shapes=items};
            case "slide_goto":Goto(doc,slide);return SlideInfo(slide);
            case "slide_add":
                dynamic added=d.Slides.Add(a.I("index",(int)s.SlideIndex+1),12);
                Goto(doc,(object)added);
                if(a.S("title")!=""){
                    dynamic title=added.Shapes.AddTextbox(1,36,24,width-72,60);
                    title.TextFrame.TextRange.Text=a.S("title");title.TextFrame.TextRange.Font.Size=30;title.TextFrame.TextRange.Font.Bold=-1;
                }
                return SlideInfo((object)added);
            case "slide_duplicate":dynamic copy=s.Duplicate()[1];Goto(doc,(object)copy);return SlideInfo((object)copy);
            case "slide_move":s.MoveTo(a.I("index"));return SlideInfo(slide);
            case "delete_slide":
                if(!a.B("confirmed") || (int)d.Slides.Count<=1)throw new Exception("不可删除唯一的幻灯片。");
                s.Delete();return Overview();
        }
        if(op=="chart_read"){
            // A request with an explicit id need not even enumerate a live ShapeRange.
            int id;
            if(a["ids"] is JsonArray ids && ids.Count==1)id=ids[0]!.GetValue<int>();
            else{
                var selected=Targets(doc,slide,a);
                if(selected.Count!=1)throw new Exception("请选择一个原生图表。");
                id=(int)((dynamic)selected[0]).Id;
            }
            return ReadChart(doc,(int)s.SlideID,id);
        }
        var targets=Targets(doc,slide,a);
        if(op=="chart_series")return ChartParts.Read(targets);
        if(op=="chart_detail")return ChartParts.Apply(targets,a);
        if(op.StartsWith("chart_")||op.StartsWith("excel_"))return Charts.Run(op,slide,targets,a);
        if(op.StartsWith("layout_")||op.StartsWith("style_"))return Layout.Run(op,slide,targets,a);
        float x=a.F("x",42),y=a.F("y",90),w=a.F("w",width-84),h=a.F("h",64);
        if(w<=0||h<=0)throw new ArgumentException("宽高必须大于零。");
        switch(op){
            case "picture_add":
                string path=a.S("path");
                if(!File.Exists(path)||Path.GetExtension(path).ToLowerInvariant() is not (".png" or ".jpg" or ".jpeg"))throw new Exception("请选择 PNG 或 JPG 文件。");
                dynamic pic=s.Shapes.AddPicture(path,0,-1,x,y,-1,-1);
                float scale=Math.Min(w/(float)pic.Width,a.F("h",height-140)/(float)pic.Height);
                pic.LockAspectRatio=-1;pic.Width=(float)pic.Width*scale;
                return Added((object)pic);
            case "text_add":case "shape_add":
                int type=a.S("kind","rect") switch{"rect"=>1,"roundRect"=>5,"ellipse"=>9,"triangle"=>7,"arrow"=>33,_=>throw new Exception("未知形状")};
                dynamic box=op=="text_add"?s.Shapes.AddTextbox(1,x,y,w,h):s.Shapes.AddShape(type,x,y,w,h);
                if(a.ContainsKey("text"))box.TextFrame.TextRange.Text=a.S("text");
                if(op=="text_add"&&!a.ContainsKey("size"))a["size"]=20;
                if(a.Any(k=>new[]{"font","size","bold","color","fill","stroke","align","strokeWidth"}.Contains(k.Key)))Layout.Run("style_apply",slide,new List<object>{box},a);
                return Added((object)box);
            case "table_add":case "table_edit":
                var rows=a["rows"]!.AsArray();int cols=rows[0]!.AsArray().Count;
                if(rows.Count>75||cols<1||cols>75||rows.Any(r=>r!.AsArray().Count!=cols))throw new Exception("请使用规整的矩形区域，最多 75 行、75 列。");
                dynamic table=op=="table_add"?s.Shapes.AddTable(rows.Count,cols,x,y,w,a.F("h",rows.Count*30)):(dynamic)targets.Single();
                PutTable((object)table.Table,rows,a.I("row",1),a.I("col",1));return Added((object)table);
        }
        if(targets.Count==0)throw new Exception("请先选择要操作的对象。");
        object[] indices=targets.Select(o=>(object)(int)((dynamic)o).ZOrderPosition).ToArray();
        switch(op){
            case "delete_selected":
                if(!a.B("confirmed"))throw new Exception("请确认删除。");
                foreach(dynamic sh in targets)sh.Delete();break;
            case "shape_select":Goto(doc,slide);s.Shapes.Range(indices).Select();break;
            case "shape_group":return Added((object)s.Shapes.Range(indices).Group());
            case "shape_ungroup":((dynamic)targets.Single()).Ungroup();break;
            case "shape_order":
                int layer=a.S("mode") switch{"front"=>0,"back"=>1,"forward"=>2,"backward"=>3,_=>throw new Exception("未知层级")};
                foreach(dynamic sh in targets)sh.ZOrder(layer);break;
            case "shape_duplicate":
                var copies=new Dictionary<int,object>();
                foreach(dynamic sh in targets.OrderBy(o=>(int)((dynamic)o).ZOrderPosition)){
                    dynamic dup=sh.Duplicate()[1];
                    dup.Left=(float)sh.Left+a.F("dx",12);dup.Top=(float)sh.Top+a.F("dy",12);
                    copies.Add((int)sh.Id,dup);
                }
                foreach(dynamic dup in copies.Values){
                    if((int)dup.HasChart!=0 && int.TryParse((string)dup.Tags.Item("PPT_LIVE_XL_SOURCE"),out int orig)
                        && copies.TryGetValue(orig,out var replacement))
                        dup.Tags.Add("PPT_LIVE_XL_SOURCE",((int)((dynamic)replacement).Id).ToString());
                }
                object[] made=copies.Values.Select(o=>(object)(int)((dynamic)o).ZOrderPosition).ToArray();
                try{s.Shapes.Range(made).Select();}catch(COMException){}
                return new { ids=copies.Values.Select(o=>(int)((dynamic)o).Id).ToArray() };
            case "picture_crop":
                dynamic pf=((dynamic)targets.Single()).PictureFormat;
                if(a["left"]!=null)pf.CropLeft=a.F("left",0);if(a["top"]!=null)pf.CropTop=a.F("top",0);
                if(a["right"]!=null)pf.CropRight=a.F("right",0);if(a["bottom"]!=null)pf.CropBottom=a.F("bottom",0);break;
            case "text_edit":
                foreach(dynamic sh in targets){
                    if((int)sh.HasTextFrame==0)throw new Exception("所选对象不包含文本框。");
                    dynamic tr=sh.TextFrame.TextRange;
                    if(a.S("find")=="")tr.Text=a.S("text");
                    else{
                        string txt=tr.Text,find=a.S("find");
                        var pos=new List<int>();
                        for(int i=0;(i=txt.IndexOf(find,i,StringComparison.Ordinal))>=0;i+=find.Length)pos.Add(i);
                        pos.Reverse();foreach(int i in pos)tr.Characters(i+1,find.Length).Text=a.S("text");
                    }
                }break;
            default:throw new ArgumentException("Unknown operation "+op);
        }
        return new{operation=op,count=targets.Count};
    }
}
