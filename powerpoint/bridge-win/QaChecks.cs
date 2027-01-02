#if DEBUG
using System.Text.Json.Nodes;
using J=System.Text.Json.Nodes.JsonObject;

// A late-bound stand-in for the Office surfaces involved in PPT-01 to PPT-04.
// No Office process, registry or user documents are touched by this test.
internal static class QaChecks
{
    internal const string PowerShellFixture="""
        $stub=[pscustomobject]@{ Count=2; Cells=@([pscustomobject]@{Id=4;Left=50},[pscustomobject]@{Id=6;Left=90}) }
        $stub | Add-Member ScriptMethod Item { param($n) $this.Cells[$n-1] }
        $pages=[pscustomobject]@{Page=[pscustomobject]@{ SlideID=256; Shapes=$stub }}
        $pages | Add-Member ScriptMethod FindBySlideID { param($n) if ($n -eq 256) { $this.Page } }
        $ppt=[pscustomobject]@{ActivePresentation=[pscustomobject]@{FullName=$payload.path;ReadOnly=0;Slides=$pages}}
        """;
    internal sealed class SlidesStub {
        public int Count=>1;
        public object this[int index]=>index==1?FindBySlideID(256):throw new ArgumentException();
        public object FindBySlideID(int id)=>id==256?new {SlideID=256,SlideIndex=1,Shapes=new{Count=0,HasTitle=0}}:throw new ArgumentException();
    }
    internal sealed class WindowStub {
        public bool fail;
        public int probes;
        public int HWND{get {probes++;throw new MissingMemberException("HWND");}}
        public object Selection=>fail?throw new InvalidOperationException("selection failed"):new{Type=0};
        public object View=>new{Slide=new{SlideID=256}};
    }
    internal sealed class WindowsStub {
        public List<WindowStub> Items {get;}=[new()];
        public int Count=>Items.Count;
        public WindowStub this[int i]=>Items[i-1];
    }
    internal sealed class PresentationsStub {
        public List<DocStub> Items {get;}=[];
        public int Count=>Items.Count;
        public DocStub this[int i]=>Items[i-1];
        public string? Reopened;
        public DocStub Open(string path,int readOnly,int untitled,int withWindow){
            if(readOnly!=0||untitled!=0||withWindow!=-1)throw new ArgumentException();
            Reopened=path;
            var copy=new DocStub(path);
            Items.Add(copy);
            return copy;
        }
    }
    internal sealed class AppStub {
        public PresentationsStub Presentations {get;}=new();
        public DocStub? ActivePresentation {get;set;}
        public WindowStub? ActiveWindow {get;set;}
    }
    internal sealed class DocStub(string path) {
        public string FullName=>path;
        public string Name=>Path.GetFileName(path);
        public int ReadOnly{get;set;}
        public int Saved{get;set;}=-1;
        public string? LastCopy;
        public WindowsStub Windows {get;}=new();
        public object PageSetup=>new{SlideWidth=960f,SlideHeight=540f};
        public SlidesStub Slides {get;}=new();
        public void SaveCopyAs(string p,int format){
            if(format!=24)throw new ArgumentException();
            File.Copy(path,p);LastCopy=p;
        }
    }
    internal sealed class Item(int id,float x){
        public int Id=>id;
        public string AlternativeText=>"";
        public int ZOrderPosition=>id==4?1:2;
        public bool Deleted {get;private set;}
        public void Delete()=>Deleted=true;
        public int Type=>3;
        public string Name=>"Chart "+id;
        public int HasChart=>-1;
        public int HasTextFrame=>0;
        public int HasTable=>0;
        public float Left {get;set;}=x;
        public float Top {get;set;}=30;
        public float Width=>150;
        public float Height=>120;
        public float Rotation=>0;
        public object Chart=>new {PlotArea=new{InsideLeft=id==4?15f:10f,InsideTop=10f,InsideWidth=80f,InsideHeight=50f}};
    }
    internal sealed class Objects{
        public int Count=>items.Count(i=>!i.Deleted);
        public int HasTitle=>0;
        readonly Item[] items=[new(4,50),new(6,90)];
        public Item this[int i]=>items.Where(o=>!o.Deleted).ElementAt(i-1);
    }
    internal sealed class Sheet{
        public int Count=>1;
        readonly Objects items=new();
        public object this[int i]=>FindBySlideID(256);
        public object FindBySlideID(int id)=>id==256?new{SlideID=id,SlideIndex=1,Shapes=items,Parent=new{PageSetup=new{SlideWidth=960f,SlideHeight=540f}}}:throw new ArgumentException();
    }
    internal sealed class TestDeck(string path){
        public string FullName=>path;
        public string Name=>Path.GetFileName(path);
        public int ReadOnly=>0;
        public int Saved=>-1;
        public WindowsStub Windows {get;}=new();
        public object PageSetup=>new{SlideWidth=960f,SlideHeight=540f};
        public Sheet Slides {get;}=new();
        public void SaveCopyAs(string p,int format)=>File.Copy(path,p);
    }
    public static void Run(string path){
        void Check(bool ok,string what){if(!ok)throw new Exception(what);}
        var d=new DocStub(Path.GetFullPath(path));var w=d.Windows[1];
        w.fail=true;
        try{Office.Bind(d,d.FullName);throw new Exception("failed bind succeeded");}catch(InvalidOperationException){}
        Check(Office.BoundPath==null,"failed bind published a path");
        w.fail=false;
        try{Office.Bind(d,"mismatch.pptx");throw new Exception("mismatch succeeded");}catch(IOException){}
        d.ReadOnly=-1;
        try{Office.Bind(d,d.FullName);throw new Exception("read-only bind succeeded");}catch(IOException){}
        d.ReadOnly=0;
        var app=new AppStub();
        // Same path and marker are insufficient once the original instance is closed.
        var foreign=new DocStub(d.FullName);
        app.Presentations.Items.AddRange([d,foreign]);
        var b=Office.Bind(d,d.FullName,app);
        string firstId=Office.BindingId!;
        app.ActivePresentation=foreign;
        Check(ReferenceEquals(Office.BoundDocument(),d),"foreground changed binding");
        var anotherWindow=new WindowStub();
        d.Windows.Items.Insert(0,anotherWindow);
        Check(ReferenceEquals((object)Office.Window(d),w),"window index changed binding");
        try{Office.Bind(foreign,"bad.pptx",app);throw new Exception("failed switch accepted");}catch(IOException){}
        Check(Office.BindingId==firstId&&ReferenceEquals(Office.BoundDocument(),d),"failed switch replaced old binding");
        Check(Office.BoundPath==d.FullName&&Wire.Obj(b.selection).I("slideId")==256,"binding did not publish");
        Check(!Office.IsCurrentPage(256),"another presentation invalidates the optical page");
        app.ActivePresentation=d;
        app.ActiveWindow=anotherWindow;
        Check(!Office.IsCurrentPage(256),"another window of the same presentation is not the pinned canvas");
        app.ActiveWindow=w;
        Check(Office.IsCurrentPage(256)&&!Office.IsCurrentPage(257),"optical page binds both window and slide");
        w.fail=true;
        var tmp=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".pptx");
        try{Check(Office.SaveSnapshotOf(d,tmp)==256&&File.Exists(tmp),"snapshot depends on selection");}
        finally{File.Delete(tmp);}
        d.LastCopy=null;
        Check(Convert.ToDouble(Office.ReadChart(d,256,4).rows[4][1])==142&&d.LastCopy==null,"saved chart");
        d.Saved=0;
        Check(Office.ReadChart(d,256,4).range=="A1:C5"&&d.LastCopy!=null&&!File.Exists(d.LastCopy),"unsaved chart");
        d.LastCopy=null;
        try{Office.ReadChart(d,256,999);throw new Exception("missing shape succeeded");}catch(InvalidDataException){}
        Check(d.LastCopy!=null&&!File.Exists(d.LastCopy),"temp file leak");
        Check(w.probes==0,"probed a DocumentWindow handle");
        app.Presentations.Items.Remove(d);
        try{_=Office.BoundDocument();throw new Exception("same-path instance reused");}catch(Office.BindingLostException){}
        Check(Office.BindingLost&&Office.BindingId==firstId,"closed instance not invalidated");
        try{Office.Load("reconnect","",d.FullName);throw new Exception("reused a foreign same-path window");}
        catch(IOException e){Check(e.Message.Contains("其他窗口"),"reconnect reported wrong same-path error");}
        app.Presentations.Items.Remove(foreign);
        var unrelated=new DocStub(Path.Combine(Path.GetDirectoryName(d.FullName)!,"Unrelated.pptx"));
        app.Presentations.Items.Add(unrelated);
        app.ActivePresentation=unrelated;
        var reopened=Office.Load("reconnect","",d.FullName);
        Check(app.Presentations.Reopened==d.FullName&&Office.BindingId!=firstId&&!Office.BindingLost&&!Office.Original&&
            Wire.Obj(reopened.selection).I("slideId")==256&&app.ActivePresentation==unrelated,"reconnect did not bind exact reopened writable copy");
        var missing=new DocStub(Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".pptx"));
        app.Presentations.Items.Add(missing);
        Office.Bind(missing,missing.FullName,app);
        app.Presentations.Items.Remove(missing);
        try{Office.Load("reconnect","",missing.FullName);throw new Exception("reopened a missing file");}
        catch(IOException e){Check(e.Message.Contains("工作副本文件已不存在"),"missing copy did not yield recovery instructions");}
        app.Presentations.Items.Add(foreign);
        var connected=Office.Bind(foreign,foreign.FullName,app,original:true);
        Check(Office.BindingId!=firstId&&!Office.BindingLost&&Office.Original,"explicit connection did not get a new identity");
        try{Office.RequireWritable();throw new Exception("original was writable");}catch(IOException){}
        foreign.Windows.Items.Clear();
        try{_=Office.BoundDocument();throw new Exception("closed window stayed bound");}catch(Office.BindingLostException){}
        app.Presentations.Reopened=null;
        try{Office.Load("reconnect","",foreign.FullName);throw new Exception("reopened a read-only original");}
        catch(Office.BindingLostException){Check(app.Presentations.Reopened==null,"opened an original from disk");}
        var attach=JsonNode.Parse("""{"source":"excel_pair","rows":[["month","goal","actual"],["Apr",130,142]],"pinned":{"slideId":256,"shapes":[{"id":4}]}}""")!.AsObject();
        var turn=new Conversation(attach,new{},Array.Empty<object>());
        var args=new J{{"columns",new JsonArray(1,3)}};
        Check(turn.Resolve("data_insert",args)=="excel_pair"&&args["rows"]![1]![1]!.GetValue<int>()==142,"selected columns or source");
        Check(args.I("slideId")==256&&args["ids"]![0]!.GetValue<int>()==4,"implicit pinned location");
        foreach(var op in new[]{"style_fast_apply","optical_align"}){
            var allowed=new J{{"selectedIds",new JsonArray(4)}};
            turn.Resolve(op,allowed);
            Check(allowed.I("slideId")==256&&allowed["ids"]![0]!.GetValue<int>()==4,"scoped optical tool honors the pinned shape");
            foreach(var outside in new J[]{new(){{"selectedIds",new JsonArray(6)}},new(){{"scope","slide"}},new(){{"selectedIds",new JsonArray()}}}){
                try{turn.Resolve(op,outside);throw new Exception("optical tool escaped pinned scope");}catch(ArgumentException){}
            }
        }
        var named=new J{{"slideId",257}};
        Check(turn.Resolve("chart_create",named)=="excel_pair"&&named.I("slideId")==257&&named["ids"]==null,"explicit target");
        try{turn.Resolve("data_insert",new J{{"mode","delete_slide"}});throw new Exception("invalid action");}catch(ArgumentException){}
        J prev=Profile.Values.DeepClone().AsObject();
        try{
            Profile.Values["useLayout"]=true;Profile.Values["reference"]="slide";Profile.Values["optical"]=false;
            Profile.Values["style"]=new J{{"bold",true}};
            J input=new();Profile.Defaults("layout_align",input);
            Check(input.S("reference")=="slide"&&!input.B("optical",true),"layout preferences");
            Check(Profile.Defaults("slide_add",new())=="template_add"&&Profile.Defaults("slide_add",new J{{"blank",true}})=="slide_add","slide defaults");
            J style=new();Check(Profile.Defaults("style_saved_apply",style)=="style_apply"&&style.B("bold"),"saved style");
            if(Session.Root==Environment.GetEnvironmentVariable("PPTLIVE_QA_DATA_ROOT")){
                Profile.Values["templatePath"]="Synthetic.potx";
                Profile.Values["design"]=2;Profile.Values["layout"]=3;
                Profile.ResetTemplate();
                Check(Profile.Public().S("templateName")==""&&!Profile.Values.B("useLayout")&&
                    Profile.Defaults("slide_add",new())=="slide_add"&&Profile.Values.S("reference")=="slide"&&
                    Profile.Values["style"]?.AsObject().B("bold")==true,"document switch clears only template selection and layout defaults");
            }
        }finally{Profile.Values.Clear();foreach(var kv in prev)Profile.Values[kv.Key]=kv.Value?.DeepClone();}
        Console.WriteLine("PASS simulated binding, snapshots, saved and unsaved chart reader, preferences");
    }
}
#endif
