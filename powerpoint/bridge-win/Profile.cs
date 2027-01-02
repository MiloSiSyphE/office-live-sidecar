using System.Text.Json.Nodes;
using J=System.Text.Json.Nodes.JsonObject;

internal static class Profile
{
    static string FileName=>Path.Combine(Session.Root,"preferences.json");
    static J? cache;
    public static J Values=>cache??=Read();
    static J Read(){
        try{if(File.Exists(FileName))return JsonNode.Parse(File.ReadAllText(FileName))!.AsObject();}
        catch(Exception e) when(e is IOException or System.Text.Json.JsonException or InvalidOperationException){}
        return new();
    }
    public static string TemplatePath=>Values.S("templatePath");
    public static J Public(){
        var result=(J)Values.DeepClone();
        result.Remove("templatePath");
        result["templateName"]=Path.GetFileName(TemplatePath);
        return result;
    }
    public static void Store(J changes){
        var next=(J)Values.DeepClone();
        foreach(var kv in changes)next[kv.Key]=kv.Value?.DeepClone();
        Directory.CreateDirectory(Session.Root);
        string temp=FileName+Guid.NewGuid().ToString("N");
        File.WriteAllText(temp,Wire.Dump(next));File.Move(temp,FileName,true);cache=next;
    }
    public static void ResetTemplate(){
        if(TemplatePath.Length!=0||Values.B("useLayout"))
            Store(new J{{"templatePath",""},{"design",1},{"layout",1},{"useLayout",false}});
    }
    public static string Defaults(string op,J a){
        var p=Values;
        void Default(string key,string setting){
            if(a[key]==null&&p[setting]!=null&&p.S(setting)!="")a[key]=p[setting]!.DeepClone();
        }
        if(op is "layout_preview" or "layout_align"){
            Default("optical","optical");Default("reference","reference");Default("threshold","threshold");
        }
        if(op is "chart_create" or "excel_pair" or "excel_chart"){
            Default("kind","kind");Default("legend","legend");Default("labels","labels");
        }
        if(op=="text_add"){Default("font","font");Default("size","size");}
        if(op=="slide_add" && p.B("useLayout")&&!a.B("blank"))return "template_add";
        if(op=="style_saved_apply"){
            if(p["style"] is not J style||style.Count==0)throw new Exception("还没有保存的样式。选中样本后可以说“记住这个样式”。");
            foreach(var item in style)a[item.Key]=item.Value?.DeepClone();
            return "style_apply";
        }
        return op;
    }
}
