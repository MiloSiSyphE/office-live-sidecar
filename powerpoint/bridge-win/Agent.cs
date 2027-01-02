using System.Diagnostics;
using System.IO.Pipes;
using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using J = System.Text.Json.Nodes.JsonObject;

internal static class Agent
{
    public sealed record Input(string folder,string ask,string context,string prefs,PermissionMode mode,PermissionGate? gate=null){
        public bool allow=>mode!=PermissionMode.ReadOnly;
    }
    static IReadOnlyDictionary<string,bool> Catalog()=>Mcp.Ops.ToDictionary(k=>k.Key,v=>v.Value.write);
    public static string? Find(){
        string home=Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        var dirs=(Environment.GetEnvironmentVariable("PATH")??"").Split(Path.PathSeparator)
          .Append(Path.Combine(home,".local","bin")).Append(Path.Combine(home,"AppData","Roaming","npm"))
          .Where(p=>!string.IsNullOrWhiteSpace(p)).Select(p=>p.Trim('"')).ToArray();
        var exe=dirs.Select(p=>Path.Combine(p,OperatingSystem.IsWindows()?"claude.exe":"claude")).FirstOrDefault(File.Exists);
        return exe??dirs.Select(p=>Path.Combine(p,"node_modules","@anthropic-ai","claude-code","cli.js")).FirstOrDefault(File.Exists);
    }
    static async Task Relay(NamedPipeServerStream server,Input input,Func<string,J,CancellationToken,Task<object>> dispatch,CancellationToken ct)
    {
        await server.WaitForConnectionAsync(ct);
        using var reader=new StreamReader(server,Encoding.UTF8,false,4096,true);
        using var writer=new StreamWriter(server,new UTF8Encoding(false),4096,true){AutoFlush=true};
        while(await reader.ReadLineAsync(ct) is string line){
            try{
                var request=JsonNode.Parse(line)!.AsObject();var op=request.S("op");
                if(!Mcp.Ops.TryGetValue(op,out var spec))throw new Exception("工具不可用。");
                var args=request["args"]!.AsObject();
                // First of two checks (Session.Execute spends the grant): current binding, this turn's mode, a real approval record.
                if(input.gate is {} gate){
                    var auth=gate.Authorize(ToolPolicy.McpPrefix+op,args,consume:false);
                    if(!auth.Allowed)throw new Exception("未获批准："+auth.Reason+"。");
                }else if(!input.allow && spec.write)throw new Exception("本轮只允许读取。请切换到受控编辑。");
                var result=await dispatch(op,args,ct);
                await writer.WriteLineAsync(Wire.Dump(new{ok=true,result}));
            }catch(Exception e) when(!ct.IsCancellationRequested){await writer.WriteLineAsync(Wire.Dump(new{ok=false,error=e.Message}));}
        }
    }
    internal static string? LoginDiagnostic(string text){
        var match=Regex.Match(text,@"Not logged in(?: [·–—-] Please run /login)?|Please run /login|\bunauthorized\b|authentication (?:failed|error|required)|invalid API key|API Error: 401",RegexOptions.IgnoreCase);
        return match.Success?match.Value:null;
    }

    public static async Task<string> Run(Input input,Func<string,J,CancellationToken,Task<object>> dispatch,CancellationToken ct)
    {
        string path=Find()??throw new Exception("未找到本机 Claude Code");
        string rules=Path.Combine(AppContext.BaseDirectory,"AGENT_WORKFLOW_SPEC.md");
        if(!File.Exists(rules))throw new IOException("缺少 AGENT_WORKFLOW_SPEC.md，请重新完整解压。");
        string key="ppt-live-"+Guid.NewGuid().ToString("N");
        string config=Path.Combine(input.folder,key+".json");
        string bridge=Environment.ProcessPath!;
        var toolArgs=new List<string>();
        if(Path.GetFileNameWithoutExtension(bridge)=="dotnet")toolArgs.Add(Path.Combine(AppContext.BaseDirectory,"PowerPointComBridge.dll"));
        toolArgs.AddRange(["--mcp","--pipe",key]);
        var cfg=new {mcpServers=new{ppt_live=new{type="stdio",command=bridge,args=toolArgs}}};
        using var server=new NamedPipeServerStream(key,PipeDirection.InOut,1,PipeTransmissionMode.Byte,PipeOptions.Asynchronous|PipeOptions.CurrentUserOnly);
        using var session=CancellationTokenSource.CreateLinkedTokenSource(ct);
        var relay=Relay(server,input,dispatch,session.Token);
        try{
            await File.WriteAllTextAsync(config,Wire.Dump(cfg),ct);
            bool npm=path.EndsWith(".js");
            var psi=new ProcessStartInfo(npm?"node":path){WorkingDirectory=input.folder,RedirectStandardOutput=true,RedirectStandardInput=true,RedirectStandardError=true,UseShellExecute=false,CreateNoWindow=true,StandardInputEncoding=new UTF8Encoding(false),StandardOutputEncoding=Encoding.UTF8,StandardErrorEncoding=Encoding.UTF8};
            if(npm)psi.ArgumentList.Add(path);
            bool stream=input.mode==PermissionMode.Controlled&&input.gate!=null;
            var cli=new List<string>{"-p","--output-format","stream-json","--verbose","--no-session-persistence"};
            // controlled: Claude asks us (can_use_tool) for every call and we never pass bypassPermissions.
            if(stream)cli.AddRange(["--input-format","stream-json","--permission-mode","default","--permission-prompt-tool","stdio"]);
            else cli.AddRange(["--permission-mode",input.mode==PermissionMode.FullTools?"bypassPermissions":"dontAsk"]);
            cli.AddRange(["--mcp-config",config,"--append-system-prompt",File.ReadAllText(rules)]);
            // Per-process only. Never edit the user's Claude settings.
            if(input.mode==PermissionMode.ReadOnly)
                cli.AddRange(["--allowedTools",string.Join(",",ToolPolicy.ReadOnlyTools(Catalog())),"--strict-mcp-config","--tools",""]);
            foreach(var arg in cli)psi.ArgumentList.Add(arg);
            using var p=Process.Start(psi)??throw new Exception("无法启动 Claude Code。");
            using var stop=ct.Register(()=>{try{if(!p.HasExited)p.Kill(true);}catch{}});
            var errors=p.StandardError.ReadToEndAsync(ct);
            string access=input.mode switch{PermissionMode.ReadOnly=>"read only",PermissionMode.Controlled=>"edit working copy (approval required)",_=>"edit working copy"};
            string task=Wire.Dump(new{task=input.ask,access,preferences=input.prefs,context=JsonNode.Parse(input.context)});
            var writer=new SemaphoreSlim(1,1);
            async Task Send(object packet){
                await writer.WaitAsync(ct);
                try{await p.StandardInput.WriteLineAsync(Wire.Dump(packet));await p.StandardInput.FlushAsync();}
                finally{writer.Release();}
            }
            var controls=new List<Task>();
            var byRequest=new System.Collections.Concurrent.ConcurrentDictionary<string,string>();
            async Task Control(J msg){
                string rid=msg.S("request_id");var req=msg["request"] as J;
                object Error(string why)=>new{type="control_response",response=new{subtype="error",request_id=rid,error=why}};
                object Answer(object body)=>new{type="control_response",response=new{subtype="success",request_id=rid,response=body}};
                if(req?.S("subtype")!="can_use_tool"||input.gate==null){await Send(Error("Unsupported or cancelled request"));return;}
                var tool=req.S("tool_name");var args=req["input"];
                var ev=input.gate.Evaluate(tool,args);
                if(ev.Verdict==Verdict.Allow){await Send(Answer(new{behavior="allow",updatedInput=args?.DeepClone()}));return;}
                if(ev.Verdict==Verdict.Deny){await Send(Answer(new{behavior="deny",message="Not permitted: "+ev.Reason}));return;}
                byRequest[rid]=ev.PendingId!;
                Wire.Push("permission",ev.Card);
                try{
                    var decision=await input.gate.Wait(ev.PendingId!);
                    await Send(Answer(decision.Allowed?new{behavior="allow",updatedInput=args?.DeepClone()}:new{behavior="deny",message="The user declined this tool call."}));
                }catch(OperationCanceledException) when(!ct.IsCancellationRequested){
                    Wire.Push("permission_cancel",new{id=ev.PendingId});
                    await Send(Answer(new{behavior="deny",message="The request was cancelled."}));
                }
            }
            if(stream)await Send(new{type="user",message=new{role="user",content=task}});
            else{await p.StandardInput.WriteAsync(task);p.StandardInput.Close();}
            string result="";string? loginDiagnostic=null;bool isError=false;int denied=0;
            while(await p.StandardOutput.ReadLineAsync(ct) is string line){
                J? msg;try{msg=JsonNode.Parse(line) as J;}catch{loginDiagnostic??=LoginDiagnostic(line);continue;}
                if(msg==null)continue;
                string type=msg.S("type");
                if(type=="control_request"){controls.Add(Control(msg));continue;}
                if(type=="control_cancel_request"){
                    if(byRequest.TryGetValue(msg.S("request_id"),out var pending)&&input.gate!.Cancel(pending))Wire.Push("permission_cancel",new{id=pending});
                    continue;
                }
                if(type=="result"){
                    result=msg.S("result");isError=msg.B("is_error")||msg.S("subtype") is {Length:>0} subtype&&subtype!="success";
                    if(isError){
                        loginDiagnostic??=LoginDiagnostic(result);
                        if(msg["errors"] is JsonArray failures)loginDiagnostic??=LoginDiagnostic(failures.ToJsonString());
                    }
                    // In controlled mode a denial is the user's decision, not a policy failure worth a warning.
                    denied=stream?0:(msg["permission_denials"] as JsonArray)?.Count??0;
                    if(stream){await writer.WaitAsync(ct);try{p.StandardInput.Close();}finally{writer.Release();}}
                }
                if(type=="assistant"&&msg["message"]?["content"] is JsonArray chunks){
                    foreach(var node in chunks.OfType<J>().Where(j=>j.S("type")=="text"))
                    {
                        string chunk=node.S("text");
                        if(LoginDiagnostic(chunk) is { } diagnostic)loginDiagnostic??=diagnostic;
                        else Wire.Push("progress",new{text=chunk});
                    }
                }
            }
            await p.WaitForExitAsync(ct);var stderr=await errors;
            foreach(var c in controls)try{await c;}catch(Exception e) when(e is IOException or ObjectDisposedException or InvalidOperationException or OperationCanceledException){}
            ct.ThrowIfCancellationRequested();
            if(p.ExitCode!=0||isError||string.IsNullOrWhiteSpace(result)){
                loginDiagnostic??=LoginDiagnostic(stderr);
                throw new Exception(loginDiagnostic==null?"Claude Code 未完成。请检查本机 CLI 和权限后重试。":
                    "Claude Code 需要登录。请在终端运行 claude，输入 /login 完成登录后重新连接。\n"+loginDiagnostic);
            }
            if(denied>0)result+=$"\n\nClaude Code 报告 {denied} 次工具调用未获授权，请核对本机权限策略与实际结果。";
            return result;
        }finally{
            session.Cancel();
            try{await relay;}catch(OperationCanceledException){}catch(IOException){}
            File.Delete(config);
        }
    }
}
