using System.Diagnostics;
using System.Text;
using System.Text.Json.Nodes;

// The child owns its own STA and its own COM references. Only plain JSON crosses processes.
internal static class PowerShellCom
{
    static readonly UTF8Encoding Utf8=new(false);
    static async Task<string> Drain(StreamReader r,int max,CancellationToken token){
        var kept=new StringBuilder();
        var buffer=new char[4096];
        int n;
        while((n=await r.ReadAsync(buffer.AsMemory(),token))>0){
            if(kept.Length<=max)kept.Append(buffer,0,Math.Min(n,max+1-kept.Length));
        }
        return kept.ToString();
    }
    public static async Task<JsonObject> Run(string input,CancellationToken ct){
        ct.ThrowIfCancellationRequested();
        using var stream=typeof(PowerShellCom).Assembly.GetManifestResourceStream("ComRunner.ps1")!;
        using var reader=new StreamReader(stream);
        string driver=reader.ReadToEnd();
        string exe=Path.Combine(Environment.SystemDirectory,"WindowsPowerShell","v1.0","powershell.exe");
        var args=new List<string>{"-NoLogo","-NoProfile","-NonInteractive"};
#if DEBUG
        if(!OperatingSystem.IsWindows() && Office.TestDocument!=null){
            exe="pwsh";
            driver=driver.Replace("$ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')",QaChecks.PowerShellFixture);
        }else
#endif
        {
            if(!OperatingSystem.IsWindows()||!File.Exists(exe))throw new Exception("需要 Windows PowerShell 5.1。");
            args.Add("-STA");
        }
        var psi=new ProcessStartInfo(exe){UseShellExecute=false,CreateNoWindow=true,
            RedirectStandardInput=true,RedirectStandardOutput=true,RedirectStandardError=true,
            StandardInputEncoding=Utf8,StandardOutputEncoding=Utf8,StandardErrorEncoding=Utf8};
        foreach(var arg in args)psi.ArgumentList.Add(arg);
        psi.ArgumentList.Add("-Command");psi.ArgumentList.Add(driver);
        using var limit=CancellationTokenSource.CreateLinkedTokenSource(ct);
        limit.CancelAfter(TimeSpan.FromSeconds(90));
        var token=limit.Token;
        using var child=Process.Start(psi)??throw new IOException("无法启动 Windows PowerShell。");
        using var stop=token.Register(()=>{try{if(!child.HasExited)child.Kill(entireProcessTree:true);}catch(InvalidOperationException){}catch(System.ComponentModel.Win32Exception){}});
        try{
            var stdout=Drain(child.StandardOutput,65536,token);
            var stderr=Drain(child.StandardError,2048,token);
            await child.StandardInput.WriteAsync(input.AsMemory(),token);
            child.StandardInput.Close();
            await child.WaitForExitAsync(token);
            string msg=await stderr,output=await stdout;
            if(child.ExitCode!=0)throw new Exception("PowerShell 执行失败，先核对部分修改。"+msg.Trim());
            if(output.Length>65536)throw new Exception("PowerShell 返回数据过多，请读回核对，勿重复执行。");
            try{
                var result=JsonNode.Parse(output)?.AsObject();
                if(result?["output"] is not JsonArray)throw new FormatException();
                return result;
            }catch(Exception e){throw new Exception("脚本已退出，返回格式不正确。请读回文稿，勿重复执行。",e);}
        }catch(Exception) when(token.IsCancellationRequested){
            ct.ThrowIfCancellationRequested();
            throw new TimeoutException("PowerShell 超过 90 秒。请核对已执行的修改，必要时回退。");
        }
    }
}
