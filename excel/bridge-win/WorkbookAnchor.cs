using System.Globalization;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace ExcelLive;

// A separate, live STA owns the exact Workbook from the explicitly selected
// Excel.Window. A client's RCW is compared only against a proxy unmarshalled
// into *that same STA*. Neither a pointer nor a filename is used across STAs.
// The ROT has no discovery role here: there is no enumeration or lookup by
// file, application or current focus. A manual-reset event invalidates clients
// on host exit, even if an orphaned registration is awaiting ROT cleanup.
[SupportedOSPlatform("windows")]
internal static class WorkbookAnchor
{
    [DllImport("ole32.dll",ExactSpelling=true)]
    static extern int GetRunningObjectTable(uint reserved, out IRunningObjectTable table);
    [DllImport("ole32.dll",ExactSpelling=true,CharSet=CharSet.Unicode)]
    static extern int CreateItemMoniker(string delimiter,string item,out IMoniker moniker);

    [DllImport("ole32.dll",ExactSpelling=true)]
    static extern int CreateBindCtx(uint reserved,out IBindCtx holder);

    static string Marker(string? id,string stamp) => @"Local\ExcelLiveSidecar.Book." + id + "." + stamp;
    static string Marker(WorkbookIdentity identity) => Marker(identity.BindingId,identity.Stamp);
    internal static void RequireTurnMarker(string id,string stamp) => RequireLive(Marker(id,stamp));
    internal static WorkbookIdentity Read(Com book, nint root, string? bindingId)
    {
        uint pid=ExcelWindow.ProcessId(root);
        if (pid==0) throw new InvalidOperationException(BindingKey.Lost);
        string name=book.Text("Name"),path=book.Text("FullName");
        if(name.Length==0 || path.Length==0) throw new InvalidOperationException(BindingKey.Lost);
        return new(root,pid,name,path,book.Int("FileFormat"),bindingId);
    }

    static bool Same(object first,object second)
    {
        nint a=Marshal.GetIUnknownForObject(first);
        try {
            nint b=Marshal.GetIUnknownForObject(second);
            try { return a==b; }
            finally { Marshal.Release(b); }
        }
        finally { Marshal.Release(a); }
    }

    static (IRunningObjectTable Table,IMoniker Key) Lookup(ComScope scope,string id)
    {
        Marshal.ThrowExceptionForHR(GetRunningObjectTable(0,out var rot));
        scope.Keep(rot);
        Marshal.ThrowExceptionForHR(CreateItemMoniker("!","ExcelLiveSidecar.Book."+id,out var moniker));
        scope.Keep(moniker);
        return (rot,moniker);
    }

    internal static void Authenticate(Com app,nint root)
    {
        var id=Environment.GetEnvironmentVariable(BindingKey.Variable);
        BindingKey.Require(root,id);
        app.BoundIdentity=app.BoundIdentity with {BindingId=id};
        using var lease=app.Owner.Batch();
        var (table,moniker)=Lookup(app.Owner,id!);
        var original=AnchorRegistration.Resolve(table,moniker,id!,app.Owner.Keep);
        if (!Same(original,app.Book.Raw)) throw new InvalidOperationException(BindingKey.Lost);
        Verify(app,root);
        // Cover operations that issue several COM writes under a single tool
        // request. Cancellation, a new binding or a Save As must interrupt
        // the remainder of an already-started batch.
        var pinned=app.BoundIdentity;
        var marker=Marker(pinned);
        app.Owner.BeforeWrite=member=>
        {
            // Reuse the authenticated Workbook proxy throughout a batch.
            // Reading FullName on that exact object catches Save As before
            // the background monitor's next poll. No fresh workbook lookup.
            if(member=="Run") RequireActiveForMacro(app);
            else if(member is "SaveCopyAs" or "ExportAsFixedFormat" or "Activate" or "Select" or "Goto")
                Verify(app,root);
            else
            {
                if(!ExcelWindow.IsFrame(root,checked((int)pinned.Pid)) ||
                    app.Book.Text("FullName")!=pinned.FullName) throw new InvalidOperationException(BindingKey.Lost);
                RequireLive(marker);
            }
        };
    }

    internal static void Verify(Com app,nint root)
    {
        using var lease=app.Owner.Batch();
        var before=app.BoundIdentity;
        if (before.Window!=root || !ExcelWindow.IsFrame(root,checked((int)before.Pid)) ||
            app.Frame.Int("Hwnd")!=unchecked((int)root)) throw new InvalidOperationException(BindingKey.Lost);
        var current=app.Frame.Object("ActiveSheet").Object("Parent");
        BindingKey.Validate(before,Read(current,root,before.BindingId),Same(current.Raw,app.Book.Raw));
        // Unpublished instances are private to --list-workbooks and acquisition.
        if(before.BindingId!=null) RequireLive(Marker(before));
    }

    static void RequireLive(string marker)
    {
        if(!EventWaitHandle.TryOpenExisting(marker,out var live))
            throw new InvalidOperationException(BindingKey.Lost);
        using(live) if(!live.WaitOne(0)) throw new InvalidOperationException(BindingKey.Lost);
    }

    // Navigation is explicit. Activate the pinned *window* first because
    // the same workbook may have more than one view open in Excel.
    internal static void ActivateSheet(Com app,Com tab)
    {
        RequireOwner(tab,app.Book.Raw);
        app.Frame.Call("Activate");
        tab.Call("Activate");
        if (!Same(app.Frame.Object("ActiveSheet").Raw,tab.Raw))
            throw new InvalidOperationException("已固定窗口未能显示指定工作表，已暂停定位。");
    }

    // An arbitrary VBA entry point may itself use unqualified cells. For
    // this action only, additionally reject a different active Excel frame.
    internal static void RequireActiveForMacro(Com app)
    {
        var root=app.BoundIdentity.Window;
        Verify(app,root);
        var front=app.Object("ActiveWindow");
        if (front.Int("Hwnd")!=unchecked((int)root) ||
            !Same(front.Object("ActiveSheet").Object("Parent").Raw,app.Book.Raw))
            throw new InvalidOperationException("请先激活本次绑定的 Excel 窗口再运行宏。");
    }

    // Some Excel versions cannot report a selection on a background
    // window. Never inspect an object returned from a different workbook.
    internal static void RequireOwner(Com candidate,object workbook)
    {
        using var scope=candidate.Owner.Batch();
        for(int i=0;i<8;i++)
        {
            candidate=candidate.Object("Parent");
            if(Same(candidate.Raw,workbook)) return;
        }
        throw new InvalidOperationException("选区不属于已固定的工作簿。请在原工作簿重新选择。");
    }

    internal static object List()
    {
        List<object> workbooks=[];
        int unavailable=0;
        foreach(var root in ExcelWindow.Windows(null))
        {
            try {
                using var owner=new ComScope();
                var app=ExcelWindow.Acquire(owner,root);
                Verify(app,root);
                var row=app.BoundIdentity;
                workbooks.Add(new { targetHwnd=root.ToString(CultureInfo.InvariantCulture),excelPid=row.Pid,
                    name=row.Name,path=row.FullName });
            } catch (Exception e) when(e is not OutOfMemoryException) { unavailable++; }
        }
        return new {workbooks,unavailable};
    }

    internal static void Start(nint root,CancellationToken stop,AnchorRetry? retry)
    {
        using var owner=new ComScope();
        var app=ExcelWindow.Acquire(owner,root);
        var pid=Environment.GetEnvironmentVariable("EXCEL_SIDECAR_CHOSEN_PID");
        var path=Environment.GetEnvironmentVariable("EXCEL_SIDECAR_CHOSEN_PATH");
        if ((pid!=null || path!=null) && (!uint.TryParse(pid,out uint expected) ||
            expected!=app.BoundIdentity.Pid || !StringComparer.OrdinalIgnoreCase.Equals(path,app.BoundIdentity.FullName)))
            throw new InvalidOperationException("列表中的工作簿已变化，请刷新后重新选择。");
        Hold(app,root,ExcelComClient.InspectChosen(app,root),stop,retry);
    }

    // Run the exact reader used by the watcher and MCP in a different process
    // before telling the UI that a binding exists. The probe is read-only.
    internal static int Probe()
    {
        using var scope=new ComScope();
        var app=ExcelWindow.Attach(scope,ExcelWindow.Target());
        Verify(app,app.BoundIdentity.Window);
        return app.BoundIdentity.Stamp==Environment.GetEnvironmentVariable("EXCEL_SIDECAR_PROBE_STAMP")
            ? 0 : unchecked((int)0x80004005);
    }

    static void ProbeClient(WorkbookIdentity identity,CancellationToken stop)
    {
        stop.ThrowIfCancellationRequested();
        string executable=Environment.ProcessPath ?? throw new InvalidOperationException("找不到桥接程序。");
        var info=new ProcessStartInfo(executable) {
            CreateNoWindow=true, UseShellExecute=false,
            RedirectStandardInput=true,RedirectStandardOutput=true,RedirectStandardError=true
        };
        if(Path.GetFileNameWithoutExtension(executable).Equals("dotnet",StringComparison.OrdinalIgnoreCase))
            info.ArgumentList.Add(Environment.GetCommandLineArgs()[0]);
        info.ArgumentList.Add("--probe-anchor");
        info.Environment[BindingKey.Variable]=identity.BindingId;
        info.Environment["EXCEL_SIDECAR_PROBE_STAMP"]=identity.Stamp;
        info.Environment.Remove("EXCEL_SIDECAR_HWND_FILE");
        info.Environment.Remove("EXCEL_SIDECAR_RETRY");
        using var probe=Process.Start(info) ?? throw new InvalidOperationException("不能启动身份校验进程。");
        try
        {
            probe.StandardInput.Close();
            probe.BeginOutputReadLine();
            probe.BeginErrorReadLine();
            long deadline=Environment.TickCount64+15000;
            while(!probe.HasExited)
            {
                // Finish an in-flight probe before revoking the IBindCtx it
                // may still be using. Pump its RPCs even after stdin closes.
                if(!SelectionWatcher.Pump() || Environment.TickCount64>=deadline)
                    throw new TimeoutException("跨进程校验工作簿超时。");
                probe.WaitForExit(10);
            }
            stop.ThrowIfCancellationRequested();
            if(probe.ExitCode!=0) throw new COMException("工作簿身份校验失败。",probe.ExitCode);
        }
        finally
        {
            try { if(!probe.HasExited) probe.Kill(); }
            catch(InvalidOperationException) { }
        }
    }

    internal static void Hold(Com app,nint root,object report,CancellationToken stop,AnchorRetry? retry)
    {
        var candidate=app.BoundIdentity;
        var scan=JsonSerializer.SerializeToNode(report,Program.Json)!.AsObject();
        var reportedPath=scan["path"]?.GetValue<string>() ?? candidate.FullName;
        for(int attempt=1; !stop.IsCancellationRequested; attempt++)
        {
            var diagnostics=new AnchorDiagnostics(attempt);
            // Never reacquire a book by its path or a reused window on retry.
            if(attempt>1)
            {
                Verify(app,root);
                Console.WriteLine(JsonSerializer.Serialize(new {progress="正在重新固定已打开的工作簿"},Program.Json));
                scan=JsonSerializer.SerializeToNode(ExcelComClient.InspectChosen(app,root),Program.Json)!.AsObject();
                scan["path"]=reportedPath;
            }
            string id=BindingKey.Create(root);
            try
            {
                using var lease=app.Owner.Batch();
                HoldOnce(app,root,scan,id,diagnostics,stop);
                if(diagnostics.Stage=="ready")
                {
                    diagnostics.Stage="revoke";
                    diagnostics.Hresult=diagnostics.CleanupHresult ?? "0x00000000";
                    Console.WriteLine(JsonSerializer.Serialize(new { @event="anchor_closed",bindingId=id,diagnostics },Program.Json));
                }
                if(diagnostics.CleanupHresult is { } cleanup)
                    throw new AnchorCleanupException($"撤销 Excel 绑定失败（{cleanup}）。");
                return;
            }
            catch(Exception e) when (e is not OutOfMemoryException and not IOException and not AnchorCleanupException && diagnostics.Stage is not ("ready" or "revoke"))
            {
                if(diagnostics.CleanupHresult is { } cleanup)
                    throw new AnchorCleanupException($"撤销 Excel 绑定失败（{cleanup}）。", e);
                if(stop.IsCancellationRequested) return;
                diagnostics.Fail(e);
                app.BoundIdentity=candidate;
                var error=$"Excel 已打开，但固定失败。{diagnostics.Description}（{diagnostics.Stage} · {diagnostics.Hresult}）。";
                var failure=new { @event="anchor_failed",error,name=candidate.Name,
                    path=reportedPath,
                    targetHwnd=root.ToString(CultureInfo.InvariantCulture),excelPid=candidate.Pid,
                    diagnostics.Stage,diagnostics.Hresult,diagnostics };
                if(retry==null)
                    throw new AnchorFailedException(JsonSerializer.Serialize(failure,Program.Json));
                retry.Arm();
                Console.WriteLine(JsonSerializer.Serialize(failure,Program.Json));
                while(!retry.Take())
                {
                    if(stop.IsCancellationRequested || !SelectionWatcher.Pump()) return;
                    if(!ExcelWindow.IsFrame(root,checked((int)candidate.Pid))) throw new InvalidOperationException(BindingKey.Lost);
                    stop.WaitHandle.WaitOne(40);
                }
            }
        }
    }

    static void HoldOnce(Com app,nint root,JsonObject scan,string id,AnchorDiagnostics trace,CancellationToken stop)
    {
        Verify(app,root);
        var initial=app.BoundIdentity with {BindingId=id};
        trace.Stage="lookup";
        var (table,moniker)=Lookup(app.Owner,id);
        using var alive=new EventWaitHandle(false,EventResetMode.ManualReset,Marker(initial),out bool created);
        int running=table.IsRunning(moniker);
        if(running<0) throw new COMException("无法检查工作簿标识。",running);
        if(!created || running!=1) throw new InvalidOperationException("绑定标识冲突，请重新选择。");
        trace.Stage="create_context";
        Marshal.ThrowExceptionForHR(CreateBindCtx(0,out var holder));
        app.Owner.Keep(holder);
        using var registration=new AnchorRegistration(table,moniker,holder,id,trace);
        using(app.Owner.Batch()) registration.Publish(app.Book.Raw,app.Owner.Keep,Same);
        try
        {
            app.BoundIdentity=initial;
            alive.Set();
            Verify(app,root);
            trace.Stage="probe";
            ProbeClient(initial,stop);
            trace.Stage="publish";
            Verify(app,root);
            if(stop.IsCancellationRequested) return;
            var reply=scan.DeepClone().AsObject();
            reply["event"]="anchored";
            reply["name"]=initial.Name;
            reply["bindingId"]=id;
            reply["workbookId"]=initial.Stamp;
            trace.Stage="ready";
            reply["diagnostics"]=JsonSerializer.SerializeToNode(trace,Program.Json);
            Console.WriteLine(reply.ToJsonString());
            long next=Environment.TickCount64+500;
            while (!stop.IsCancellationRequested && SelectionWatcher.Pump())
            {
                if (Environment.TickCount64>=next)
                {
                    try { Verify(app,root); }
                    catch(Exception e) when (ReferenceState.Error(e).State=="busy") { /* editing; retain the same proxy */ }
                    catch(Exception e) when(e is not OutOfMemoryException)
                    {
                        alive.Reset();
                        Console.WriteLine(JsonSerializer.Serialize(new { @event="anchor_lost",bindingId=id,message=BindingKey.Lost },Program.Json));
                        break;
                    }
                    next=Environment.TickCount64+500;
                }
                stop.WaitHandle.WaitOne(40);
            }
        }
        finally
        {
            alive.Reset();
        }
    }
}

internal sealed class AnchorFailedException(string packet) : Exception("Excel 已打开，但固定失败。")
{
    internal string Packet { get; } = packet;
}

internal sealed class AnchorCleanupException(string message, Exception? inner = null) : Exception(message, inner);
