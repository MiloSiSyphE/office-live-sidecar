using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;

namespace ExcelLive;

// Count each IDispatch return separately, even if .NET reuses an RCW.
// Release one reference per return, in reverse order. Never FinalRelease or Quit.
[SupportedOSPlatform("windows")]
internal sealed class ComScope : IDisposable
{
    readonly Stack<object> acquired = new();
    internal Action<string>? BeforeWrite { get; set; }

    internal static void Release(object? value)
    {
        if (value == null || !Marshal.IsComObject(value)) return;
        try { Marshal.ReleaseComObject(value); }
        catch (Exception e) { Console.Error.WriteLine($"Excel release: {e.Message}"); }
    }

    internal object? Keep(object? value)
    {
        if (value != null && Marshal.IsComObject(value)) acquired.Push(value);
        else if (value is Array array && array.Rank == 1)
            foreach (var item in array) Keep(item);
        return value;
    }

    // Bound live RCWs inside scans, independent of the number of rows/sheets.
    public IDisposable Batch() => new Lease(this, acquired.Count);

    sealed class Lease(ComScope owner, int depth) : IDisposable
    {
        public void Dispose() => owner.PopTo(depth);
    }
    void PopTo(int depth)
    {
        while (acquired.Count > depth) Release(acquired.Pop());
    }
    public void Dispose() => PopTo(0);

    // Run after all owned leases have unwound, while the worker STA can still
    // dispatch COM calls and clean up any remaining runtime-owned proxies.
    internal static bool DrainSta()
    {
        try
        {
            SelectionWatcher.Pump();
            GC.Collect();
            var finalizers = Task.Run(GC.WaitForPendingFinalizers);
            while (!finalizers.IsCompleted) SelectionWatcher.WaitForMessages();
            finalizers.GetAwaiter().GetResult();
            Marshal.CleanupUnusedObjectsInCurrentContext();
            SelectionWatcher.Pump();
            return true;
        }
        catch (Exception e)
        {
            Console.Error.WriteLine($"Excel STA cleanup failed (0x{e.HResult:X8}).");
            return false;
        }
    }
}

[SupportedOSPlatform("windows")]
internal sealed class Com(ComScope owner, object value)
{
    // Only the application proxy created by ExcelWindow.Acquire has a frame.
    // All window-scoped properties MUST be resolved through that frame.
    internal Com Frame { get; set; } = null!;
    internal Com Book { get; set; } = null!;
    internal WorkbookIdentity BoundIdentity { get; set; }
    internal object Raw => value;
    internal ComScope Owner => owner;

    // Excel may expose Selection as a Range, a DrawingObject, a Point, etc.
    // QueryInterface has no localized names and does not execute a default property.
    internal bool Is(string iid)
    {
        Guid id = new(iid);
        nint unknown = Marshal.GetIUnknownForObject(value);
        try
        {
            int hr = Marshal.QueryInterface(unknown, ref id, out nint typed);
            if (typed != 0) Marshal.Release(typed);
            return hr == 0;
        }
        finally { Marshal.Release(unknown); }
    }

    // Excel's dispatch names and non-localized Formula/NumberFormat use US English.
    object? Dispatch(string name, BindingFlags flags, params object?[] args)
    {
        try
        {
            if(flags is BindingFlags.SetProperty or BindingFlags.InvokeMethod ||
               name.StartsWith("Add",StringComparison.OrdinalIgnoreCase) && !name.Equals("Address",StringComparison.OrdinalIgnoreCase) ||
               name.StartsWith("Create",StringComparison.OrdinalIgnoreCase))
                owner.BeforeWrite?.Invoke(name);
            return owner.Keep(value.GetType().InvokeMember(name, flags | BindingFlags.Public | BindingFlags.Instance,
                null, value, args, CultureInfo.GetCultureInfo(1033)));
        }
        catch (TargetInvocationException ex) when (ex.InnerException != null)
        {
            throw new InvalidOperationException($"Excel {name}: {ex.InnerException.Message} (0x{ex.InnerException.HResult:X8})", ex.InnerException);
        }
    }

    public object? Get(string name, params object?[] args) => Dispatch(name, BindingFlags.GetProperty | BindingFlags.InvokeMethod, args);
    public object? Call(string name, params object?[] args) => Dispatch(name, BindingFlags.InvokeMethod, args);
    public void Set(string name, object? val) => Dispatch(name, BindingFlags.SetProperty, val);
    public string Text(string name, params object?[] args) => Convert.ToString(Get(name, args), CultureInfo.InvariantCulture) ?? "";
    public int Int(string name) => Convert.ToInt32(Get(name), CultureInfo.InvariantCulture);
    public Com Object(string name, params object?[] args) => Maybe(name, args) ?? throw new InvalidOperationException($"Excel {name} is unavailable.");
    public Com? Maybe(string name, params object?[] args)
    {
        var obj = Get(name, args);
        if (obj == null) return null;
        if (!Marshal.IsComObject(obj)) throw new InvalidOperationException($"Excel {name} did not return an object.");
        return new Com(owner, obj);
    }

    public string Address() => Text("Address", false, false, 1);
    public Com Item(object index) => Object("Item", index);
    public Com Range(string a1) => Object("Range", a1);
}

[SupportedOSPlatform("windows")]
internal static class ExcelWindow
{
    [DllImport("user32.dll")] static extern bool IsWindowVisible(nint hwnd);
    [DllImport("user32.dll")] static extern bool IsIconic(nint hwnd);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(nint hwnd, StringBuilder cls, int capacity);
    delegate bool EnumProc(nint hwnd, nint data);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc callback, nint data);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(nint parent, EnumProc callback, nint data);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(nint window,out uint pid);
    [DllImport("user32.dll")] static extern nint GetAncestor(nint window, uint flags);

    internal static uint ProcessId(nint window) =>
        GetWindowThreadProcessId(window, out uint pid) != 0 ? pid : 0;

    internal static bool IsFrame(nint window, int process) =>
        process > 0 && IsClass(window, "XLMAIN") && ProcessId(window) == process;

    internal static nint RootWindow(nint window) => GetAncestor(window, 2 /* GA_ROOT */);

    internal static bool IsProbeWindow(nint window) => IsClass(window, "XLMAIN") && !IsIconic(window);

    // Enumeration is exclusive to the chooser and the newly opened /x instance.
    internal static List<nint> Windows(int? process)
    {
        List<nint> handles=[];
        EnumWindows((w,_)=>{
            if (IsWindowVisible(w) && IsClass(w,"XLMAIN") && (process==null || ProcessId(w)==process)) handles.Add(w);
            return true;
        },0);
        return handles;
    }
    [DllImport("oleacc.dll")] static extern int AccessibleObjectFromWindow(nint hwnd, uint id, ref Guid iid,
        [MarshalAs(UnmanagedType.IDispatch)] out object? result);

    static string ClassName(nint hwnd)
    {
        var b = new StringBuilder(64);
        return hwnd != 0 && GetClassName(hwnd, b, b.Capacity) > 0 ? b.ToString() : "";
    }

    static bool IsClass(nint hwnd, string name) => ClassName(hwnd) == name;

    static (uint Process, string Class, nint Parent) DescribeWindow(nint window) =>
        (ProcessId(window), ClassName(window), GetAncestor(window, 1 /* GA_PARENT */));

    // GA_ROOT is the Tauri host after SetParent. Stop at the nearest Excel
    // frame instead, and reject panes of another instance or a nested frame.
    internal static bool OwnsPane(nint frame, uint process, nint pane,
        Func<nint, (uint Process, string Class, nint Parent)> describe)
    {
        if (frame == 0 || process == 0) return false;
        for (int depth = 0; pane != 0 && depth < 64; depth++)
        {
            var node = describe(pane);
            if (node.Process != process || (depth == 0 && node.Class != "EXCEL7")) return false;
            if (node.Class == "XLMAIN") return pane == frame;
            pane = node.Parent;
        }
        return false;
    }

    internal static nint Target() => Target(out _);

    internal static nint Target(out string? expectedBook)
    {
        var key=Environment.GetEnvironmentVariable(BindingKey.Variable);
        nint target=BindingKey.Window(key);
        expectedBook=null;
        var file=Environment.GetEnvironmentVariable("EXCEL_SIDECAR_HWND_FILE");
        if (!string.IsNullOrEmpty(file))
        {
            using var stream=new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.ReadWrite | FileShare.Delete);
            using var reader=new StreamReader(stream);
            if (!nint.TryParse(reader.ReadLine(),out var pinned)) throw new InvalidOperationException(BindingKey.Lost);
            BindingKey.Require(target,key,pinned);
            expectedBook=reader.ReadLine();
        }
        if (!IsClass(target,"XLMAIN")) throw new InvalidOperationException(BindingKey.Lost);
        return target;
    }

    internal static Com Attach(ComScope owner, nint root)
    {
        if(Target(out var expected)!=root) throw new InvalidOperationException(BindingKey.Lost);
        var app=Acquire(owner,root);
        WorkbookAnchor.Authenticate(app,root);
        if(!string.IsNullOrEmpty(expected) && expected!=app.BoundIdentity.Name)
            throw new InvalidOperationException(BindingKey.Lost);
        return app;
    }

    // Acquisition is restricted to the explicit chooser/import and the
    // authenticated Attach above. No foreground or application-wide fallback.
    internal static Com Acquire(ComScope owner,nint root)
    {
        if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA)
            throw new InvalidOperationException("Excel COM requires an STA thread.");
        uint process = ProcessId(root);
        if (process == 0 || !IsClass(root, "XLMAIN"))
            throw new InvalidOperationException("Excel 窗口已经关闭或更换，请重新连接。");
        // OBJID_NATIVEOM on EXCEL7 returns Excel.Window for that specific instance.
        // No CreateObject, ROT fallback, file open, Save, or Quit.
        using var instance=System.Diagnostics.Process.GetProcessById(checked((int)process));
        if(!instance.ProcessName.Equals("EXCEL",StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException(BindingKey.Lost);
        nint child=0,hidden=0;
        EnumChildWindows(root, (w, _) =>
        {
            if (IsClass(w,"EXCEL7") && OwnsPane(root,process,w,DescribeWindow))
            {
                if(IsWindowVisible(w)) child=w;
                else if (hidden==0) hidden=w;
            }
            return child==0;
        }, 0);
        // A minimized SDI frame can hide its child. Keep the exact root,
        // process, native Window and workbook checks; never restore or refocus.
        if(child==0 && IsIconic(root)) child=hidden;
        if (child == 0) throw new InvalidOperationException("Excel 中尚无可用的工作簿窗口。");
        var iid = new Guid("00020400-0000-0000-C000-000000000046");
        int hr = AccessibleObjectFromWindow(child, 0xFFFFFFF0, ref iid, out var window);
        owner.Keep(window);
        if (hr < 0 || window == null)
            throw new InvalidOperationException($"无法连接 Excel (0x{hr:X8})，请退出单元格编辑模式并检查两个应用权限级别一致。");
        if (!OwnsPane(root,process,child,DescribeWindow))
            throw new InvalidOperationException("连接期间 Excel 窗口已经变化，请重新选择工作簿。");
        var frame=new Com(owner,window);
        if (frame.Int("Hwnd")!=unchecked((int)root)) throw new InvalidOperationException(BindingKey.Lost);
        var app=frame.Object("Application");
        app.Frame=frame;
        using (var temporary = new ComScope())
        {
            var sheet = new Com(temporary, frame.Raw).Object("ActiveSheet");
            app.Book = new Com(owner, sheet.Raw).Object("Parent");
        }
        app.BoundIdentity=WorkbookAnchor.Read(app.Book,root,null);
        if (instance.HasExited || app.BoundIdentity.Pid!=process) throw new InvalidOperationException(BindingKey.Lost);
        return app;
    }
}
