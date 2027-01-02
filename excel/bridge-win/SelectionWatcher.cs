using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text.Json;

namespace ExcelLive;

[SupportedOSPlatform("windows")]
internal static class SelectionWatcher
{
    [StructLayout(LayoutKind.Sequential)]
    struct MSG
    {
        public nint hwnd;
        public uint message;
        public nuint wParam;
        public nint lParam;
        public uint time;
        public int x, y;
        public uint lPrivate;
    }
    [DllImport("user32.dll", EntryPoint="PeekMessageW")] static extern bool PeekMessage(out MSG msg, nint hwnd, uint min, uint max, uint remove);
    [DllImport("user32.dll")] static extern bool TranslateMessage(ref MSG msg);
    [DllImport("user32.dll", EntryPoint="DispatchMessageW")] static extern nint DispatchMessage(ref MSG msg);
    [DllImport("user32.dll")] static extern uint MsgWaitForMultipleObjectsEx(uint count, nint handles, uint timeout, uint mask, uint flags);

    [DllImport("user32.dll")] static extern bool IsHungAppWindow(nint hwnd);
    [DllImport("user32.dll")] static extern short GetAsyncKeyState(int key);
    [DllImport("user32.dll")] static extern nint GetForegroundWindow();

    static bool CanRead(nint root) => ExcelWindow.IsProbeWindow(root) &&
        !IsHungAppWindow(root) && (GetAsyncKeyState(0x01) & 0x8000) == 0;

    internal static bool Pump()
    {
        while (PeekMessage(out var msg,0,0,0,1))
        {
            if (msg.message==0x12) return false;
            TranslateMessage(ref msg);
            DispatchMessage(ref msg);
        }
        return true;
    }

    internal static void WaitForMessages()
    {
        MsgWaitForMultipleObjectsEx(0, 0, 50, 0x04FF, 4);
        Pump();
    }

    public static void Run(CancellationToken stop)
    {
        string? last = null;
        const string busyMessage = "Excel 正在编辑或忙碌，结束后将自动恢复。已保留引用和草稿。";
        void Notify(string line)
        {
            if (last == line) return;
            Console.WriteLine(line);
            Console.Out.Flush();
            last = line;
        }

        while (!stop.IsCancellationRequested && Pump())
        {
            try
            {
                nint root = ExcelWindow.Target();
                if (!CanRead(root))
                {
                    MsgWaitForMultipleObjectsEx(0, 0, 50, 0x04FF, 4);
                    continue;
                }
                using var scope = new ComScope();
                var app = ExcelWindow.Attach(scope, root);
                last = null;
                var timing = new SelectionWatchTiming();
                long nextTarget = 0;
                while (!stop.IsCancellationRequested)
                {
                    if (!Pump()) return;
                    long now = Environment.TickCount64;
                    if (now >= nextTarget)
                    {
                        nextTarget = now + 150;
                        if (ExcelWindow.Target() != root) break;
                    }
                    nint front = GetForegroundWindow();
                    bool foreground = front != 0 && (front == root || front == ExcelWindow.RootWindow(root));
                    if (!CanRead(root)) timing.Pause(now);
                    else if (timing.Due(now, foreground))
                    {
                        using var batch = scope.Batch();
                        if (app.Get("Ready") is not true)
                        {
                            timing.Pause(now);
                            Notify(JsonSerializer.Serialize(new { @event = "selection_unavailable", message = busyMessage }, Program.Json));
                        }
                        else if (CanRead(root))
                        {
                            WorkbookAnchor.Verify(app, root);
                            if (!CanRead(root)) { timing.Pause(Environment.TickCount64); continue; }
                            var focus = ExcelComClient.FocusKey(app.Frame, app.Book.Raw);
                            if (timing.Observe(focus.Key, now))
                            {
                                var snapshot = ExcelComClient.Selection(app, root,
                                    acceptFocus: hasChart => CanRead(root) && hasChart == focus.Chart);
                                if (snapshot == null || !CanRead(root) ||
                                    ExcelComClient.FocusKey(app.Frame, app.Book.Raw) != focus)
                                    timing.Pause(Environment.TickCount64);
                                else
                                {
                                    string line = JsonSerializer.Serialize(snapshot, Program.Json);
                                    if (line != last) timing.Changed(now);
                                    Notify(line);
                                }
                            }
                        }
                    }
                    MsgWaitForMultipleObjectsEx(0, 0, 50, 0x04FF, 4);
                }
            }
            catch (Exception e) when (e is not IOException and not OutOfMemoryException)
            {
                if (stop.IsCancellationRequested) return;
                var state=ReferenceState.Error(e);
                Notify(JsonSerializer.Serialize(new { @event = "selection_unavailable", message = state.State=="busy" ?
                    busyMessage : e.Message }, Program.Json));
                stop.WaitHandle.WaitOne(650);
            }
        }
    }
}
