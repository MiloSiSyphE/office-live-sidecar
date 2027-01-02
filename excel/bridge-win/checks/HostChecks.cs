// Offline checks for the single-STA host channel: wire protocol, serial queue, binding refusal, real named pipe.
using System.IO.Pipes;
using System.Text;
using System.Text.Json;
using ExcelLive;

internal static class HostChecks
{
    static int checks;
    static void Check(bool ok, string message) { if (!ok) throw new Exception("host check failed: " + message); checks++; }
    const string Id = "0000002a0123456789abcdef01234567"; // shaped like a real binding key, never used for COM

    static JsonElement Parse(string json) => JsonDocument.Parse(json).RootElement.Clone();
    static string Rpc(int id, string method = "ping") => JsonSerializer.Serialize(new { jsonrpc = "2.0", id, method });

    public static int Run()
    {
        checks = 0;
        Protocol();
        Queue();
        Channel().GetAwaiter().GetResult();
        Pipe().GetAwaiter().GetResult();
        Names();
        Console.WriteLine($"{checks} host checks passed.");
        return checks;
    }

    static void Protocol()
    {
        var env = HostProtocol.Parse(HostProtocol.Wrap(Id, Rpc(1)));
        Check(env.BindingId == Id && env.Rpc == Rpc(1), "envelope round trip");
        foreach (var bad in new[] { "", "{", "[]", """{"v":2,"bindingId":"x","line":"y"}""", """{"v":1,"line":"y"}""", """{"v":1,"bindingId":1,"line":"y"}""" })
        {
            try { HostProtocol.Parse(bad); Check(false, "bad envelope accepted: " + bad); } catch (FormatException) { Check(true, "bad envelope"); }
        }
        Check(HostProtocol.ToClient(HostProtocol.Ok("{\"jsonrpc\":\"2.0\",\"id\":1,\"result\":{}}"), Rpc(1)) == "{\"jsonrpc\":\"2.0\",\"id\":1,\"result\":{}}", "ok reply passes through");
        Check(HostProtocol.ToClient(HostProtocol.Ok(null), Rpc(1)) == null, "no reply for notifications");
        var err = Parse(HostProtocol.ToClient(HostProtocol.Fail("binding_stale", "旧绑定"), Rpc(7))!);
        Check(err.GetProperty("id").GetInt32() == 7 && err.GetProperty("error").GetProperty("data").GetProperty("code").GetString() == "binding_stale"
            && err.GetProperty("error").GetProperty("message").GetString() == "旧绑定", "host refusal becomes a JSON-RPC error with the request id");
        Check(HostProtocol.ToClient(HostProtocol.Fail("binding_stale", "x"), """{"jsonrpc":"2.0","method":"notifications/initialized"}""") == null, "a refused notification stays silent");
        Check(HostProtocol.ToClient("garbage", Rpc(3)) is { } g && Parse(g).GetProperty("error").GetProperty("data").GetProperty("code").GetString() == "host_error", "garbage reply");
    }

    static void Queue()
    {
        var queue = new SerialQueue();
        using var stop = new CancellationTokenSource();
        int owner = 0, active = 0, peak = 0, off = 0;
        var thread = new Thread(() => { owner = Environment.CurrentManagedThreadId; queue.Run(stop.Token); });
        thread.Start();
        var tasks = Enumerable.Range(0, 60).Select(i => Task.Run(() => queue.Submit(() =>
        {
            int now = Interlocked.Increment(ref active);
            peak = Math.Max(peak, now);
            if (Environment.CurrentManagedThreadId != owner) Interlocked.Increment(ref off);
            Thread.Sleep(1);
            Interlocked.Decrement(ref active);
            return i;
        }, CancellationToken.None))).ToArray();
        Task.WaitAll(tasks);
        Check(peak == 1 && off == 0, "every call runs on the one host thread, one at a time");
        Check(tasks.Select(t => t.Result).Order().SequenceEqual(Enumerable.Range(0, 60)), "every call returns its own result");
        using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
        Check(queue.Submit(() => 1, cancelled.Token).IsCanceled, "cancelled work never runs");
        queue.Complete(); thread.Join(2000);
        Check(!thread.IsAlive && queue.Submit(() => 1, CancellationToken.None).IsFaulted, "a closed queue refuses new work");
    }

    static async Task Channel()
    {
        var queue = new SerialQueue();
        using var stop = new CancellationTokenSource();
        var thread = new Thread(() => queue.Run(stop.Token)); thread.Start();
        int calls = 0;
        var gate = new ManualResetEventSlim(false);
        var channel = new HostChannel(Id, queue, rpc =>
        {
            Interlocked.Increment(ref calls);
            if (rpc.Contains("\"slow\"")) gate.Wait(5000);
            if (rpc.Contains("\"boom\"")) throw new InvalidOperationException("boom");
            return rpc.Contains("\"note\"") ? null : "{\"echo\":" + rpc + "}";
        });
        async Task<JsonElement> Call(string binding, string rpc) => Parse(await channel.HandleAsync(HostProtocol.Wrap(binding, rpc), CancellationToken.None));

        var ok = await Call(Id, Rpc(1));
        Check(ok.GetProperty("ok").GetBoolean() && calls == 1 && ok.GetProperty("line").GetString()!.Contains("\"id\":1"), "current binding is dispatched");
        var stale = await Call("ffffffff0123456789abcdef01234567", Rpc(2));
        Check(!stale.GetProperty("ok").GetBoolean() && stale.GetProperty("code").GetString() == "binding_stale" && calls == 1, "a stale bindingId is refused before dispatch");
        Check((await Call("", Rpc(3))).GetProperty("code").GetString() == "binding_stale", "an empty bindingId does not match a bound host");
        Check((await channel.HandleAsync("not json", CancellationToken.None)) is { } bad && Parse(bad).GetProperty("code").GetString() == "bad_request" && calls == 1, "malformed request refused");
        Check(Parse(await channel.HandleAsync(new string('x', HostProtocol.MaxLine + 1), CancellationToken.None)).GetProperty("code").GetString() == "bad_request", "oversized request refused");
        Check((await Call(Id, Rpc(4, "boom"))).GetProperty("code").GetString() == "host_error" && (await Call(Id, Rpc(5))).GetProperty("ok").GetBoolean(), "a failing call is reported and the host keeps serving");
        Check((await Call(Id, Rpc(6, "note"))).GetProperty("line").ValueKind == JsonValueKind.Null, "notifications produce no reply line");

        // Revoked while queued: the request behind a slow one must be refused at execution time.
        int before = calls;
        var slow = Call(Id, Rpc(7, "slow"));
        while (Volatile.Read(ref calls) == before) await Task.Delay(1);
        var queued = Call(Id, Rpc(8));
        await Task.Delay(30);
        channel.Invalidate();
        gate.Set();
        Check((await slow).GetProperty("ok").GetBoolean(), "the running call finishes");
        var refused = await queued;
        Check(refused.GetProperty("code").GetString() == "binding_stale" && calls == before + 1, "a binding revoked while queued is refused, not executed");
        Check((await Call(Id, Rpc(9))).GetProperty("code").GetString() == "binding_stale", "an invalidated host refuses even the old binding");
        channel.Bind("aaaaaaaa0123456789abcdef01234567");
        Check((await Call(Id, Rpc(10))).GetProperty("code").GetString() == "binding_stale" && (await Call("aaaaaaaa0123456789abcdef01234567", Rpc(11))).GetProperty("ok").GetBoolean(), "rebinding retires the old id and admits the new one");
        var unbound = new HostChannel(null, queue, _ => "{}");
        Check(Parse(await unbound.HandleAsync(HostProtocol.Wrap("", Rpc(12)), CancellationToken.None)).GetProperty("ok").GetBoolean(), "an unbound offline host accepts an empty binding (fixtures only)");
        queue.Complete(); thread.Join(2000);
    }

    static async Task Pipe()
    {
        var queue = new SerialQueue();
        using var stop = new CancellationTokenSource();
        var thread = new Thread(() => queue.Run(stop.Token)); thread.Start();
        var channel = new HostChannel(Id, queue, rpc => rpc);
        string name = "ec-" + Guid.NewGuid().ToString("N")[..8];
        using var server = new NamedPipeServerStream(name, PipeDirection.InOut, 1, PipeTransmissionMode.Byte, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
        var serve = Task.Run(async () => { await server.WaitForConnectionAsync(); await channel.ServeAsync(server, stop.Token); });
        using var client = new NamedPipeClientStream(".", name, PipeDirection.InOut, PipeOptions.CurrentUserOnly);
        client.Connect(5000);
        var utf8 = new UTF8Encoding(false);
        var reader = new StreamReader(client, utf8, false, 4096, leaveOpen: true);
        var writer = new StreamWriter(client, utf8, 4096, leaveOpen: true) { AutoFlush = true, NewLine = "\n" };
        writer.WriteLine(HostProtocol.Wrap(Id, Rpc(1)));
        Check(HostProtocol.ToClient(reader.ReadLine()!, Rpc(1)) == Rpc(1), "request and reply over a real CurrentUserOnly pipe");
        writer.WriteLine(HostProtocol.Wrap("ffffffff0123456789abcdef01234567", Rpc(2)));
        Check(Parse(HostProtocol.ToClient(reader.ReadLine()!, Rpc(2))!).GetProperty("error").GetProperty("data").GetProperty("code").GetString() == "binding_stale", "stale binding is refused over the pipe");
        client.Dispose();
        await serve.WaitAsync(TimeSpan.FromSeconds(5));
        Check(serve.IsCompletedSuccessfully, "host releases a client that disconnected");
        queue.Complete(); thread.Join(2000);
    }

    static void Names()
    {
        foreach (var good in new[] { "excel-live-0123abcd", "abcdefgh", "A_b-c_d1" }) Check(HostMode.ValidName(good), "pipe name accepted: " + good);
        foreach (var bad in new[] { "", "short", "../../etc/passwd", "a/b/c/d/e/f", "name with space", "excel-live-" + new string('a', 60), "pipe\\name\\x1" }) Check(!HostMode.ValidName(bad), "pipe name rejected: " + bad);
    }
}
