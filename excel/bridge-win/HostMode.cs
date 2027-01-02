using System.IO.Pipes;
using System.Text;
using System.Text.Json;

namespace ExcelLive;

/// <summary>
/// `--host --pipe &lt;name&gt;`: ONE long-lived STA thread executes every MCP call, fed by a CurrentUserOnly named pipe.
/// `--mcp --pipe &lt;name&gt;`: a thin stdio relay for Claude with no COM of its own. The host still authenticates
/// the workbook through the ROT anchor before using the Excel server's COM objects.
/// The legacy `--mcp` (no pipe) path in Program.cs is unchanged.
/// </summary>
internal static class HostMode
{
    static readonly UTF8Encoding Utf8 = new(false);

    // Pipe names are handed to us by the sidecar. Keep them to a plain token so they can never form a path.
    internal static bool ValidName(string name) =>
        name.Length is >= 8 and <= 64 && name.All(c => char.IsAsciiLetterOrDigit(c) || c is '-' or '_');

    public static int RunHost(string pipe, CancellationToken stop)
    {
        if (!ValidName(pipe)) { Console.Error.WriteLine("无效的管道名称。"); return 2; }
        using var cts = CancellationTokenSource.CreateLinkedTokenSource(stop);
        var queue = new SerialQueue();
        var channel = new HostChannel(Environment.GetEnvironmentVariable(BindingKey.Variable), queue, McpStdioServer.Handle);
        NamedPipeServerStream Listen() => new(pipe, PipeDirection.InOut, NamedPipeServerStream.MaxAllowedServerInstances,
            PipeTransmissionMode.Byte, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
        var next = Listen(); // listening before the ready line, so a client can never race a missing pipe
        int result = 0;
        var sta = new Thread(() =>
        {
            try { queue.Run(cts.Token); }
            finally
            {
                if (OperatingSystem.IsWindows() && !ComScope.DrainSta()) result = 1;
            }
        }) { Name = "Excel Host STA" };
        if (OperatingSystem.IsWindows()) sta.SetApartmentState(ApartmentState.STA);
        sta.Start();

        var accept = Task.Run(async () =>
        {
            try
            {
                while (!cts.IsCancellationRequested)
                {
                    await next.WaitForConnectionAsync(cts.Token);
                    var connected = next;
                    next = Listen();
                    _ = Task.Run(async () =>
                    {
                        try { await channel.ServeAsync(connected, cts.Token); }
                        finally { connected.Dispose(); }
                    });
                }
            }
            catch (OperationCanceledException) { }
            catch (IOException) { result = 1; cts.Cancel(); }
        });

        Console.WriteLine(JsonSerializer.Serialize(new { @event = "host_ready", pipe }));
        Console.Out.Flush();

        // stdin belongs to the sidecar. {"op":"bind"|"invalidate"} updates the binding; EOF means shut down.
        var control = new Thread(() =>
        {
            try
            {
                while (Console.In.ReadLine() is { } line)
                {
                    try
                    {
                        using var doc = JsonDocument.Parse(line);
                        var r = doc.RootElement;
                        string? op = r.ValueKind == JsonValueKind.Object && r.TryGetProperty("op", out var o) && o.ValueKind == JsonValueKind.String ? o.GetString() : null;
                        if (op == "invalidate") channel.Invalidate();
                        else if (op == "bind" && r.TryGetProperty("bindingId", out var id) && id.ValueKind == JsonValueKind.String) channel.Bind(id.GetString()!);
                    }
                    catch (JsonException) { /* not a control line */ }
                }
            }
            catch (IOException) { }
            try { cts.Cancel(); } catch (ObjectDisposedException) { }
        }) { IsBackground = true, Name = "Host control" };
        control.Start();

        sta.Join();
        queue.Complete();
        cts.Cancel();
        try { accept.Wait(2000); } catch (AggregateException) { }
        next.Dispose();
        return result;
    }

    public static int RunRelay(string pipe)
    {
        if (!ValidName(pipe)) { Console.Error.WriteLine("无效的管道名称。"); return 2; }
        string binding = Environment.GetEnvironmentVariable(BindingKey.Variable) ?? "";
        var client = new NamedPipeClientStream(".", pipe, PipeDirection.InOut, PipeOptions.CurrentUserOnly);
        try
        {
            try { client.Connect(12000); }
            catch (Exception e) when (e is TimeoutException or IOException or UnauthorizedAccessException)
            {
                Console.Error.WriteLine("无法连接 Sidecar 主机。");
                return 1;
            }
            return Relay(client, binding);
        }
        catch (Exception e) when (e is IOException or ObjectDisposedException) { return 1; }
        finally { try { client.Dispose(); } catch (IOException) { } }
    }

    // The host closing the pipe must end the relay cleanly (exit 1), never crash it.
    static int Relay(NamedPipeClientStream client, string binding)
    {
        var reader = new StreamReader(client, Utf8, false, 4096, leaveOpen: true);
        var writer = new StreamWriter(client, Utf8, 4096, leaveOpen: true) { AutoFlush = true, NewLine = "\n" };
        while (Console.ReadLine() is { } line)
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            string? reply = null;
            try
            {
                writer.WriteLine(HostProtocol.Wrap(binding, line));
                reply = reader.ReadLine();
            }
            catch (Exception e) when (e is IOException or ObjectDisposedException) { }
            if (reply == null)
            {
                if (HostProtocol.RpcError(line, "closing", "Sidecar 主机已关闭。") is { } closed) { Console.WriteLine(closed); Console.Out.Flush(); }
                return 1;
            }
            if (HostProtocol.ToClient(reply, line) is { } output) { Console.WriteLine(output); Console.Out.Flush(); }
        }
        return 0;
    }
}
