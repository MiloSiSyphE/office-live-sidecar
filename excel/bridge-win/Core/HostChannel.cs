// COM-free host channel: the wire protocol between the thin MCP relay and the single long-lived STA host,
// the serial queue that funnels every call onto that one thread, and the per-connection loop.
// Nothing here may touch COM (excel/scripts/com-boundary.py). The STA thread itself is created in HostMode.cs.
using System.Collections.Concurrent;
using System.Text;
using System.Text.Json;

namespace ExcelLive;

/// <summary>
/// One JSON object per line. Request {"v":1,"bindingId":"…","line":"<raw JSON-RPC line>"}.
/// Reply {"ok":true,"line":"<raw reply line or null>"} or {"ok":false,"code":"…","error":"…"}.
/// </summary>
internal static class HostProtocol
{
    public const int MaxLine = 4 * 1024 * 1024;
    public const int RpcHostError = -32001;

    public readonly record struct Envelope(string BindingId, string Rpc);

    public static string Wrap(string bindingId, string rpcLine) =>
        JsonSerializer.Serialize(new { v = 1, bindingId, line = rpcLine });

    public static Envelope Parse(string text)
    {
        try
        {
            using var doc = JsonDocument.Parse(text);
            var r = doc.RootElement;
            if (r.ValueKind != JsonValueKind.Object || !r.TryGetProperty("v", out var v) || v.ValueKind != JsonValueKind.Number || v.GetInt32() != 1
                || !r.TryGetProperty("bindingId", out var b) || b.ValueKind != JsonValueKind.String
                || !r.TryGetProperty("line", out var l) || l.ValueKind != JsonValueKind.String)
                throw new FormatException("无效的主机请求。");
            return new Envelope(b.GetString()!, l.GetString()!);
        }
        catch (JsonException) { throw new FormatException("无效的主机请求。"); }
    }

    public static string Ok(string? line) => JsonSerializer.Serialize(new { ok = true, line });
    public static string Fail(string code, string message) => JsonSerializer.Serialize(new { ok = false, code, error = message });

    /// <summary>Turns a host reply into the line the MCP client should see. Null means "say nothing" (a notification).</summary>
    public static string? ToClient(string hostReply, string rpcLine)
    {
        try
        {
            using var doc = JsonDocument.Parse(hostReply);
            var r = doc.RootElement;
            if (r.ValueKind == JsonValueKind.Object && r.TryGetProperty("ok", out var ok) && ok.ValueKind == JsonValueKind.True)
                return r.TryGetProperty("line", out var line) && line.ValueKind == JsonValueKind.String ? line.GetString() : null;
            string code = r.ValueKind == JsonValueKind.Object && r.TryGetProperty("code", out var c) && c.ValueKind == JsonValueKind.String ? c.GetString()! : "host_error";
            string message = r.ValueKind == JsonValueKind.Object && r.TryGetProperty("error", out var e) && e.ValueKind == JsonValueKind.String ? e.GetString()! : "主机不可用。";
            return RpcError(rpcLine, code, message);
        }
        catch (JsonException) { return RpcError(rpcLine, "host_error", "主机返回了无法识别的内容。"); }
    }

    /// <summary>A JSON-RPC error for the request in <paramref name="rpcLine"/>, or null when it has no id (a notification).</summary>
    public static string? RpcError(string rpcLine, string code, string message)
    {
        try
        {
            using var doc = JsonDocument.Parse(rpcLine);
            if (doc.RootElement.ValueKind != JsonValueKind.Object || !doc.RootElement.TryGetProperty("id", out var id)) return null;
            return JsonSerializer.Serialize(new { jsonrpc = "2.0", id = id.Clone(), error = new { code = RpcHostError, message, data = new { code } } });
        }
        catch (JsonException) { return null; }
    }
}

/// <summary>Runs submitted work one item at a time on whichever thread calls <see cref="Run"/>. That thread is the host STA.</summary>
internal sealed class SerialQueue
{
    readonly BlockingCollection<Action> items = new();

    public void Run(CancellationToken stop)
    {
        try { foreach (var item in items.GetConsumingEnumerable(stop)) item(); }
        catch (OperationCanceledException) { }
    }

    public void Complete() => items.CompleteAdding();

    public Task<T> Submit<T>(Func<T> work, CancellationToken ct)
    {
        var done = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        try
        {
            items.Add(() =>
            {
                if (ct.IsCancellationRequested) { done.TrySetCanceled(ct); return; }
                try { done.SetResult(work()); }
                catch (Exception e) { done.SetException(e); }
            }, ct);
        }
        catch (OperationCanceledException) { done.TrySetCanceled(ct); }
        catch (InvalidOperationException) { done.TrySetException(new IOException("主机正在关闭。")); }
        return done.Task;
    }
}

internal sealed class StaleBindingException() : InvalidOperationException("绑定已变化或已失效，请重新连接工作簿。");

/// <summary>
/// Serves one client connection. The binding is checked when a request arrives AND again on the host thread right
/// before dispatch, so a binding that is revoked while a request waits in the queue is refused, not executed.
/// </summary>
internal sealed class HostChannel(string? expectedBindingId, SerialQueue queue, Func<string, string?> dispatch)
{
    static readonly UTF8Encoding Utf8 = new(false);
    volatile string expected = expectedBindingId ?? "";
    volatile bool revoked;

    public string Expected => expected;
    /// <summary>Accepts a newly pinned binding and re-opens the channel for it.</summary>
    public void Bind(string bindingId) { expected = bindingId; revoked = false; }
    /// <summary>The pinned workbook is gone. Everything is refused until Bind is called.</summary>
    public void Invalidate() => revoked = true;

    bool Current(string id) => !revoked && id == expected;

    public async Task<string> HandleAsync(string line, CancellationToken ct)
    {
        if (line.Length > HostProtocol.MaxLine) return HostProtocol.Fail("bad_request", "请求过大。");
        HostProtocol.Envelope env;
        try { env = HostProtocol.Parse(line); }
        catch (FormatException e) { return HostProtocol.Fail("bad_request", e.Message); }
        if (!Current(env.BindingId)) return HostProtocol.Fail("binding_stale", new StaleBindingException().Message);
        try
        {
            string? reply = await queue.Submit(() =>
            {
                if (!Current(env.BindingId)) throw new StaleBindingException();
                return dispatch(env.Rpc);
            }, ct);
            return HostProtocol.Ok(reply);
        }
        catch (StaleBindingException e) { return HostProtocol.Fail("binding_stale", e.Message); }
        catch (OperationCanceledException) { return HostProtocol.Fail("cancelled", "主机已关闭。"); }
        catch (IOException e) { return HostProtocol.Fail("closing", e.Message); }
        catch (Exception e) { return HostProtocol.Fail("host_error", e.Message); }
    }

    public async Task ServeAsync(Stream stream, CancellationToken ct)
    {
        using var reader = new StreamReader(stream, Utf8, false, 4096, leaveOpen: true);
        using var writer = new StreamWriter(stream, Utf8, 4096, leaveOpen: true) { AutoFlush = true, NewLine = "\n" };
        try
        {
            while (!ct.IsCancellationRequested && await reader.ReadLineAsync(ct) is { } line)
            {
                if (line.Length == 0) continue;
                await writer.WriteLineAsync(await HandleAsync(line, ct));
            }
        }
        catch (Exception e) when (e is IOException or OperationCanceledException or ObjectDisposedException) { }
    }
}
