using System.Text;
using System.Text.Json;

namespace ExcelLive;

internal static class Program
{
    public static readonly JsonSerializerOptions Json = new() { PropertyNamingPolicy = JsonNamingPolicy.CamelCase };

    public static int Main(string[] args)
    {
        // A detached host provides pipes without a console. Setting a console
        // code page in that case can throw before the JSON loop ever starts.
        var utf8 = new UTF8Encoding(false);
        if (Console.IsInputRedirected)
            Console.SetIn(new StreamReader(Console.OpenStandardInput(), utf8, detectEncodingFromByteOrderMarks: true));
        else Console.InputEncoding = utf8;
        if (Console.IsOutputRedirected)
            Console.SetOut(new StreamWriter(Console.OpenStandardOutput(), utf8) { AutoFlush = true });
        else Console.OutputEncoding = utf8;
        if (args is not ["--mcp"] and not ["--mcp", "--pipe", _] and not ["--host", "--pipe", _] and not ["--watch"] and not ["--probe-anchor"] and not ["--list-workbooks"] and not ["--anchor" or "--import-anchor" or "--import" or "--retry-diagnosis" or "--checkpoint" or "--sample-style" or "--check-references" or "--locate-reference", _])
        {
            Console.Error.WriteLine("Usage: ExcelComBridge.exe --host --pipe <name> | --mcp --pipe <name> | --list-workbooks | --anchor <hwnd> | --import-anchor <local-copy> | --watch | --mcp | --import <local-copy> | --retry-diagnosis <hwnd> | --checkpoint <absolute-stem> | --sample-style <hwnd> | --check-references <hwnd> | --locate-reference <hwnd>");
            return 2;
        }

        using var stop = new CancellationTokenSource();
        if (!Console.IsInputRedirected)
            Console.CancelKeyPress += (_, e) => { e.Cancel = true; stop.Cancel(); };
        if (args is ["--host", "--pipe", var hostPipe]) return HostMode.RunHost(hostPipe, stop.Token);
        if (args is ["--mcp", "--pipe", var relayPipe]) return HostMode.RunRelay(relayPipe);
        AnchorRetry? retry=args[0] is "--anchor" or "--import-anchor" && Console.IsInputRedirected &&
            Environment.GetEnvironmentVariable("EXCEL_SIDECAR_RETRY")=="1" ? new AnchorRetry() : null;
        int result = 0;
        var worker = new Thread(() =>
        {
            try
            {
                if (args[0] == "--mcp") McpStdioServer.Run(stop.Token);
                else if (args[0]=="--probe-anchor")
                {
                    try { result=OperatingSystem.IsWindows() ? WorkbookAnchor.Probe() : 2; }
                    catch(Exception e)
                    {
                        int code=e.GetBaseException().HResult;
                        result=code==0 ? unchecked((int)0x80004005) : code;
                    }
                }
                else if (args[0]=="--sample-style")
                {
                    try
                    {
                        if (!OperatingSystem.IsWindows() || !Console.IsInputRedirected) throw new InvalidOperationException();
                        var window = SampleStyle.Window(args[1]);
                        var guard = StyleGuard.Parse(Console.ReadLine());
                        Console.WriteLine(JsonSerializer.Serialize(ExcelComClient.ReadStyle(window,guard),Json));
                    }
                    catch (Exception e)
                    {
                        // Never include raw COM, parser or validation messages.
                        string error = e is StyleUnavailable ? e.Message : SampleStyle.Failed;
                        Console.WriteLine(JsonSerializer.Serialize(new {ok=false,error},Json));
                        result=1;
                    }
                }
                else if (args[0] is "--list-workbooks" or "--anchor" or "--import-anchor")
                {
                    try
                    {
                        if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException("请使用 Windows 桌面 Excel。");
                        if (args[0]=="--list-workbooks") Console.WriteLine(JsonSerializer.Serialize(WorkbookAnchor.List(),Json));
                        else if(args[0]=="--anchor") WorkbookAnchor.Start(SampleStyle.Window(args[1]),stop.Token,retry);
                        else ExcelComClient.OpenCopy(args[1],stop.Token,retry);
                    }
                    catch(AnchorFailedException e) { Console.WriteLine(e.Packet); result=1; }
                    catch(Exception e) { Console.WriteLine(JsonSerializer.Serialize(new {error=e.Message},Json)); result=1; }
                }
                else if (args[0] is "--import" or "--retry-diagnosis" or "--checkpoint" or "--check-references" or "--locate-reference")
                {
                    try {
                        if(!OperatingSystem.IsWindows())throw new PlatformNotSupportedException("请使用 Windows 桌面 Excel。");
                        var response = args[0] switch
                        {
                            "--check-references" or "--locate-reference" when Console.IsInputRedirected =>
                                ExcelComClient.CheckReferences(SampleStyle.Window(args[1]),Console.ReadLine(),args[0]=="--locate-reference"),
                            "--check-references" or "--locate-reference" => throw new ArgumentException("引用检查需要经验证的原始选区。"),
                            "--import" => ExcelComClient.OpenCopy(args[1]),
                            "--retry-diagnosis" when Console.IsInputRedirected =>
                                ExcelComClient.RetryDiagnosis(SampleStyle.Window(args[1]), DiagnosisGuard.Parse(Console.ReadLine())),
                            "--retry-diagnosis" => throw new ArgumentException("重试需要上次工作副本的窗口、进程和路径。"),
                            _ => ExcelComClient.Checkpoint(args[1])
                        };
                        Console.WriteLine(JsonSerializer.Serialize(response,Json));
                    }
                    catch(Exception e) { Console.WriteLine(JsonSerializer.Serialize(new {error=e.Message},Json)); result=1; }
                }
                else if (OperatingSystem.IsWindows()) SelectionWatcher.Run(stop.Token);
                else throw new PlatformNotSupportedException("Selection tracking requires desktop Excel on Windows.");
            }
            catch (IOException) { /* Sidecar or MCP client closed its pipe. */ }
            catch (Exception e)
            {
                Console.Error.WriteLine(e.Message);
                result = 1;
            }
            finally
            {
                if (OperatingSystem.IsWindows() && !ComScope.DrainSta() && result == 0) result = 1;
            }
        }) { Name = "Excel STA" };
        if (OperatingSystem.IsWindows()) worker.SetApartmentState(ApartmentState.STA);
        if ((args[0] == "--watch" && Environment.GetEnvironmentVariable("EXCEL_SIDECAR_WATCH_PIPE") == "1") ||
            (args[0] is "--anchor" or "--import-anchor" && Console.IsInputRedirected))
        {
            new Thread(() =>
            {
                try
                {
                    if(retry!=null)
                    {
                        while(Console.In.ReadLine() is { } line) retry.Command(line);
                    }
                    else while(Console.In.Read()>=0) { }
                }
                catch (IOException) { }
                try { stop.Cancel(); } catch (ObjectDisposedException) { }
            }) { IsBackground = true, Name = "Parent pipe lifetime" }.Start();
        }
        worker.Start();
        worker.Join();
        return result;
    }
}
