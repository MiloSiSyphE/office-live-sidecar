using System.Diagnostics;
using System.Globalization;
using System.Text.Json;
using Microsoft.Win32;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    static string ExcelPath()
    {
        foreach (var view in new[] { RegistryView.Registry64,RegistryView.Registry32 })
        {
            using var hive=RegistryKey.OpenBaseKey(RegistryHive.LocalMachine,view);
            using var key=hive.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe");
            var path=(key?.GetValue(null) as string)?.Trim('"');
            if(path!=null && Path.IsPathFullyQualified(path) && Path.GetFileName(path).Equals("excel.exe",StringComparison.OrdinalIgnoreCase) && File.Exists(path))return path;
        }
        foreach(var loc in new[]{Environment.SpecialFolder.ProgramFiles,Environment.SpecialFolder.ProgramFilesX86})
        foreach(var rel in new[]{@"Microsoft Office\root\Office16",@"Microsoft Office\Office16",@"Microsoft Office\Office15"})
        {
            string path=Path.Combine(Environment.GetFolderPath(loc),rel,"EXCEL.EXE");
            if(Path.IsPathFullyQualified(path) && File.Exists(path)) return path;
        }
        throw new InvalidOperationException("未找到桌面版 Microsoft Excel。副本已保留。");
    }

    static void Progress(string progress) => Console.WriteLine(JsonSerializer.Serialize(new {progress},Program.Json));

    // Start a visible, independent Excel window using Excel's own trust policy.
    // Do not use an AutomationSecurity override, disable Protected View or open
    // a document through an arbitrary file association.
    public static object OpenCopy(string path, CancellationToken? hold=null, AnchorRetry? retry=null)
    {
        string reportedPath=path;
        if(path.StartsWith(@"\\?\",StringComparison.Ordinal) && path.Length>7 && char.IsAsciiLetter(path[4]) && path[5]==':')
            path=path[4..];
        if(!Path.IsPathFullyQualified(path) || path.StartsWith(@"\\") ||
           Path.GetExtension(path).ToLowerInvariant() is not (".xlsx" or ".xlsm" or ".xlsb" or ".xls") || !File.Exists(path))
            throw new ArgumentException("需要已复制到本机的 Excel 工作簿。");
        path=Path.GetFullPath(path);
        // Launch the resolved executable without passing the bridge's redirected streams to Excel.
        var start=new ProcessStartInfo(ExcelPath()) { UseShellExecute=true };
        start.ArgumentList.Add("/x");
        start.ArgumentList.Add(path);
        Progress("正在用桌面 Excel 打开工作副本");
        using var instance=Process.Start(start) ?? throw new InvalidOperationException("Excel 未能启动。");
        long deadline=Environment.TickCount64+90000;
        bool notified=false;
        while (Environment.TickCount64<deadline)
        {
            if(instance.HasExited)throw new InvalidOperationException("Excel 已退出，无法连接工作副本。请检查 Excel 打开提示。");
            foreach(nint hwnd in ExcelWindow.Windows(instance.Id))
            {
                using var owned=new ComScope();
                Com app,book;
                try
                {
                    app=ExcelWindow.Acquire(owned,hwnd);
                    CheckWindow(app,hwnd);
                    book=app.Book;
                    if(!string.Equals(book.Text("FullName"),path,StringComparison.OrdinalIgnoreCase)) continue;
                }
                catch(Exception e) when (e is not OutOfMemoryException) { continue; }
                var client=new ExcelComClient(owned,app,book,JsonSerializer.SerializeToElement(new {}));
                var report=client.ImportReport(reportedPath,hwnd,instance.Id);
                // A long scan leaves time to close the copy or change the active
                // workbook. Only hand this exact Excel process/window to the host.
                if(instance.HasExited || !ExcelWindow.IsFrame(hwnd,instance.Id))
                    throw new InvalidOperationException("检查期间 Excel 窗口已经关闭或更换，未连接工作副本。");
                CheckWindow(app,hwnd);
                if(!string.Equals(app.Book.Text("FullName"),path,StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("检查期间工作簿路径已变化，未连接工作副本。");
                if(hold.HasValue) WorkbookAnchor.Hold(app,hwnd,report,hold.Value,retry);
                return report;
            }
            if(!notified && Environment.TickCount64>deadline-82000)
            {
                Progress("等待 Excel 打开副本，请查看是否有受保护视图或密码提示");
                notified=true;
            }
            Thread.Sleep(250);
        }
        throw new TimeoutException("等待 Excel 工作副本超时，未扫描其他工作簿。请检查文件保护状态。");
    }

    // Never launch another Excel window or open the path during a retry.
    public static object RetryDiagnosis(nint hwnd, DiagnosisGuard guard)
    {
        string path = guard.Path;
        if (path.StartsWith(@"\\?\",StringComparison.Ordinal) && path.Length>7 && char.IsAsciiLetter(path[4]) && path[5]==':')
            path = path[4..];
        // The chosen original can be unsaved or backed by a cloud URL.
        // Use its name only as an equality guard, never as a file to open.
        if (!ExcelWindow.IsFrame(hwnd,guard.ExcelPid))
            throw new InvalidOperationException("上次绑定的 Excel 窗口已关闭或更换，无法重试。");
        using var owned = new ComScope();
        var app = ExcelWindow.Attach(owned,hwnd);
        Com RequirePinnedWorkbook()
        {
            CheckWindow(app,hwnd);
            var active = app.Book;
            if (!ExcelWindow.IsFrame(hwnd,guard.ExcelPid) || !string.Equals(active.Text("FullName"),path,StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("上次绑定的工作簿已失效，请重新选择。");
            return active;
        }
        var client = new ExcelComClient(owned,app,RequirePinnedWorkbook(),JsonSerializer.SerializeToElement(new {}));
        var report = client.ImportReport(guard.Path,hwnd,guard.ExcelPid);
        RequirePinnedWorkbook();
        var output=JsonSerializer.SerializeToNode(report,Program.Json)!.AsObject();
        output["bindingId"]=app.BoundIdentity.BindingId;
        output["workbookId"]=app.BoundIdentity.Stamp;
        output["name"]=app.BoundIdentity.Name;
        return output;
    }

    internal static object InspectChosen(Com app,nint root)
    {
        var client=new ExcelComClient(app.Owner,app,app.Book,JsonSerializer.SerializeToElement(new {}));
        return client.ImportReport(app.BoundIdentity.FullName,root,checked((int)app.BoundIdentity.Pid));
    }

    object ImportReport(string path,nint hwnd,int excelPid)
    {
        int sheets=0,tables=0,pivots=0,charts=0;
        long formulas=0,issues=0;
        var failures = new List<DiagnosisFailure>();
        var results=new List<object>();
        var visibility=JsonSerializer.SerializeToElement(Array.Empty<VisibilityResult>());
        void Collect(string label,string sheet,Action action)
        {
            try { action(); }
            catch (Exception e) { failures.Add(DiagnosisFailure.From(label,sheet,e)); }
        }
        Progress("正在解析工作表、表格、图表与透视表");
        Collect("工作表清单","工作簿",() =>
        {
            sheets=book.Object("Sheets").Int("Count");
            Collect("独立图表","工作簿",()=>charts+=book.Object("Charts").Int("Count"));
            var tabs=book.Object("Worksheets");
            int count=tabs.Int("Count");
            for(int i=1;i<=count;i++)
            {
                using var lease=scope.Batch();
                Collect("工作表对象",$"第 {i} 张工作表",() =>
                {
                    var tab=tabs.Item(i);
                    string name=tab.Text("Name");
                    Collect("表格清单",name,()=>tables+=tab.Object("ListObjects").Int("Count"));
                    Collect("透视表清单",name,()=>pivots+=tab.Object("PivotTables").Int("Count"));
                    Collect("图表清单",name,()=>charts+=tab.Object("ChartObjects").Int("Count"));
                });
            }
        });
        Collect("工作簿诊断","工作簿",() =>
        {
            var audit=JsonSerializer.SerializeToElement(Diagnose(sheet=>Progress("正在检查 "+sheet),failures),Program.Json);
            visibility=audit.GetProperty("visibility");
            formulas=audit.GetProperty("formulaCount").GetInt64();
            issues=audit.GetProperty("total").GetInt64();
            var samples=audit.GetProperty("findings").EnumerateArray()
                .GroupBy(v=>v.GetProperty("kind").GetString()).Select(g=>g.First())
                .OrderBy(v=>v.GetProperty("kind").GetString() switch {
                    "broken_reference" or "cell_error" or "circular_reference" => 0,
                    "possible_hardcoded_override"=>1, _=>2 });
            foreach(var item in samples.Take(8))
                results.Add(new{sheet=item.GetProperty("sheet").GetString()??"工作簿",address=item.GetProperty("address").GetString()??"",kind=item.GetProperty("kind").GetString()});
        });
        string warning = failures.Count == 0 ? "" : $"{failures.Count} 项未完成，统计仅覆盖已检查范围。" +
            string.Join(" ",failures.Take(3).Select(f=>$"{f.Sheet} · {f.Item}：{f.Reason}"));
        return new {name=Path.GetFileName(path),path,excelPid,sheets,tables,charts,pivots,formulas,issues,findings=results,
            partial=failures.Count>0,failures,visibility,warning,targetHwnd=hwnd.ToString(CultureInfo.InvariantCulture)};
    }
}
