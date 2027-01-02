using System.Diagnostics;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    // This path never resolves a workbook by path or falls back to a different
    // Excel window. Its stdin guard is checked again before the response leaves.
    internal static StyleResult ReadStyle(nint hwnd, StyleGuard guard)
    {
        int pid = checked((int)ExcelWindow.ProcessId(hwnd));
        if (!ExcelWindow.IsFrame(hwnd,pid)) throw new InvalidOperationException();
        using var process = Process.GetProcessById(pid);
        if (!string.Equals(process.ProcessName,"EXCEL",StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException();
        using var owner = new ComScope();
        var excel = ExcelWindow.Attach(owner, hwnd);
        Com Current()
        {
            CheckWindow(excel,hwnd);
            if (!ExcelWindow.IsFrame(hwnd,pid) || process.HasExited) throw new InvalidOperationException();
            var workbook = excel.Book;
            var sheet = excel.Frame.Object("ActiveSheet");
            var chart = excel.Frame.Maybe("ActiveChart");
            if (chart==null)
            {
                var selected = excel.Frame.Object("Selection");
                if (IsChartElement(selected)) throw new StyleUnavailable("Excel 图表选区正在变化，请重试。");
                WorkbookAnchor.RequireOwner(selected,workbook.Raw);
                if (selected.Is(RangeId))
                {
                    if (selected.Object("Areas").Int("Count")!=1)
                        throw new StyleUnavailable("请只选择一个连续区域，包含表头和几行数据。");
                    if (guard.Matches(workbook.Text("Name"),sheet.Text("Name"),selected.Address(),"")) return selected;
                    throw new InvalidOperationException();
                }
                chart = SelectedChart(selected, out _);
            }
            if (chart!=null)
            {
                WorkbookAnchor.RequireOwner(chart,workbook.Raw);
                var frame = chart.Object("Parent");
                if (frame.Is(FrameId) && guard.Matches(workbook.Text("Name"),sheet.Text("Name"),"",frame.Text("Name"))
                    && frame.Object("Parent").Text("Name")==sheet.Text("Name")) return chart;
            }
            throw new InvalidOperationException();
        }
        var source=Current();
        var output=guard.Address.Length==0 ? ReadChartStyle(source) : ReadRangeStyle(source);
        _ = Current();
        CheckWindow(excel,hwnd);
        return output;
    }

    static StyleResult ReadChartStyle(Com chart)
    {
        if (chart.Maybe("PivotLayout")!=null) throw new StyleUnavailable("请改选普通图表，暂不从透视图提取配色。");
        var entries=chart.Object("SeriesCollection");
        int count=entries.Int("Count");
        var series=new StyleSeries[Math.Min(count,SampleStyle.MaxSeries)];
        for(int i=0;i<series.Length;i++)
        {
            using var batch=chart.Owner.Batch();
            var entry=entries.Item(i+1);
            string? color=Probe<string?>(() =>
            {
                string? part=VisualRules.SeriesLayer(entry.Int("ChartType"));
                if (part==null) return null;
                var layer=entry.Object("Format").Object(part);
                if(layer.Int("Visible")!=-1 || (part=="Fill" && layer.Int("Type")!=1)) return null;
                return SampleStyle.ReadRgb(layer.Object("ForeColor").Get("RGB"));
            });
            series[i]=new(Probe(()=>entry.Text("Name"),""),color);
        }
        return SampleStyle.Chart(series,count>series.Length);
    }

    static StyleFace ReadFace(Com cell,bool header)
    {
        var displayed = Probe(()=>cell.Maybe("DisplayFormat")) ?? cell;
        var font=displayed.Object("Font");
        string? name=Probe(()=>font.Text("Name"));
        double size=Probe(()=>Convert.ToDouble(font.Get("Size")));
        int? points=size is >=6 and <=48 && size==Math.Truncate(size) ? (int)size : null;
        if(!header) return new(name,points);
        static string? Color(Com target) => SampleStyle.ReadRgb(target.Get("Color"));
        string? bg=Probe(()=>
        {
            var interior=displayed.Object("Interior");
            return interior.Int("Pattern")==1 ? Color(interior) : null;
        });
        return new(name,points,Probe(()=>font.Get("Bold")) as bool?,bg,Probe(()=>Color(font)));
    }

    static StyleResult ReadRangeStyle(Com selected)
    {
        bool single=selected.Object("Rows").Int("Count")==1 && selected.Object("Columns").Int("Count")==1;
        var first=selected.Object("Cells").Object("Item",1,1);
        var table=Probe(()=>first.Maybe("ListObject"));
        var area=single ? table?.Object("Range") ?? first.Object("CurrentRegion") : selected;
        bool structured=table!=null && table.Get("ShowHeaders") is true &&
            area.Int("Row")==table.Object("HeaderRowRange").Int("Row");
        int totalRows=area.Object("Rows").Int("Count"), totalCols=area.Object("Columns").Int("Count");
        int h=Math.Min(totalRows,SampleStyle.MaxRows), w=Math.Min(totalCols,SampleStyle.MaxCols);
        var sample=area.Object("Resize",h,w);
        var cells=sample.Object("Cells");
        // One bounded Value2 request, never Formula, FormulaLocal, Text, or
        // UsedRange. Keep data in memory only, and discard it after typing.
        object? values=sample.Get("Value2");
        var columns=new StyleColumn[w];
        var headers=new List<StyleFace>();
        var body=new List<StyleFace>();
        for (int j=0;j<w;j++)
        {
            string label=Cells.At(values,0,j) as string ?? "";
            bool numeric=false, populated=false;
            for(int i=1;i<h;i++)
            {
                object? datum=Cells.At(values,i,j);
                if (datum!=null && datum is not "") populated=true;
                if (datum is double or int or decimal && Cells.Error(datum)==null) numeric=true;
            }
            using var batch=area.Owner.Batch();
            string? code=numeric ? Probe(()=>cells.Object("Item",2,j+1).Object("Resize",h-1,1).Get("NumberFormat") as string) : null;
            columns[j]=new(label,numeric,code);
            if (label.Length==0) continue;
            // A few evenly spaced style reads avoid hundreds of round trips
            // for large selections. Number formats above still use all columns.
            if (w>5 && j!=0 && j!=w/4 && j!=w/2 && j!=3*w/4 && j!=w-1) continue;
            headers.Add(Probe(()=>ReadFace(cells.Object("Item",1,j+1),true)));
            if (populated)
            {
                for(int i=1;i<h;i++)
                    if (Cells.At(values,i,j) is not null and not "")
                    {
                        body.Add(Probe(()=>ReadFace(cells.Object("Item",i+1,j+1),false)));
                        break;
                    }
            }
        }
        return SampleStyle.Range(h,columns,headers.ToArray(),body.ToArray(),structured,h<totalRows || w<totalCols);
    }
}
