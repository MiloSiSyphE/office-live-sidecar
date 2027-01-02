using System.Globalization;
using System.Runtime.InteropServices;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    const string RangeId = "00020846-0000-0000-c000-000000000046";
    const string FrameId = "000208cf-0000-0000-c000-000000000046";
    const string ChartAreaId = "000208cc-0000-0000-c000-000000000046";
    const string PointId = "0002086a-0000-0000-c000-000000000046";
    const string SeriesId = "0002086b-0000-0000-c000-000000000046";
    const string SlicerId = "000244c8-0000-0000-c000-000000000046";

    // Optional metadata is not available on every Excel build or object type.
    // Never use this helper to suppress an exception from a write.
    static T Probe<T>(Func<T> read, T fallback = default!)
    {
        try { return read(); }
        catch (Exception e) when (e is InvalidOperationException or MissingMemberException or COMException or ArgumentException or InvalidCastException)
        { return fallback; }
    }

    static string Clip(string value, int limit = 160)
    {
        if (value.Length <= limit) return value;
        return value[..(char.IsHighSurrogate(value[limit - 1]) ? limit - 1 : limit)];
    }

    static string[] SampleNames(Com? items, int limit = 12, string key = "Name")
    {
        if (items == null) return [];
        var result = new List<string>();
        int count = Math.Min(limit, items.Int("Count"));
        for (int i=1;i<=count;i++) result.Add(Clip(items.Item(i).Text(key)));
        return result.ToArray();
    }

    static object? RangeObject(Com first)
    {
        var cell = first.Object("Cells").Object("Item",1,1);
        var p = Probe(() => cell.Maybe("PivotTable"));
        if (p != null)
        {
            string[] Fields(string key) => Probe(() => SampleNames(p.Object(key)), []);
            var pc = Probe(() => cell.Maybe("PivotCell"));
            var source = Probe(() => p.Get("SourceData") as string);
            return new {
                kind = "pivotTable", id = ObjectStamp(p,"pivotTable"), name = p.Text("Name"), range = p.Object("TableRange2").Address(),
                source = source == null ? null : Clip(source,300),
                rowFields = Fields("RowFields"), columnFields = Fields("ColumnFields"),
                dataFields = Fields("DataFields"), pageFields = Fields("PageFields"),
                rowItems = Probe(() => SampleNames(pc?.Object("RowItems")), []),
                columnItems = Probe(() => SampleNames(pc?.Object("ColumnItems")), []),
                part = Probe(() => pc?.Object("DataField").Text("Name")) ?? Probe(() => pc?.Object("PivotField").Text("Name"))
            };
        }
        var table = Probe(() => cell.Maybe("ListObject"));
        if (table == null) return null;
        return new {
            kind = "table", id = ObjectStamp(table,"table"), name = table.Text("Name"), range = table.Object("Range").Address(),
            dataFields = Probe(() => SampleNames(table.Object("ListColumns"),20), []),
            part = Probe(() => table.Object("ListColumns").Item(cell.Int("Column")-table.Object("Range").Int("Column")+1).Text("Name"))
        };
    }

    static int? Locate(Com items, Com needle, int max)
    {
        int count = Math.Min(max,items.Int("Count"));
        for (int i=1;i<=count;i++)
        {
            using var lease = items.Owner.Batch();
            if (ReferenceEquals(items.Item(i).Raw,needle.Raw)) return i;
        }
        return null;
    }

    static object ChartSelection(Com chart, Com? selected, int? savedSeries = null, int? savedPoint = null)
    {
        var parent = chart.Object("Parent");
        bool embedded = parent.Is(FrameId);
        var pivot = Probe(() => chart.Maybe("PivotLayout")?.Object("PivotTable"));
        var entries = Probe(() => chart.Maybe("SeriesCollection"));
        int count = Probe(() => entries?.Int("Count") ?? 0);
        var series = new List<object>();
        for (int i=1;i<=Math.Min(8,count);i++)
        {
            using var lease = chart.Owner.Batch();
            var line = Probe(() => entries?.Item(i));
            if (line == null) continue;
            series.Add(new { index=i, name=Clip(Probe(()=>line.Text("Name"),"")),
                points=Probe(()=>line.Object("Points").Int("Count")),
                formula=Clip(Probe(()=>line.Text("Formula"),""),360) });
        }
        int? seriesIndex = null, pointIndex = null;
        string? part = null;
        if (selected != null)
        {
            bool point = selected.Is(PointId);
            bool isSeries = !point && selected.Is(SeriesId);
            part = point ? "point" : isSeries ? "series" : null;
            if (entries != null && part != null)
            {
                var picked = point ? Probe(() => selected.Maybe("Parent")) : selected;
                if (picked != null)
                {
                    seriesIndex = Probe(() => Locate(entries, picked, 64));
                    if (point && seriesIndex != null)
                        pointIndex = Probe(() => Locate(picked.Object("Points"), selected, 128));
                }
                // Some Office builds do not expose a usable Point.Parent.
                if (point && seriesIndex == null)
                    for (int i = 1; i <= Math.Min(count, 8); i++)
                    {
                        using var lease = chart.Owner.Batch();
                        pointIndex = Probe(() => Locate(entries.Item(i).Object("Points"), selected, 32));
                        if (pointIndex != null) { seriesIndex = i; break; }
                    }
            }
        }
        else if (savedSeries is > 0 && savedSeries <= count)
        {
            seriesIndex = savedSeries;
            pointIndex = savedPoint is > 0 ? savedPoint : null;
            part = pointIndex != null ? "point" : "series";
        }
        return new {
            kind = !embedded ? "chartSheet" : pivot != null ? "pivotChart" : "chart",
            name = embedded ? parent.Text("Name") : chart.Text("Name"),
            id = embedded ? ObjectStamp(parent,"chart") : SheetStamp(chart),
            title = Probe(()=>chart.Get("HasTitle") is true ? Clip(chart.Object("ChartTitle").Text("Text")) : null),
            chartType = Probe(()=>chart.Int("ChartType")),
            range = embedded ? Probe(()=>parent.Object("TopLeftCell").Address()+":"+parent.Object("BottomRightCell").Address()) : null,
            pivotName = Probe(()=>pivot?.Text("Name")), pivotSheet = Probe(()=>pivot?.Object("Parent").Text("Name")),
            series, seriesCount=count, part, seriesIndex, pointIndex
        };
    }

    static Com? SelectedShape(Com sel)
    {
        if (sel.Is(SlicerId)) return sel.Object("Shape");
        if (sel.Is("00024439-0000-0000-c000-000000000046")) return sel;
        var shapes=sel.Is("0002443b-0000-0000-c000-000000000046") ? sel : Probe(()=>sel.Maybe("ShapeRange"));
        if (shapes == null) return null;
        if (shapes.Int("Count") != 1) throw new InvalidOperationException("请仅选择一个图形或图表。");
        return shapes.Item(1);
    }

    static Com? SelectedChart(Com selection, out Com? shape)
    {
        shape = null;
        if (selection.Is(FrameId)) return selection.Object("Chart");
        shape = SelectedShape(selection);
        return shape?.Int("Type") == 3 ? shape.Object("Chart") : null;
    }

    static object ShapeSelection(Com book, Com shape, string sheet)
    {
        int type=shape.Int("Type");
        string name=shape.Text("Name");
        string? anchor=Probe(()=>shape.Object("TopLeftCell").Address()+":"+shape.Object("BottomRightCell").Address());
        if (type == 25) // msoSlicer
        {
            var caches=book.Object("SlicerCaches");
            int n=caches.Int("Count");
            for(int i=1;i<=n;i++)
            {
                using var batch=book.Owner.Batch();
                var cache=caches.Item(i);
                var slicers=cache.Object("Slicers");
                int count=slicers.Int("Count");
                for(int j=1;j<=count;j++)
                {
                    var slicer=slicers.Item(j);
                    var frame=slicer.Object("Shape");
                    if (frame.Text("Name")!=name || frame.Object("Parent").Text("Name")!=sheet) continue;
                    return new { kind="slicer", id=ObjectStamp(shape,"shape"), name=slicer.Text("Name"), shapeName=name, title=slicer.Text("Caption"),
                        source=cache.Text("SourceName"), cache=cache.Text("Name"), range=anchor,
                        selectedItems=Probe(()=>SampleNames(cache.Object("VisibleSlicerItems")),[]) };
                }
            }
        }
        var text = Probe(()=>shape.Object("TextFrame2").Object("TextRange").Text("Text"),"");
        return new {kind="shape",id=ObjectStamp(shape,"shape"),name,range=anchor,shapeType=type,title=Clip(text)};
    }

    static bool IsChartElement(Com selection) => selection.Is(ChartAreaId) || selection.Is(PointId) || selection.Is(SeriesId);

    // Confirm active chart identity across polls before traversing its objects.
    internal static (string? Key, bool Chart) FocusKey(Com frame, object workbook)
    {
        var chart = frame.Maybe("ActiveChart");
        if (chart != null) return (SheetStamp(frame.Object("ActiveSheet")) + ":" + chart.Text("Name"), true);
        var sel = frame.Maybe("Selection");
        if (sel == null) return ("none", false);
        if (sel.Is(RangeId)) return ("range", false);
        // ActiveChart can lag behind Selection during in-place activation.
        if (IsChartElement(sel)) return (null, false);
        WorkbookAnchor.RequireOwner(sel, workbook);
        if (sel.Is(FrameId)) return ("chart-frame:" + sel.Text("Name"), false);
        return ("drawing:" + Probe(() => SelectedShape(sel)?.Text("Name") ?? "", ""), false);
    }

    static string SheetStamp(Com sheet)
    {
        string code=Probe(()=>sheet.Text("CodeName"),"");
        // Some new sheets have no CodeName until the VBA editor is opened.
        // Never enable or load a VBA project to obtain a stronger identifier.
        return code.Length>0 ? code : $"#{sheet.Int("Index")}:{sheet.Text("Name")}";
    }
    // Shapes and chart frames expose a persisted drawing ID. ListObjects and
    // pivots have no comparable ID: retain their anchor and native type/cache.
    static string ObjectStamp(Com target,string kind) => kind switch
    {
        "pivotTable" => $"pivot:{target.Int("CacheIndex")}:{target.Object("TableRange2").Object("Cells").Object("Item",1,1).Address()}",
        "table" => $"table:{target.Int("SourceType")}:{target.Object("Range").Object("Cells").Object("Item",1,1).Address()}",
        "chart" => $"shape:{target.Object("Parent").Object("Shapes").Item(target.Text("Name")).Int("ID")}",
        _ => $"shape:{target.Int("ID")}"
    };

    static object BindingSnapshot(WorkbookIdentity identity,string sheet,string sheetId,
        Com? area,object? obj,object[]? areas=null,string? union=null)
    {
        string targetHwnd=identity.Window.ToString(CultureInfo.InvariantCulture),workbook=identity.Name,workbookId=identity.Stamp;
        int rows=0,cols=0;
        string[][] preview=[];
        if (area!=null)
        {
            rows=area.Object("Rows").Int("Count"); cols=area.Object("Columns").Int("Count");
            int h=Math.Min(rows,3),w=Math.Min(cols,4);
            var values=Cells.Matrix(area.Object("Resize",h,w).Get("Value2"),h,w);
            preview=values.Select(row=>row.Select(v=>Clip(Convert.ToString(v,CultureInfo.InvariantCulture)??"",120)).ToArray()).ToArray();
        }
        var frame=new Dictionary<string,object?> {
            ["event"]="selection_changed",["bindingId"]=identity.BindingId,["targetHwnd"]=targetHwnd,["workbook"]=workbook,["workbookId"]=workbookId,
            ["sheet"]=sheet,["sheetId"]=sheetId,["rows"]=rows,["cols"]=cols,["preview"]=preview,
            ["address"]=union??area?.Address()??"",["object"]=obj
        };
        if (areas!=null) frame["areas"]=areas;
        return frame;
    }

    public static object? Selection(Com app, nint root, Func<bool, bool>? acceptFocus = null)
    {
        CheckWindow(app,root);
        var book=app.Book;
        var identity=app.BoundIdentity;
        var tab=app.Frame.Object("ActiveSheet");
        string sheet=tab.Text("Name"), sheetId=SheetStamp(tab);
        object Snapshot(Com? area,object? obj,object[]? areas=null,string? union=null) =>
            BindingSnapshot(identity,sheet,sheetId,area,obj,areas,union);
        object snapshot;
        var chart = app.Frame.Maybe("ActiveChart");
        if (acceptFocus?.Invoke(chart != null) == false) return null;
        var selection = Probe(() => app.Frame.Maybe("Selection"));
        if (acceptFocus?.Invoke(chart != null) == false) return null;
        // An active chart can expose a transient ChartArea or plot element as
        // Selection. Only the chart and any selected series/point are relevant.
        if (chart != null)
        {
            WorkbookAnchor.RequireOwner(chart, book.Raw);
            snapshot = Snapshot(null, ChartSelection(chart, selection));
        }
        else if (selection == null)
            throw new InvalidOperationException("当前 Excel 对象无法识别，请重新点选。");
        else if (selection.Is(RangeId))
        {
            WorkbookAnchor.RequireOwner(selection, book.Raw);
            var parts=selection.Object("Areas");
            int count=parts.Int("Count");
            if (count is <1 or >ReferencePlan.MaxReferences)
                throw new InvalidOperationException($"请分次选择，每次最多 {ReferencePlan.MaxReferences} 处。");
            var first=parts.Item(1);
            if (count==1) snapshot=Snapshot(first,RangeObject(first));
            else
            {
                var areas=new object[count];
                for (int i=0;i<count;i++) {
                    using var batch=app.Owner.Batch();
                    var area=parts.Item(i+1);
                    areas[i]=Snapshot(area,RangeObject(area));
                }
                // The union is for display only. Individual area previews and
                // table/pivot identities are captured on the same STA sample.
                snapshot=Snapshot(first,null,areas,selection.Address());
            }
        }
        else
        {
            if (IsChartElement(selection))
            {
                if (acceptFocus != null) return null;
                throw new InvalidOperationException("Excel 图表选区正在变化，请重试。");
            }
            WorkbookAnchor.RequireOwner(selection, book.Raw);
            chart = SelectedChart(selection, out var shape);
            if (chart != null)
            {
                WorkbookAnchor.RequireOwner(chart, book.Raw);
                snapshot = Snapshot(null, ChartSelection(chart, null));
            }
            else if (shape != null) snapshot = Snapshot(null, ShapeSelection(book, shape, sheet));
            else throw new InvalidOperationException("当前 Excel 对象无法识别，请重新点选。");
        }
        CheckWindow(app,root);
        if (app.Frame.Object("ActiveSheet").Text("Name")!=sheet)
            throw new InvalidOperationException("Excel 对象已经变化，请重新选择。");
        return snapshot;
    }
}
