using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

// This class runs synchronously on the caller's STA. All COM references, including
// chart data workbooks, stay on that thread. Only managed data leaves Run().
internal static class Charts
{
    private const string SourceTag = "PPT_LIVE_XL_SOURCE";
    private static readonly Dictionary<string,int> Kinds = new()
    {
        ["column"]=51, ["bar"]=57, ["line"]=4, ["area"]=1, ["pie"]=5, ["doughnut"]=-4120,
        ["stacked"]=52, ["stackedBar"]=58, ["combo"]=51, ["scatter"]=-4169
    };

    internal static void ValidateStyle(JsonObject options,string kind,int n)=>Style.Parse(options).Validate(kind,n);
    private static int Color(string value)
    {
        string hex = value.Trim();
        if (hex.StartsWith('#')) hex = hex[1..];
        if (hex.Length != 6 || !int.TryParse(hex, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out int rgb))
            throw new ArgumentException("图表颜色应为 #RRGGBB，例如 #205ac8。");
        return ((rgb & 255) << 16) | (rgb & 0xff00) | (rgb >> 16);
    }
    private static double? Number(JsonObject args, string key)
    {
        if (args[key] == null) return null;
        if (double.TryParse(args[key]!.ToString(), NumberStyles.Float, CultureInfo.InvariantCulture, out double d) && double.IsFinite(d)) return d;
        throw new ArgumentException($"{key} 应为有限数值。");
    }

    private sealed record Style(string? Kind, string? Title, bool? Legend, bool? Labels, int[] Colors,
        int? Secondary, string? PrimaryFormat, string? SecondaryFormat, double? Min, double? Max, int? Gap)
    {
        public static Style Parse(JsonObject a)
        {
            string? kind = a["kind"]?.GetValue<string>();
            if (kind != null && !Kinds.ContainsKey(kind)) throw new ArgumentException("不支持的图表类型 " + kind);
            if (a["colors"] is not null and not JsonArray) throw new ArgumentException("colors 应为颜色数组。");
            int[] colors = (a["colors"] as JsonArray)?.Select(n => Color(n?.GetValue<string>() ?? "")).ToArray() ?? [];
            int? secondary = a["secondary"]?.GetValue<int>();
            if (secondary is < 1 or > 199) throw new ArgumentException("secondary 是从 1 开始的数值系列序号。");
            double? min = Number(a,"min"), max = Number(a,"max"), gap = Number(a,"gapWidth");
            if (min >= max) throw new ArgumentException("主轴最小值必须小于最大值。");
            if (gap is < 0 or > 500) throw new ArgumentException("柱间距应为 0 到 500。");
            string? title = a["title"]?.GetValue<string>();
            if (title?.Length > 255) throw new ArgumentException("图表标题请控制在 255 字以内。");
            return new(kind, title, a["legend"]?.GetValue<bool>(), a["labels"]?.GetValue<bool>(), colors,
                secondary, a["numberFormat"]?.GetValue<string>(), a["secondaryFormat"]?.GetValue<string>(), min, max, (int?)gap);
        }
        public void Validate(string kind, int count)
        {
            if (Secondary > count) throw new ArgumentException($"图表只有 {count} 个系列。");
            if (Secondary.HasValue && count < 2) throw new ArgumentException("至少需要两个系列才能设置次轴。");
            if (kind == "combo" && count < 2) throw new ArgumentException("组合图至少需要两个系列。");
            if (kind is "pie" or "doughnut")
            {
                if (count != 1) throw new ArgumentException("饼图或圆环图只支持单系列。");
                if (Min != null || Max != null || Secondary != null || SecondaryFormat != null || Gap != null)
                    throw new ArgumentException("饼图或圆环图没有数值轴、次轴或柱间距。");
            }
            if (Gap != null && kind is not ("column" or "bar" or "stacked" or "stackedBar" or "combo"))
                throw new ArgumentException("柱间距只适用于柱形图、条形图及组合图。");
        }
    }
    private readonly record struct Frame(float X, float Y, float W, float H)
    {
        public static Frame Parse(JsonObject args, Frame defaults)
        {
            var frame = new Frame((float)(Number(args,"x") ?? defaults.X), (float)(Number(args,"y") ?? defaults.Y),
                (float)(Number(args,"w") ?? defaults.W), (float)(Number(args,"h") ?? defaults.H));
            if (Math.Abs(frame.X) > 10000 || Math.Abs(frame.Y) > 10000 || frame.W is < 1 or > 10000 || frame.H is < 1 or > 10000)
                throw new ArgumentException("图表或工作表的尺寸无效，单位为磅。");
            return frame;
        }
    }

    // A1 is not necessarily the chart's source. Compare each SERIES() argument
    // with the actual worksheet and region *before* reading any cell contents.
    // Series can be reordered by moving one to a secondary axis.
    internal static bool MatchesRegion(string sheet, string book, int rows, int cols, string[] formulas)
    {
        if (rows < 2 || cols < 2 || formulas.Length != cols-1) return false;
        static string SheetName(string name) => Regex.Escape(name) + "|" + Regex.Escape("'" + name.Replace("'","''") + "'");
        string qualifier = "(?:" + SheetName(sheet) +
            (book.Length > 0 ? "|" + SheetName("[" + book + "]" + sheet) : "") + ")!";
        const string sep = @"\s*[,;]\s*";
        string DataRange(string col)
        {
            string address = @"\$?" + col + @"\$?";
            string tail = @"(?:\s*:\s*(?:" + qualifier + ")?" + address + rows + ")";
            return qualifier + address + "2" + tail + (rows == 2 ? "?" : "");
        }
        var pattern = new Regex(@"^\s*=\s*SERIES\s*\(\s*" + qualifier + @"\$?(?<col>[A-Z]{1,3})\$?1" +
            sep + DataRange("A") + sep + DataRange(@"\k<col>") + sep + @"[1-9]\d*\s*\)\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(250));
        var expected = Enumerable.Range(2,cols-1).Select(ExcelGrid.Col).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (string formula in formulas)
        {
            if (string.IsNullOrEmpty(formula) || formula.Length > 8192) return false;
            var match = pattern.Match(formula);
            if (!match.Success || !expected.Remove(match.Groups["col"].Value)) return false;
        }
        return expected.Count == 0;
    }

    private sealed class Session : IDisposable
    {
        private readonly dynamic slide;
        private readonly List<object> refs = [];
        private readonly List<object> created = [];
        public Session(object slide) => this.slide = slide;
        private dynamic Keep(object? obj)
        {
            if (obj == null) throw new InvalidOperationException("Office 没有返回所需对象。请确认已安装桌面版 PowerPoint 和 Excel，关闭编辑对话框后重试。");
            if (OperatingSystem.IsWindows() && Marshal.IsComObject(obj)) refs.Add(obj);
            return obj;
        }
        public void Dispose()
        {
            if (OperatingSystem.IsWindows())
                for (int i = refs.Count - 1; i >= 0; i--)
                    try { Marshal.ReleaseComObject(refs[i]); } catch (InvalidComObjectException) { }
            refs.Clear();
        }
        public void CleanupFailure()
        {
            // Never delete pre-existing objects, even when a source refresh fails.
            for (int i = created.Count - 1; i >= 0; i--)
                try { ((dynamic)created[i]).Delete(); } catch { }
        }
        public (Frame Left, Frame Right, Frame Full) Layout()
        {
            dynamic deck = Keep(slide.Parent);
            dynamic setup = Keep(deck.PageSetup);
            float width = (float)setup.SlideWidth, height = (float)setup.SlideHeight;
            return (new(width*.05f,height*.20f,width*.36f,height*.58f),
                    new(width*.45f,height*.17f,width*.50f,height*.66f),
                    new(width*.1f,height*.16f,width*.8f,height*.68f));
        }
        public object ById(int id)
        {
            dynamic list = Keep(slide.Shapes);
            int count = (int)list.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic shape = Keep(list.Item(i));
                if ((int)shape.Id == id) return shape;
            }
            throw new InvalidOperationException("当前页未找到对象 #" + id + "。可重新选中数据表后使用 excel_chart 绑定目标图表。");
        }
        private int? Source(dynamic shape)
        {
            dynamic tags = Keep(shape.Tags);
            string text = (string)tags.Item(SourceTag);
            return int.TryParse(text, out int id) && id > 0 ? id : null;
        }
        public object NewOle(Frame f)
        {
            dynamic list = Keep(slide.Shapes);
            // With ClassName and no filename the object is embedded, not linked.
            dynamic shape = Keep(list.AddOLEObject(f.X, f.Y, f.W, f.H, "Excel.Sheet.12"));
            created.Add(shape);
            return shape;
        }
        public object Blank(Frame f)
        {
            dynamic shape = NewOle(f);
            int id = (int)shape.Id;
            string name = (string)shape.Name;
            bool opened;
            // Capture identity before activation transfers focus to Excel. If
            // Office declines activation the user can still double-click later.
            try
            {
                SelectNew((object)shape);
                Ole(shape).Activate();
                opened = true;
            }
            catch (Exception) { opened = false; }
            return new {id, name, opened};
        }

        private dynamic Chart(dynamic shape)
        {
            if ((int)shape.HasChart == 0) throw new ArgumentException("请选择一个 PowerPoint 原生图表，图片和 Excel 工作表对象不能直接当作图表。");
            dynamic chart = Keep(shape.Chart);
            dynamic data = Keep(chart.ChartData);
            if (Convert.ToBoolean((object)data.IsLinked)) throw new InvalidOperationException("这是外链图表，已停止操作。可在对话中粘贴数据，新建内嵌 Excel 的图表。");
            return chart;
        }
        private dynamic Ole(dynamic shape)
        {
            if ((int)shape.Type != 7) throw new ArgumentException("请选中页面上嵌入的 Excel 工作表对象。外链表、图片和原生表格不适用。");
            dynamic ole = Keep(shape.OLEFormat);
            string prog = (string)ole.ProgID;
            if (!new[]{"Excel.Sheet.12","Excel.Sheet.8","Excel.Sheet"}.Contains(prog, StringComparer.OrdinalIgnoreCase))
                throw new ArgumentException("该对象不是受支持的嵌入式 Excel 工作表。");
            return ole;
        }
        public object Open(object obj, bool isChart)
        {
            dynamic shape = obj;
            if (isChart)
            {
                dynamic chart = Chart(shape);
                dynamic data = Keep(chart.ChartData);
                data.Activate();
            }
            else
            {
                var result = new {id = (int)shape.Id, name = (string)shape.Name, opened = true};
                Ole(shape).Activate();
                return result;
            }
            return new {id = (int)shape.Id, name = (string)shape.Name, opened = true};
        }

        private sealed record SeriesInfo(int index, string name, int chartType, int axisGroup, string formula);
        private SeriesInfo[] Series(object obj)
        {
            dynamic chart = obj;
            dynamic all = Keep(chart.SeriesCollection());
            var series = new SeriesInfo[(int)all.Count];
            for (int i=1; i<=series.Length; i++)
            {
                dynamic item = Keep(chart.SeriesCollection(i));
                int axis = 1;
                try { axis = (int)item.AxisGroup; } catch (COMException) { } // pie has no axis
                string formula = "";
                try { formula = (string)item.Formula; } catch (COMException) { }
                series[i-1] = new(i, (string)item.Name, (int)item.ChartType, axis, formula);
            }
            return series;
        }
        private static string Kind(SeriesInfo[] series)
        {
            if (series.Select(x => x.chartType).Distinct().Count() > 1) return "combo";
            int type = series.FirstOrDefault()?.chartType ?? 51;
            return Kinds.FirstOrDefault(p => p.Value == type).Key ?? $"type_{type}";
        }
        private void Paint(object obj, int color, bool line)
        {
            dynamic fmt = Keep(((dynamic)obj).Format);
            dynamic brush = line ? Keep(fmt.Line) : Keep(fmt.Fill);
            if (!line) brush.Solid();
            dynamic fore = Keep(brush.ForeColor);
            fore.RGB = color;
        }
        private void Format(object obj, Style s, string kind, SeriesInfo[] series)
        {
            dynamic chart = obj;
            int count = series.Length;
            var refs = new object[count];
            for (int i=1; i<=count; i++) refs[i-1] = Keep(chart.SeriesCollection(i));

            if (s.Title != null)
            {
                bool show = !string.IsNullOrWhiteSpace(s.Title);
                chart.HasTitle = show;
                if (show)
                {
                    dynamic title = Keep(chart.ChartTitle);
                    title.Text = s.Title;
                }
            }
            if (s.Legend.HasValue) chart.HasLegend = s.Legend.Value;
            bool circle = kind is "pie" or "doughnut";
            string? primaryFmt = s.PrimaryFormat, secondaryFmt = s.SecondaryFormat;
            for (int i=1; i<=count; i++)
            {
                dynamic item = refs[i-1];
                string? numberFormat = series[i-1].axisGroup == 2 ? secondaryFmt : primaryFmt;
                if (s.Labels.HasValue) item.HasDataLabels = s.Labels.Value;
                if (numberFormat != null && (bool)item.HasDataLabels)
                {
                    dynamic labels = Keep(item.DataLabels());
                    labels.NumberFormat = numberFormat;
                }
                if (s.Colors.Length == 0) continue;
                if (circle)
                {
                    dynamic points = Keep(item.Points());
                    int n = (int)points.Count;
                    for (int j=1; j<=n; j++)
                        Paint((object)Keep(item.Points(j)), s.Colors[(j-1)%s.Colors.Length], false);
                }
                else
                {
                    bool line = series[i-1].chartType == 4;
                    int color = s.Colors[(i-1)%s.Colors.Length];
                    Paint((object)item, color, line);
                    if (kind == "scatter") { item.MarkerForegroundColor = color; item.MarkerBackgroundColor = color; }
                }
            }
            if (!circle && (primaryFmt != null || s.Min.HasValue || s.Max.HasValue))
            {
                dynamic axis = Keep(chart.Axes(2,1)); // xlValue, xlPrimary
                if (s.Min.HasValue) axis.MinimumScale = s.Min.Value;
                if (s.Max.HasValue) axis.MaximumScale = s.Max.Value;
                if (primaryFmt != null) Keep(axis.TickLabels).NumberFormat = primaryFmt;
            }
            if (!circle && secondaryFmt != null)
            {
                dynamic axis = Keep(chart.Axes(2,2));
                Keep(axis.TickLabels).NumberFormat = secondaryFmt;
            }
            if (s.Gap.HasValue) Keep(chart.ChartGroups(1)).GapWidth = s.Gap.Value;
            chart.Refresh();
        }
        public object Restyle(object obj,Style style)
        {
            dynamic shape=obj;
            dynamic chart=Keep(shape.Chart);
            var before=Series((object)chart);
            var kind=style.Kind??Kind(before);
            style.Validate(kind,before.Length);
            Format((object)chart,style,kind,before);
            return new{id=(int)shape.Id,name=(string)shape.Name,kind,series=Series((object)chart)};
        }
        public object Write(ExcelGrid? input,JsonObject args,Frame f,int? source=null,int id=0)
        {
            var res=Office.ChartRevision((int)slide.SlideID,id,source,input,args,f.X,f.Y,f.W,f.H);
            return new{res.id,res.name,res.kind,res.sheet,res.range,res.embedded,res.sourceId,res.series,revision=true};
        }
        public int SourceId(object obj) => (int?)Source((dynamic)obj) ??
            throw new InvalidOperationException("此图表没有关联同页的 Excel 工作表。请选中源表，使用 excel_chart 并传入 targetId。");
        public void SelectNew(object obj)
        {
            try { ((dynamic)obj).Select(); }
            catch (COMException) { } // the slide need not be active
        }
    }

    public static object Run(string op, dynamic slide, List<object> shapes, JsonObject a)
    {
        using var session = new Session((object)slide);
        object Target() => shapes.Count == 1 ? shapes[0] : throw new ArgumentException("请先选中一个目标对象，或指定一个对象 ID。");
        int Page() => (int)slide.SlideID;
        static int ShapeId(object shape) => (int)((dynamic)shape).Id;
        static int OleId(object shape)
        {
            if ((int)((dynamic)shape).Type!=7)
                throw new ArgumentException("请选择页面上可双击编辑的嵌入式 Excel 工作表。");
            return ShapeId(shape);
        }
        try
        {
            if (a["start"] != null && op is not ("chart_update" or "excel_update"))
                throw new ArgumentException("只有更新操作支持 start，创建时数据从 A1 开始。");
            switch (op)
            {
                case "chart_open":
                    return session.Open(Target(),true);
                case "excel_open":
                    object selected=Target();
                    OleEditing.Tracking(Page(),OleId(selected),selected,true);
                    var opened=session.Open(selected,false);
                    OleEditing.Opened();
                    return opened;
                case "excel_read":
                    return Office.ReadOle(Page(),OleId(Target()));
                case "excel_update":
                    return Office.OleRevision(Page(),OleId(Target()),ExcelGrid.Parse(a),a);
                case "excel_blank":
                    return session.Blank(Frame.Parse(a,session.Layout().Left));
                case "excel_create":
                    var grid=ExcelGrid.Parse(a);
                    var sourceFrame=Frame.Parse(a,session.Layout().Left);
                    if(a["h"]==null){
                        var fitted=OleSheetPreview.Fit(grid,new(sourceFrame.X,sourceFrame.Y,sourceFrame.W,sourceFrame.H));
                        sourceFrame=sourceFrame with{Y=a["y"]!=null?sourceFrame.Y:fitted.Y,H=fitted.H};
                    }
                    return Office.CreateOleRevision(Page(),grid,sourceFrame.X,sourceFrame.Y,sourceFrame.W,sourceFrame.H).source;
                case "chart_create": case "excel_pair":
                    var incoming = ExcelGrid.Parse(a);
                    var style = Style.Parse(a);
                    string kind = style.Kind ?? "column";
                    incoming.ValidateChart(kind);
                    style.Validate(kind,incoming.Cols-1);
                    var frames = session.Layout();
                    if(op=="excel_pair"){
                        var area=frames.Left;
                        var left=OleSheetPreview.Fit(incoming,new(area.X,area.Y,area.W,area.H));
                        var right=frames.Right;
                        return Office.CreateOleRevision(Page(),incoming,left.X,left.Y,left.W,left.H,a,right.X,right.Y,right.W,right.H);
                    }
                    return session.Write(incoming,a,Frame.Parse(a,frames.Full));
                case "excel_chart": case "chart_sync":
                    bool sync = op == "chart_sync";
                    object? target = sync ? Target() : a["targetId"] != null ? session.ById(a.I("targetId")) : null;
                    int originId = sync ? session.SourceId(target!) : OleId(Target());
                    int currentPage=Page();
                    var synced=session.Write(null,a,Frame.Parse(a,session.Layout().Right),originId,target==null?0:ShapeId(target));
                    OleEditing.PublishAfterSync(currentPage,originId);
                    return synced;
                case "chart_update":
                    return session.Write(ExcelGrid.Parse(a),a,session.Layout().Full,null,ShapeId(Target()));
                case "chart_style":
                    object chart=Target();
                    if(a["kind"]!=null||a["secondary"]!=null)
                        return Office.ChartStyleRevision(Page(),ShapeId(chart),a);
                    return session.Restyle(chart,Style.Parse(a));
                default: throw new ArgumentException("未识别图表操作 " + op);
            }
        }
        catch
        {
            session.CleanupFailure();
            throw;
        }
    }

    public static int SelfTest()
    {
        int n = 0;
        void Expect(bool ok) { if (!ok) throw new InvalidOperationException("Chart check " + (n+1)); n++; }
        void Reject(Action action)
        {
            try { action(); }
            catch (ArgumentException) { n++; return; }
            throw new InvalidOperationException("Expected invalid chart input at " + (n+1));
        }
        static JsonObject Json(string text) => JsonNode.Parse(text)!.AsObject();
        static ExcelGrid Grid(string rows) => ExcelGrid.Parse(Json("{\"rows\":" + rows + "}"));
        var sample = Grid("""[["年份","收入","转化率"],["001","1,248","23.6%"],["002",null,"-10％"]]""");
        sample.ValidateChart("combo");
        Expect(sample.Address == "A1:C3");
        Expect(sample.Formula("Q1 '26") == "='Q1 ''26'!$A$1:$C$3");
        Expect((string)sample.Cells[1,0]! == "001");
        Expect((double)sample.Cells[1,1]! == 1248);
        Expect(Math.Abs((double)sample.Cells[1,2]! - .236) < 1e-10);
        Expect((double)sample.Cells[2,2]! == -.1 && sample.Percent.Contains(2));
        Expect(sample.Export()[2][1] == null);
        var data = Json("""{"start":"$b$2","rows":[["9.5"]]}""");
        Expect(ExcelGrid.Start(data) == (2,2));
        var patched = sample.Patch(ExcelGrid.Parse(data),2,2);
        Expect((double)patched.Cells[1,1]! == 9.5 && (double)sample.Cells[1,1]! == 1248);
        Expect(patched.Address == sample.Address);
        var grown = sample.Patch(Grid("""[["003",68,0.2]]"""),4,1);
        grown.ValidateChart("combo");
        Expect(grown.Address == "A1:C4");
        Array excel = Array.CreateInstance(typeof(object), [4,5], [1,1]);
        excel.SetValue("cell",2,3);
        var trim = ExcelGrid.FromRaw(excel,4,5);
        Expect(trim.Address=="A1:C2" && (string)trim.Cells[1,2]! == "cell");
        Expect(ExcelGrid.FromRaw(4d,1,1).Rows == 1);
        Expect(ExcelGrid.Col(26)=="Z" && ExcelGrid.Col(27)=="AA" && ExcelGrid.Col(200)=="GR");
        Expect(Color("#a1b2c3")==0xc3b2a1);
        var protectedText = Grid("""[["=1+1","@SUM",42," -x"]]""").Payload();
        Expect((string)protectedText[0,0]! == "'=1+1" && (string)protectedText[0,1]! == "'@SUM");
        var style = Style.Parse(Json("""{"kind":"combo","gapWidth":65,"secondary":2,"colors":["#123456"]}"""));
        style.Validate("combo",2);
        Expect(style.Gap==65 && style.Colors[0]==0x563412);
        var scatter = Grid("""[["x","y"],["2.4","10"]]""");
        scatter.ValidateChart("scatter");
        Expect((double)scatter.Cells[1,0]! == 2.4);
        Reject(()=>Grid("[]"));
        Reject(()=>Grid("[[1],[1,2]]"));
        Reject(()=>Grid("""[["x","x"],["q","=A2+1"]]""").ValidateChart("column"));
        Reject(()=>Grid("""[["x","y"],["q","1,2"]]""").ValidateChart("line"));
        Reject(()=>Grid("""[["x","y","Y"],["q",1,2]]""").ValidateChart("column"));
        Reject(()=>sample.ValidateChart("pie"));
        Reject(()=>scatter.ValidateChart("combo"));
        Reject(()=>Grid("""[["x","y"],["a",2]]""").ValidateChart("scatter"));
        Reject(()=>ExcelGrid.CheckSize(5000,11));
        Reject(()=>ExcelGrid.Start(Json("""{"start":"B0"}""")));
        Reject(()=>ExcelGrid.Start(Json("""{"start":"Sheet1!A1"}""")));
        Reject(()=>ExcelGrid.Start(Json("""{"start":"A1:A4"}""")));
        Reject(()=>ExcelGrid.Start(Json("""{"start":"XFD1"}""")));
        Reject(()=>Color("#abc"));
        Reject(()=>Color("##abcdef"));
        Reject(()=>Style.Parse(Json("""{"kind":"unknown"}""")));
        Reject(()=>Style.Parse(Json("""{"min":5,"max":3}""")));
        Reject(()=>Style.Parse(Json("""{"gapWidth":501}""")));
        Reject(()=>style.Validate("pie",1));
        Reject(()=>Run("chart_open",new object(),[],new()));
        Reject(()=>Run("excel_create", new object(),[],Json("""{"start":"C4","rows":[[1]]}""")));
        Reject(()=>Run("excel_pair",new object(),[],Json("""{"kind":"combo","rows":[["t","v"],["x",1]]}""")));
        const string b = "=SERIES(Data!$B$1,Data!$A$2:$A$5,Data!$B$2:$B$5,1)";
        const string c = "=SERIES(Data!$C$1,Data!$A$2:$A$5,Data!$C$2:$C$5,2)";
        static bool Fits(params string[] refs) => MatchesRegion("Data","Orders.xlsx",5,3,refs);
        Expect(Fits(b,c));
        Expect(Fits(c,b));
        Expect(Fits(b.Replace("Data!", "'[Orders.xlsx]Data'!"),c));
        Expect(Fits(b.Replace("$","").Replace(",", "; "),c));
        Expect(MatchesRegion("Q1, '26", "Sales.xlsx", 2, 2,
            ["=SERIES('Q1, ''26'!B1,'Q1, ''26'!A2,'Q1, ''26'!B2:B2,1)"]));
        Expect(!Fits(b,b));
        Expect(!Fits(b));
        Expect(!Fits(b,""));
        Expect(!Fits(b,c.Replace("$C$2:$C$5","$E$6:$E$9")));
        Expect(!Fits(b,c.Replace("$C$1","$E$1")));
        Expect(!Fits(b,c.Replace("$A$2","$A$3")));
        Expect(!Fits(b,c.Replace("$C$5","$C$4")));
        Expect(!Fits(b,c.Replace("Data!", "Other!")));
        Expect(!Fits(b,c.Replace("Data!", "'[Elsewhere.xlsx]Data'!")));
        Expect(!Fits(b,c.Replace("Data!$C$1","\"Literal\"")));
        Expect(!MatchesRegion("Data","",6,3,[b,c]));
        Expect(!MatchesRegion("Data","",5,4,[b,c]));
        return n;
    }
}
