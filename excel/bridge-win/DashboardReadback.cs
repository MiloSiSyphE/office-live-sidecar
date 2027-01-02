namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    // For the newly created board only. Tie every zoom change to that specific
    // sheet in the pinned window. Never scroll or select user cells.
    DashboardView FitNewDashboard(Com sheet,Action guard,List<string> notes)
    {
        guard();
        var window=app.Frame;
        int? current=null,previous=null;
        bool? fits=null;
        string? visible=null;
        void CheckActive(){
            guard();
            var active=app.Frame.Object("ActiveSheet");
            if(active.Text("Name")!=sheet.Text("Name") || active.Int("Index")!=sheet.Int("Index") ||
               active.Object("Parent").Text("FullName")!=book.Text("FullName"))
                throw new InvalidOperationException("看板已不在当前视图，暂停缩放。");
        }
        for(int pass=0;pass<3;pass++)
        {
            CheckActive();
            int target;
            try{
                current=window.Int("Zoom");
                previous??=current;
                visible=window.Object("VisibleRange").Address();
                var (start,end)=Cell.Rectangle(visible);
                var last=Cell.Rectangle(DashboardPlan.Canvas).End;
                if(start.Col!=1 || end.Col<=1)break;
                fits=end.Col>last.Col;
                if(fits.Value||pass==2)break;
                double fullyVisible=Measure(sheet.Range($"A1:{Cell.Column(end.Col-1)}1").Get("Width"));
                double canvas=Measure(sheet.Range(DashboardPlan.Canvas).Get("Width"));
                target=DashboardReport.FitZoom(current.Value,fullyVisible,canvas);
                if(target>=current.Value)break;
            }catch(Exception ex) when(ReferenceState.Error(ex)!=ReferenceState.Busy){
                notes.Add("未能读取看板视口，请按需手动缩放。"+ex.Message);
                return new(current,previous,null,visible);
            }
            CheckActive();
            try{
                window.Set("Zoom",target);
                current=null;visible=null;fits=null;
            }catch(Exception ex) when(ReferenceState.Error(ex)!=ReferenceState.Busy){
                notes.Add("未能调整新看板视图，请按需手动缩放。"+ex.Message);
                return new(null,previous,null,null);
            }
        }
        if(fits!=true)notes.Add("未确认第 P 列完全可见，请调小看板缩放比例或加宽 Excel 窗口。");
        return new(current,previous,fits,visible);
    }

    DashboardPrint Page(Com sheet,string area,List<string> notes)
    {
        Com page;
        try{page=sheet.Object("PageSetup");}
        catch(Exception ex) when(ReferenceState.Error(ex)!=ReferenceState.Busy){
            string reason="无法访问打印设置，请检查默认打印机。"+ex.Message;
            notes.Add(reason);
            return new(false,null,null,null,null,null,null,reason);
        }
        string? error=null;
        try{
            page.Set("Orientation",2);
            page.Set("CenterHorizontally",true);
            AdvancedEdit(sheet,new(sheet.Text("Name"),"one_page",area));
        }catch(Exception ex) when(ReferenceState.Error(ex)!=ReferenceState.Busy){
            error="设置单页打印失败，请检查默认打印机。"+ex.Message;
        }
        // Capture what Excel actually reports even if the write stopped midway.
        var result=DashboardReport.Print(k=>page.Get(k),area);
        if(error!=null)result=result with{Verified=false,Failure=error};
        if(result.Failure is string warning)notes.Add(warning);
        return result;
    }

    object ReadContrast(Com tab,IEnumerable<string> cells,List<string> notes)
    {
        var samples=new List<DashboardContrast>();
        bool incomplete=false;
        foreach(string address in cells.Distinct()){
            using var batch=scope.Batch();
            try{
                var cell=tab.Range(address);
                string ink=Cells.HexColor(cell.Object("Font").Int("Color"));
                var interior=cell.Object("Interior");
                string fill=interior.Int("ColorIndex")==-4142?"#FFFFFF":Cells.HexColor(interior.Int("Color"));
                var sample=DashboardReport.Sample(address,ink,fill);
                samples.Add(sample);
                if(!sample.Passed)notes.Add(address+" 基础文字与背景对比度低于 4.5:1。");
            }catch(Exception ex) when(ReferenceState.Error(ex)!=ReferenceState.Busy){
                incomplete=true;
                notes.Add(address+" 基础文字颜色未能回读。"+ex.Message);
            }
        }
        return new{verified=!incomplete&&samples.Count>0&&samples.All(s=>s.Passed),minimum=4.5,samples};
    }

    static Dictionary<string,double> ReadBalances(Com tab,List<string> notes)
    {
        var balances=new Dictionary<string,double>();
        foreach(string address in new[]{"N26","N27","N28","N29"}){
            var cell=tab.Range(address);
            var raw=cell.Get("Value2");
            if(Cells.Error(raw)!=null||cell.Get("HasFormula") is not true)
                throw new InvalidOperationException(address+" 核对差额缺少有效公式。");
            double result=Measure(raw);
            balances.Add(address,result);
            if(result!=0)notes.Add(address+" 实际核对差额不为零。");
        }
        return balances;
    }

    static Dictionary<string,string> ReadAmountFormats(Com tab,IEnumerable<string> ranges,List<string> notes)
    {
        var formats=new Dictionary<string,string>();
        foreach(string area in ranges.Distinct()){
            var format=tab.Range(area).Text("NumberFormat");
            formats[area]=format;
            if(format!="#,##0")notes.Add(area+" 未读回预期的千分位整数金额格式。");
        }
        return formats;
    }

    // Only recognize this application's balance cells if the entire canvas and
    // its identifying labels are in the user's explicit polish range.
    static bool IsLiveDashboard(Com tab,string area)
    {
        if(Cell.Rectangle(area)!=Cell.Rectangle(DashboardPlan.Canvas))return false;
        return tab.Range("A1").Text("Value2")=="直播经营看板     /     LIVE COMMERCE" &&
            tab.Range("M26").Text("Value2")=="站点矩阵" && tab.Range("M27").Text("Value2")=="卖家净额" &&
            tab.Range("M28").Text("Value2")=="支付合计" && tab.Range("M29").Text("Value2")=="退款合计";
    }
}
