using System.Text.Json;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    // Standalone MCP use without an authenticated Chat journal cannot run the
    // compound operations. A copy of the real workbook must already exist.
    object DashboardDispatch(string name)
    {
        var turn=TurnJournal.Current()??throw new InvalidOperationException("需要有回退记录的 Chat 会话。");
        var hwnd=ExcelWindow.Target(out var expected);
        void Guard(){
            var current=Identity(hwnd,expected);
            TurnJournal.RequireBinding(turn.Folder,current);
            if(TurnJournal.Current()?.Folder!=turn.Folder)throw new InvalidOperationException("本轮工作簿绑定已经结束。");
            if(app.Get("Ready") is false)throw new InvalidOperationException("Excel 暂忙，请结束编辑后重试。");
        }
        Guard();
        var notes=new List<string>();
        var palette=DashboardStyle(StyleReferences(),notes);
        if(name=="polish_dashboard") return PolishExisting(Sheet(Arg("sheet")),palette,Guard,notes);

        string target=Arg("sheet"),helper=Opt("calc_sheet")??"联动计算",sourceName=Arg("source_sheet");
        var tabs=book.Object("Sheets");
        for(int i=1;i<=tabs.Int("Count");i++){
            using var lease=scope.Batch();
            string tab=tabs.Item(i).Text("Name");
            if(VisualSame(tab,target)||VisualSame(tab,helper))throw new ArgumentException($"已存在工作表 {tab}，未执行覆盖。请另选名称。");
        }
        var source=Sheet(sourceName);
        var used=source.Object("UsedRange");
        int last=used.Int("Row")+used.Object("Rows").Int("Count")-1;
        var grid=new DashboardPlan(sourceName,target,helper,last);
        var records=source.Range($"A1:L{last}");
        var initial=records.Get("Value2");
        DashboardPlan.RequireSource(Cells.Matrix(initial,last,12));
        var steps=new List<string>();
        var controls=new List<object>();
        var charts=new List<object>();
        DashboardPrint? printSetup=null;
        DashboardView? view=null;
        object? contrast=null;
        Dictionary<string,string>? amountFormats=null;
        Dictionary<string,double>? balances=null;
        var todo=new Queue<string>(["创建看板","创建计算表","写入公式与说明",..grid.Controls.Select(c=>"控件 "+c.Cell),
            "计算并核对","绘制 DashPayRefund","绘制 DashTrend","整页美化","打印设置","交付复核","适配看板视图"]);
        void Step(Action operation){
            Guard();
            operation();
            steps.Add(todo.Dequeue());
        }
        void Add(string name){
            var req=JsonSerializer.SerializeToElement(new{action="create",sheet_name=name});
            new ExcelComClient(scope,app,book,req).ManageSheet();
        }
        try {
            Step(()=>Add(target));
            Step(()=>Add(helper));
            var dash=Sheet(target);var aux=Sheet(helper);
            Step(()=>{
                // Only newly created blank sheets can reach this code. Write
                // compact blocks and leave all cells under the charts blank.
                var fn=app.Object("WorksheetFunction");
                foreach(var tab in new[]{dash,aux})
                    if(Measure(fn.Call("CountA",tab.Object("UsedRange").Raw))!=0)
                        throw new InvalidOperationException("新表已被占用，未覆盖。");
                DashboardWrite(dash,grid.Board);
                DashboardWrite(aux,grid.Calc);
            });
            foreach(var c in grid.Controls){
                Step(()=>{
                    var spec=c.Items!=null?new AdvancedStep(target,"list",c.Cell,Items:c.Items,Text:(string)c.Initial):
                        new AdvancedStep(target,"ratio",c.Cell,Number:(double)c.Initial);
                    var detail=AdvancedEdit(dash,spec);
                    controls.Add(new {cell=c.Cell,detail,value=dash.Range(c.Cell).Get("Value2")});
                });
            }
            Step(()=>{
                aux.Call("Calculate");dash.Call("Calculate");
                if(app.Int("CalculationState")!=0)throw new InvalidOperationException("Excel 尚未完成计算。");
                DashboardValues(dash,grid.Board);DashboardValues(aux,grid.Calc);
                DashboardSize(dash,aux);
            });
            Step(()=>DashboardChart(aux,dash,"DashPayRefund","A10:H22",[2,5],true));
            Step(()=>DashboardChart(aux,dash,"DashTrend","I10:P22",[8],false));
            var before=DashboardSignature(dash,DashboardPlan.Canvas);
            var beforeCalc=DashboardSignature(aux,DashboardPlan.Helper);
            Step(()=>PolishNew(dash,aux,palette,Guard,notes));
            Step(()=>printSetup=Page(dash,DashboardPlan.Canvas,notes));
            Step(()=>{
                var after=DashboardSignature(dash,DashboardPlan.Canvas);
                if(before!=after||beforeCalc!=DashboardSignature(aux,DashboardPlan.Helper))throw new InvalidOperationException("美化前后的控件、值或公式发生变化，请先核对。");
                foreach(var c in grid.Controls){
                    var input=dash.Range(c.Cell);
                    var validation=input.Object("Validation");
                    if(validation.Int("Type")!=(c.Items==null?2:3)||validation.Get("Value") is not true||
                        (c.Items!=null&&validation.Get("InCellDropdown") is not true))
                        throw new InvalidOperationException($"控件 {c.Cell} 验证不完整。");
                }
                foreach(var (chartName,columns) in new[]{("DashPayRefund",new[]{2,5}),("DashTrend",new[]{8})}){
                    var frame=NamedChart(dash,chartName);
                    var series=frame.Object("Chart").Object("SeriesCollection");
                    CheckSeries(series,helper,new(1,1),new(13,9),columns);
                    for(int i=1;i<=columns.Length;i++)if(series.Item(i).Int("AxisGroup")!=i)
                        throw new InvalidOperationException("系列轴组与目标不符。");
                    charts.Add(DescribeChart(frame));
                }
                balances=ReadBalances(dash,notes);
                contrast=ReadContrast(dash,["A1","B3","A6","E6","I6","M6","A25","N26","A33"],notes);
                amountFormats=ReadAmountFormats(dash,["A6","E6","B26:C31","E26:E31","I26:K28","I31"],notes);
                if(Measure(aux.Range("H10").Get("Value2"))!=Measure(dash.Range("E6").Get("Value2")))
                    throw new InvalidOperationException("当前 W09 主指标与趋势点不符。");
                var current=records.Get("Value2");
                for(int r=0;r<last;r++)for(int c=0;c<12;c++)
                    if(!Equals(Cells.At(initial,r,c),Cells.At(current,r,c)))
                        throw new InvalidOperationException("源数据在创建过程中发生变化，请检查。");
                InspectDashboard(dash,DashboardPlan.Canvas,notes);
            });
            Step(()=>{
                WorkbookAnchor.ActivateSheet(app,dash);
                view=FitNewDashboard(dash,Guard,notes);
            });
            return new {ok=true,status=notes.Count==0?"complete":"partial",workbook=Workbook,sheet=target,calcSheet=helper,controls,charts,
                printSetup,contrast,balances,amountFormats,view,valuesAndFormulasPreserved=true,
                checkedFormulas=new{board=72,helper=131},steps,warnings=notes,sourceUnchanged=true,
                observed=new{net=dash.Range("E6").Get("Value2"),orders=dash.Range("M6").Get("Value2"),change=dash.Range("E8").Get("Value2")},
                filterTest="已核对当前值、公式与引用，未代用户切换筛选。",visualReview="已检查范围和对象边界，未进行截图验收。"};
        } catch(Exception ex){
            throw new InvalidOperationException("看板未完成。已成功："+string.Join("、",steps)+
               "。失败："+(todo.TryDequeue(out var label)?label:"回读")+"（"+ex.Message+"）。未执行："+string.Join("、",todo)+
               "。请先检查已创建内容，仅补未完成项，或回退本轮后重试。",ex);
        }
    }

    static void DashboardWrite(Com sheet,Dictionary<string,string> cells){
        foreach(var group in cells.Select(k=>(Addr:Cell.Parse(k.Key),k.Value)).GroupBy(x=>x.Addr.Row)){
            var values=group.OrderBy(x=>x.Addr.Col).ToArray();
            for(int i=0;i<values.Length;){
                int end=i;
                while(end+1<values.Length && values[end+1].Addr.Col==values[end].Addr.Col+1)end++;
                var span=sheet.Range($"{values[i].Addr}:{values[end].Addr}");
                if(i==end)span.Set("Formula",values[i].Value);
                else{
                    var data=new object[1,end-i+1];
                    for(int j=i;j<=end;j++)data[0,j-i]=values[j].Value;
                    span.Set("Formula",data);
                }
                i=end+1;
            }
        }
    }
    static void DashboardValues(Com sheet,Dictionary<string,string> cells){
        var area=sheet.Range("A1:P35");
        var formulas=area.Get("Formula");var values=area.Get("Value2");
        foreach(var (address,formula) in cells){
            if(!formula.StartsWith('='))continue;
            var p=Cell.Parse(address);
            var result=Cells.At(values,p.Row-1,p.Col-1);
            if(Cells.At(formulas,p.Row-1,p.Col-1) is not string text||!text.StartsWith('=')||text.Contains("#REF!")||
                Cells.Error(result)!=null||result==null)throw new InvalidOperationException($"公式核对失败 {sheet.Text("Name")}!{address}。");
        }
    }
    void DashboardChart(Com data,Com sheet,string name,string area,int[] columns,bool combo){
        var (x,y,w,h)=VisualArea(sheet,area,name,false);
        var frame=sheet.Object("ChartObjects").Object("Add",x+3,y+3,w-6,h-6);
        frame.Object("ShapeRange").Item(1).Set("Name",name);
        var chart=frame.Object("Chart");var series=chart.Object("SeriesCollection");
        for(int i=series.Int("Count");i>0;i--)series.Item(i).Call("Delete");
        foreach(int c in columns){
            var s=series.Object("NewSeries");string col=Cell.Column(c);
            s.Set("Name","="+data.Range(col+"1").Text("Address",true,true,1,true));
            s.Set("XValues",data.Range("A2:A13").Raw);
            s.Set("Values",data.Range($"{col}2:{col}13").Raw);
        }
        chart.Set("ChartType",combo?51:4);
        if(combo){
            series.Item(2).Set("ChartType",65);series.Item(2).Set("AxisGroup",2);
            var percent=chart.Object("Axes",2,2);
            percent.Set("MinimumScale",0.0);percent.Set("MaximumScaleIsAuto",true);
            percent.Object("TickLabels").Set("NumberFormat","0%");
            chart.Object("Axes",2,1).Set("MinimumScale",0.0);
        }
        chart.Set("HasTitle",true);
        chart.Object("ChartTitle").Set("Text",combo?"支付额（USD）与退款金额率":"所选指标  ·  12 周趋势");
        chart.Set("HasLegend",true);chart.Object("Legend").Set("Position",-4107);
        if(!combo){
            var axis=chart.Object("Axes",2,1);
            axis.Set("MinimumScaleIsAuto",true);axis.Set("MaximumScaleIsAuto",true);
            // Raw ratios may be smaller than 1; never round them to an integer.
            axis.Object("TickLabels").Set("NumberFormat","General");
        }
        CheckSeries(series,data.Text("Name"),new(1,1),new(13,9),columns);
    }
}
