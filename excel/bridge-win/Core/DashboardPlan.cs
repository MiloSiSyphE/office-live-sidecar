using System.Text.Json;
namespace ExcelLive;

// Generated once and shared by the real COM writer and the independent formula
// audit. Inputs are the same six cells in Excel and in the independent engine.
internal sealed record DashboardControl(string Cell, string[]? Items,object Initial);
internal sealed class DashboardPlan
{
    public const string Canvas="A1:P35", Helper="A1:I28";
    public static string[] Weeks=>Enumerable.Range(1,12).Select(i=>$"W{i:00}").ToArray();
    public static readonly string[] Sites=["全站","US","UK","DE"], Categories=["全部","收藏卡","潮玩","腕表"];
    public static readonly string[] Metrics=["净成交额","支付额","退款额","退款金额率","支付单量"];
    public static readonly string[] Headers=["场次ID","开播日期","周次","卖家ID","站点","品类","时长(分)","观看UV","买家数","支付单量","支付额(USD)","退款额(USD)"];
    public DashboardControl[] Controls => ControlSpec;
    internal static DashboardControl[] ControlSpec => [
        new("B3",Sites,"全站"),new("E3",Categories,"全部"),new("H3",Weeks,"W09"),
        new("K3",Weeks,"W08"),new("N3",Metrics,"净成交额"),new("P3",null,0.10)
    ];
    public Dictionary<string,string> Board {get;}=new();
    public Dictionary<string,string> Calc {get;}=new();

    public static void RequireSource(object?[][] rows)
    {
        if(rows.Length<2 || rows.Any(r=>r.Length!=12) || !rows[0].SequenceEqual(Headers))
            throw new ArgumentException("需要与 CBT 直播明细一致的 A:L 十二列表头。");
        foreach(var row in rows.Skip(1))
        {
            if(!Weeks.Contains(row[2]) || !Enumerable.Range(1,6).Any(i=>Equals(row[3],$"S{i:00}")) ||
                !Sites.Skip(1).Contains(row[4]) || !Categories.Skip(1).Contains(row[5]) ||
                !row.Skip(9).All(x=>x is double or int or decimal))
                throw new ArgumentException("明细的周次、卖家、站点、品类或金额与样例口径不符，未写入。请用通用工具按实际维度构建。");
        }
    }
    public static string SheetRef(string sheet)=>"'"+sheet.Replace("'","''")+"'!";
    public DashboardPlan(string source,string sheet,string calc,int lastRow)
    {
        if(lastRow is <2 or >5001)throw new ArgumentException("明细行数应在 1–5,000 场之间。");
        var src=SheetRef(source);var dash=SheetRef(sheet);var aux=SheetRef(calc);
        string Raw(string c)=>$"{src}${c}$2:${c}${lastRow}";
        string site=$"IF({dash}$B$3=\"全站\",\"*\",{dash}$B$3)";
        string category=$"IF({dash}$E$3=\"全部\",\"*\",{dash}$E$3)";
        string Filter(string week,string? seller=null)=>$"{Raw("C")},{week},{Raw("E")},{site},{Raw("F")},{category}"+
                (seller==null?"":$",{Raw("D")},{seller}");
        string Sum(string col,string where)=>$"SUMIFS({Raw(col)},{where})";
        void Row(Dictionary<string,string> cells,int row,params string[] values){
            for(int i=0;i<values.Length;i++)cells.Add(new Cell(row,i+1).ToString(),values[i]);
        }
        Row(Calc,1,"周次","支付额","退款额","净成交额","退款金额率","支付单量","场次",$"={dash}$N$3","预警");
        for(int r=2;r<=13;r++)
        {
            var where=Filter($"A{r}");
            Row(Calc,r,$"W{r-1:00}","="+Sum("K",where),"="+Sum("L",where),$"=B{r}-C{r}",
               $"=IFERROR(C{r}/B{r},0)","="+Sum("J",where),$"=COUNTIFS({where})",
               $"=IF($H$1=\"净成交额\",D{r},IF($H$1=\"支付额\",B{r},IF($H$1=\"退款额\",C{r},IF($H$1=\"退款金额率\",E{r},F{r}))))",
               $"=IF(G{r}=0,\"无场次\",IF(E{r}>{dash}$P$3,\"预警\",\"正常\"))");
        }
        Row(Calc,16,"卖家","观察期净额","基期净额","支付额","退款额","排名");
        for(int r=17;r<=22;r++)
        {
            var now=Filter(dash+"$H$3",$"A{r}");var then=Filter(dash+"$K$3",$"A{r}");
            Row(Calc,r,$"S{r-16:00}",$"=D{r}-E{r}","="+Sum("K",then)+"-"+Sum("L",then),
                "="+Sum("K",now),"="+Sum("L",now),$"=COUNTIF($B$17:$B$22,\">\"&B{r})+COUNTIF($B$17:B{r},B{r})");
        }
        Row(Calc,25,"观察期序号",$"=MATCH({dash}$H$3,$A$2:$A$13,0)");
        Row(Calc,26,"基期序号",$"=MATCH({dash}$K$3,$A$2:$A$13,0)");
        Row(Calc,27,"观察期场次","=INDEX(G2:G13,B25)");
        Row(Calc,28,"基期场次","=INDEX(G2:G13,B26)");
        Board["A1"]="直播经营看板     /     LIVE COMMERCE";
        Board["A3"]="站点";Board["D3"]="品类";Board["G3"]="观察周";Board["J3"]="基期周";Board["M3"]="主指标";Board["O3"]="预警线";
        foreach(var (key,col,title) in new[]{("A","B","支付额   USD"),("E","D","净成交额   USD"),("I","E","退款金额率"),("M","F","支付单量")})
        {
            Board[key+"5"]=title;
            Board[key+"6"]=$"=INDEX({aux}{col}2:{col}13,{aux}$B$25)";
            Board[key+"7"]=$"=INDEX({aux}{col}2:{col}13,{aux}$B$26)";
            Board[key+"8"]=key=="I"?"=(I6-I7)*100":$"={key}6-{key}7";
        }
        Board["A9"]=$"=IF({aux}B27=0,\"无场次\",H3&\" · \"&{aux}B27&\" 场\")";
        Board["E9"]=$"=IF({aux}B28=0,\"基期无场次\",K3&\" · \"&{aux}B28&\" 场\")";
        Board["I9"]=$"=INDEX({aux}I2:I13,{aux}$B$25)";
        Board["M9"]="=COUNTIF(G26:G31,\"预警\")";
        Board["A24"]="卖家表现    /    按观察周净额排序";Board["I24"]="站点 × 品类   ·   净额 USD";Board["M24"]="数据核对   ·   差额 USD";
        Row(Board,25,"卖家","本期净额","基期净额","变化","支付额","退款率","预警");
        for(int r=26;r<=31;r++){
            string Item(string c)=>$"INDEX({aux}${c}$17:${c}$22,MATCH({r-25},{aux}$F$17:$F$22,0))";
            Row(Board,r,"="+Item("A"),"="+Item("B"),"="+Item("C"),$"=B{r}-C{r}","="+Item("D"),
                $"=IFERROR({Item("E")}/E{r},0)",$"=IF(E{r}=0,\"—\",IF(F{r}>$P$3,\"预警\",\"正常\"))");
        }
        for(int i=0;i<3;i++){
            Board["H"+(26+i)]=Sites[i+1];Board[new Cell(25,i+9).ToString()]=Categories[i+1];
            for(int j=0;j<3;j++){
                string col=Cell.Column(9+j);int r=i+26;
                string where=$"{Raw("C")},$H$3,{Raw("E")},$H{r},{Raw("F")},{col}$25";
                Board[$"{col}{r}"]=$"=IF(AND(OR($B$3=\"全站\",$B$3=$H{r}),OR($E$3=\"全部\",$E$3={col}$25)),{Sum("K",where)}-{Sum("L",where)},0)";
            }
        }
        Board["H31"]="合计";Board["I31"]="=SUM(I26:K28)";
        Board["M26"]="站点矩阵";Board["M27"]="卖家净额";Board["M28"]="支付合计";Board["M29"]="退款合计";
        Board["N26"]="=ROUND(I31-E6,8)";Board["N27"]="=ROUND(SUM(B26:B31)-E6,8)";
        Board["N28"]="=ROUND(SUM(E26:E31)-A6,8)";
        Board["N29"]=$"=ROUND(SUM({aux}E17:E22)-INDEX({aux}C2:C13,{aux}B25),8)";
        Board["A33"]="浅黄格可编辑     ·     图表保留 12 周，指标卡比较观察周与基期周。金额按原始精度计算，概览显示整数。";
        Board["A34"]="退款金额率 = 退款额 ÷ 支付额     ·     变化按观察周减基期周计算，比例差以百分点表示。核对带显示各项汇总差额。";
    }
}
