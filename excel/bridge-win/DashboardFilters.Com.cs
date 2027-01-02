namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    static bool IsLiveDashboard(Com dash)
    {
        foreach(var (address,label) in new[]{("A3","站点"),("D3","品类"),("G3","观察周"),("J3","基期周"),("M3","主指标"),("O3","预警线")})
            if(!Equals(dash.Range(address).Get("Value2"),label)) return false;
        return new[]{"A6","E6","I6","M6"}.All(a=>dash.Range(a).Get("HasFormula") is true);
    }

    object SetDashboardFilters(Action ready)
    {
        if(task==null) throw new InvalidOperationException("请在已固定工作簿且有写入快照的 Chat 中操作。");
        var changes=FilterSpec.Parse(args);
        string sheet=Arg("sheet");
        var dash=Sheet(sheet);
        string stamp=SheetStamp(dash);
        void Guard()
        {
            ready();
            if(book.Get("ReadOnly") is not false || dash.Get("ProtectContents") is not false ||
                dash.Text("Name")!=sheet || SheetStamp(Sheet(sheet))!=stamp)
                throw new InvalidOperationException("看板只读、受保护或已变更。");
        }
        Guard();
        if(!IsLiveDashboard(dash)) throw new InvalidOperationException("看板标签或指标公式不完整，未修改。");
        object ReadControl(DashboardControl control)
        {
            using var lease=scope.Batch();
            var cell=dash.Range(control.Cell);
            if(cell.Get("MergeCells") is not false || cell.Get("HasFormula") is not false || cell.Get("HasArray") is not false ||
                Probe(()=>cell.Maybe("ListObject"))!=null || Probe(()=>cell.Maybe("PivotTable"))!=null)
                throw new InvalidOperationException("输入格已合并、包含公式或属于其他数据对象。");
            var rule=cell.Object("Validation");
            bool list=control.Items!=null;
            if(!HasValidation(rule) || !FilterSpec.MatchesRule(control,rule.Int("Type"),rule.Text("Formula1"),
                list?null:rule.Text("Formula2"),list?0:rule.Int("Operator")) ||
                rule.Get("Value") is not true || rule.Get("ShowError") is not true || rule.Get("IgnoreBlank") is not false ||
                rule.Int("AlertStyle")!=1 || (list && rule.Get("InCellDropdown") is not true))
                throw new InvalidOperationException("现有验证规则或输入不符合看板定义。未更改验证。");
            var value=cell.Get("Value2");
            if(list && value is string s && control.Items!.Contains(s)) return s;
            if(!list && value is double d && d is >=0 and <=1) return d;
            throw new InvalidOperationException("现有值超出已验证的选项或比例范围。");
        }
        var changed=FilterSpec.Apply(changes,ReadControl,(control,expected,value)=>{
            Guard();
            if(!Equals(ReadControl(control),expected)) throw new InvalidOperationException("原值发生变化，停止覆盖。");
            dash.Range(control.Cell).Set("Value2",value);
        });
        return new {workbook=Workbook,sheet,changed,verified=changes.ToDictionary(c=>c.Control.Cell,c=>c.Value),
            validationPreserved=true};
    }
}
