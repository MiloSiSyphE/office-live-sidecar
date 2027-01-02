namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    object BatchWrite()
    {
        var target = Sheet(Arg("sheet"));
        foreach (var sheet in BatchRules.Validate(args, true))
            if (!VisualSame(Sheet(sheet).Text("Name"), sheet)) throw new ArgumentException("Unresolved local worksheet.");
        // A blank table cell can belong to a calculated column. A normal
        // Excel edit there may fill other rows outside the requested area.
        var tables = target.Object("ListObjects");
        int count = tables.Int("Count");
        var tableAreas = new List<(Cell Start, Cell End)>();
        for (int i = 1; i <= count; i++)
        {
            using var lease = scope.Batch();
            tableAreas.Add(Cell.Rectangle(tables.Item(i).Object("Range").Address()));
        }
        var functions = app.Object("WorksheetFunction");
        var pending = new List<(Com Range, string Address, bool Formula, object?[,] Matrix)>();
        void RequireEmpty(Com area, string address)
        {
            if (area.Get("MergeCells") is not false || area.Get("HasArray") is not false ||
                Convert.ToDouble(functions.Call("CountA",area.Raw)) != 0)
                throw new InvalidOperationException($"批量写入只允许未合并的空白区域。请检查 {address}。");
        }
        foreach (var block in args.GetProperty("blocks").EnumerateArray())
        {
            var (start,end) = BatchRules.Bounds(block, true);
            string address = $"{start}:{end}";
            if (tableAreas.Any(p => p.Start.Row <= end.Row && p.End.Row >= start.Row &&
                p.Start.Col <= end.Col && p.End.Col >= start.Col))
                throw new InvalidOperationException($"批量写入区域 {address} 与现有表格重叠，请选择表格以外的空白区域。");
            var area = target.Range(address);
            RequireEmpty(area,address);
            bool formula = BatchRules.IsFormula(block);
            pending.Add((area,address,formula,Cells.Input(block.GetProperty("values"), formula)));
        }
        foreach (var item in pending)
        {
            // A table, another formula or a concurrent edit can populate later
            // cells after preflight. Never overwrite such a change.
            RequireEmpty(item.Range,item.Address);
            item.Range.Set(item.Formula ? "Formula" : "Value2", item.Matrix.Length == 1 ? item.Matrix[0,0] : item.Matrix);
        }
        return new { workbook = Workbook, sheet = Arg("sheet"), cells = pending.Sum(p => p.Matrix.Length),
            blocks = pending.Select(p => new { range = p.Address, formula = p.Formula }).ToArray() };
    }

    object BatchFormat(TurnJournal? turn,Action ready)
    {
        var target = Sheet(Arg("sheet"));
        bool protect=turn?.IsDelivered(Arg("sheet"),()=>SheetStamp(target))==true;
        var preserved=new List<string>();
        var pending = new List<(Com Range, string Address, RangeStyle Style)>();
        foreach (var patch in args.GetProperty("formats").EnumerateArray())
        {
            var style = new RangeStyle(patch);
            var address = patch.GetProperty("range").GetString()!;
            var range = target.Range(address);
            if(TurnJournal.KeepCardFormat(protect,address,style))preserved.Add(address);
            ValidateFit(range,style);
            pending.Add((range,address,style));
        }
        for(int i=0;i<pending.Count;i++){
            var item=pending[i];
            try { ready(); ApplyStyle(item.Range,item.Style); }
            catch(Exception ex) {
                throw new InvalidOperationException($"批量格式未完成。已完成 {i} 项，第 {i+1} 项 {item.Address} 需核查，后续 {pending.Count-i-1} 项未执行。"+ex.Message,ex);
            }
        }
        if(preserved.Count>0)return new {workbook=Workbook,sheet=Arg("sheet"),
            processed=pending.Select(p=>p.Address).ToArray(), numberFormatPreserved=preserved,note=TurnJournal.FormatNote};
        return new { workbook = Workbook, sheet = Arg("sheet"), formatted = pending.Select(p => p.Address).ToArray() };
    }
}
