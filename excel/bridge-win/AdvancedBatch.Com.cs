using System.Text.Json;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    object AdvancedBatch(nint root,string? expectedBook,TurnJournal? turn)
    {
        if (turn==null) throw new InvalidOperationException("请使用 Chat 的高级模式。此批次要求已绑定的工作簿及写入前快照。");
        var identity=Identity(root,expectedBook);
        TurnJournal.RequireBinding(turn.Folder,identity);
        var sheet=Sheet(Arg("sheet"));
        string name=sheet.Text("Name");
        if (!VisualSame(name,Arg("sheet"))) throw new InvalidOperationException("未找到指定工作表。");
        var result=AdvancedRun.Run(turn,identity,args,step=>{
            using var lease=scope.Batch();
            void Verify()
            {
                if (TurnJournal.Current()?.Folder!=turn.Folder || Identity(root,expectedBook)!=identity ||
                    sheet.Text("Name")!=name || Sheet(name).Text("Name")!=name)
                    throw new InvalidOperationException("当前会话、工作簿或工作表已切换。");
                TurnJournal.RequireBinding(turn.Folder,identity);
            }
            Verify();
            RecheckReferences(root,turn);
            string detail=AdvancedEdit(sheet,step);
            Verify();
            return detail;
        });
        // Use an MCP error result for partial application, so a failed batch
        // never appears as a successful journal entry or a completed turn.
        if (!result.Ok) throw new InvalidOperationException(JsonSerializer.Serialize(result,Program.Json));
        return result;
    }
}
