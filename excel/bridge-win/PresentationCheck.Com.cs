namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    object CheckPresentation()
    {
        var tab=Sheet(Arg("sheet"));
        DashboardPrint print;
        try {
            var page=tab.Object("PageSetup");
            print=DashboardReport.Print(k=>page.Get(k));
        }catch(Exception error) when(ReferenceState.Error(error)!=ReferenceState.Busy) {
            print=new(false,null,null,null,null,null,null,$"未能读取页面设置 (0x{error.GetBaseException().HResult:X8})。");
        }
        return PresentationCheck.Results(args,print);
    }
}
