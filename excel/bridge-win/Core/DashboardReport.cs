using System.Globalization;

namespace ExcelLive;

internal sealed record DashboardPrint(bool Verified,object? Zoom,object? FitToPagesWide,object? FitToPagesTall,
    int? Orientation,bool? CenterHorizontally,string? PrintArea,string? Failure);

internal sealed record DashboardContrast(string Cell,string Ink,string Fill,double Ratio,bool Passed);

internal static class DashboardReport
{
    // WCAG sRGB relative luminance, using the original (unrounded) ratio for tests.
    static double Luminance(string color)
    {
        static double Linear(int x) {
            double n=(x&255)/255d;
            return n<=.04045?n/12.92:Math.Pow((n+.055)/1.055,2.4);
        }
        int c=Cells.OleColor(color);
        return .2126*Linear(c)+.7152*Linear(c>>8)+.0722*Linear(c>>16);
    }

    internal static double Contrast(string ink,string fill)
    {
        double a=Luminance(ink),b=Luminance(fill);
        return (Math.Max(a,b)+.05)/(Math.Min(a,b)+.05);
    }

    internal static string LegibleInk(string ink,string fill)
    {
        if (Contrast(ink,fill)>=4.5) return ink;
        int c=Cells.OleColor(ink);
        for (int i=19;i>=0;i--){
            int Dim(int channel) => ((channel&255)*i+10)/20;
            string darker=Cells.HexColor(Dim(c)|(Dim(c>>8)<<8)|(Dim(c>>16)<<16));
            if(Contrast(darker,fill)>=4.5)return darker;
        }
        return "#FFFFFF";
    }

    internal static DashboardContrast Sample(string cell,string ink,string fill)
    {
        double ratio=Contrast(ink,fill);
        return new(cell,ink,fill,Math.Floor(ratio*1000)/1000,ratio>=4.5);
    }

    // Preserve partial evidence (for instance a readable PrintArea on a machine
    // with no printer). A missing property must never be coerced to zero/false.
    internal static DashboardPrint Print(Func<string,object?> read,string? expectedRange=null)
    {
        var errors=new List<string>();
        object? Property(string name) {
            try{return read(name);}
            catch(Exception e) when(ReferenceState.Error(e)!=ReferenceState.Busy){
                errors.Add($"{name} 0x{e.GetBaseException().HResult:X8}");
                return null;
            }
        }
        static int? Integer(object? x){
            if(x is not (int or long or double or float or short or decimal))return null;
            double v=Convert.ToDouble(x,CultureInfo.InvariantCulture);
            return v is >=int.MinValue and <=int.MaxValue && v==Math.Truncate(v)?(int)v:null;
        }
        static object? Setting(object? v)=>v is bool?v:Integer(v);
        object? zoom=Setting(Property("Zoom"));
        object? wide=Setting(Property("FitToPagesWide")),tall=Setting(Property("FitToPagesTall"));
        int? orientation=Integer(Property("Orientation"));
        bool? centered=Property("CenterHorizontally") as bool?;
        string? area=Property("PrintArea") as string;
        bool areaOk=false;
        if(!string.IsNullOrWhiteSpace(area)){
            try{
                var actual=Cell.Rectangle(area);
                areaOk=expectedRange==null||Cell.Rectangle(expectedRange)==actual;
            }catch(ArgumentException){ /* multiple areas cannot be one verified rectangle */ }
        }
        bool ok=zoom is false&&wide is 1&&tall is 1&&orientation==2&&centered==true&&areaOk;
        return new(ok,zoom,wide,tall,orientation,centered,area,ok?null:
            errors.Count>0?"未能读取 "+string.Join("、",errors):"未核实横向居中、关闭打印缩放、指定区域及单页宽高。");
    }

    // VisibleRange includes the last partially visible column. Estimate the fully
    // visible width from preceding columns in worksheet points, then verify once.
    internal static int FitZoom(int current,double fullyVisibleWidth,double canvasWidth)
    {
        if(current is <10 or >400 || !(fullyVisibleWidth>0) || !(canvasWidth>0) ||
           !double.IsFinite(fullyVisibleWidth)||!double.IsFinite(canvasWidth))
            throw new ArgumentException("无法估计看板可见宽度。");
        if(fullyVisibleWidth >= canvasWidth || current<=40)return current;
        return Math.Max(40,(int)Math.Floor(current*fullyVisibleWidth/canvasWidth*.99));
    }
}
