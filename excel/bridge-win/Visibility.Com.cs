using System.Globalization;
using System.Reflection;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    VisibilityResult Hidden(Com sheet,Com used,string name,bool rows,Action<string> emit)
    {
        int start=used.Int(rows?"Row":"Column");
        int anchor=used.Int(rows?"Column":"Row");
        int size=used.Object(rows?"Rows":"Columns").Int("Count");
        Cell Edge(int i)=>rows?new(i,anchor):new(anchor,i);
        object? Read(int first,int last,VisibilityMethod method)
        {
            using var lease=scope.Batch();
            string address=VisibilityScan.Span(rows,first,last);
            int height=rows?last-first+1:1048576,width=rows?16384:last-first+1;
            Com? range=null;
            try
            {
                range=method switch {
                    VisibilityMethod.Entire=>sheet.Range($"{Edge(first)}:{Edge(last)}").Object(rows?"EntireRow":"EntireColumn"),
                    VisibilityMethod.Individual=>sheet.Object(rows?"Rows":"Columns").Item(first),
                    _=>sheet.Range(address)
                };

                // Explicit PROPERTYGET avoids the combined METHOD/PROPERTYGET
                // dispatch that some Excel Range implementations reject.
                object? state=method==VisibilityMethod.Address?range.Get("Hidden"):scope.Keep(range.Raw.GetType().InvokeMember("Hidden",
                    BindingFlags.GetProperty|BindingFlags.Public|BindingFlags.Instance,null,range.Raw,null,
                    CultureInfo.GetCultureInfo(1033)));
                // Large ranges can be pruned only when total geometry agrees
                // with every member being visible or hidden. Heterogeneous
                // widths, heights, or a null result force subdivision.
                if(first==last || state is not bool hidden)return state;
                if(range.Get(rows?"Height":"Width") is not double total)return null;
                if(hidden)return total==0 ? true : null;
                if(rows){
                    if(range.Get("RowHeight") is not double each || each<=0)return null;
                    return Math.Abs(each*(last-first+1)-total)<0.01 ? false : null;
                }
                var firstCol=sheet.Object("Columns").Item(first);
                if(range.Get("ColumnWidth") is not double widthInChars || widthInChars<=0 ||
                    firstCol.Get("Width") is not double points || points<=0)return null;
                return Math.Abs(points*(last-first+1)-total)<0.01 ? false : null;
            }
            catch(Exception ex) when (ex is not OutOfMemoryException)
            {
                if (range!=null && ReferenceState.Error(ex).State!="busy")
                {
                    try {
                        address=range.Address();
                        height=range.Object("Rows").Int("Count");
                        width=range.Object("Columns").Int("Count");
                    } catch(Exception metadata) when (metadata is not OutOfMemoryException) {
                        // Keep the requested coordinates when Excel cannot describe the failed range.
                    }
                }
                throw new VisibilityProbeException(new(address,height,width,method.ToString(),
                    $"0x{ex.GetBaseException().HResult:X8}"),ex);
            }
        }
        return VisibilityScan.Run(name,rows,start,size,Read,emit);
    }
}
