using System.Runtime.Versioning;

namespace ExcelLive;

internal static partial class BindingKey
{
    [SupportedOSPlatform("windows")]
    private static partial void RequireTurnMarker(string id,string stamp) => WorkbookAnchor.RequireTurnMarker(id,stamp);
}
