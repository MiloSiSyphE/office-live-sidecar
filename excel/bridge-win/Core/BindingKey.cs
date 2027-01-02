using System.Globalization;
using System.Security.Cryptography;

namespace ExcelLive;

// Win32 HWND values are 32-bit even on Win64.  The handle is a routing hint,
// never an identity. Every acquisition gets a new 96-bit random suffix.
internal static partial class BindingKey
{
    private static partial void RequireTurnMarker(string id,string stamp);

    internal const string Variable = "EXCEL_SIDECAR_BINDING_ID";
    internal const string Lost = "绑定的工作簿已关闭、另存或更换。已暂停，请明确重新选择工作簿。";
    internal static string Create(nint root)
    {
        if (root <= 0 || (long)root > uint.MaxValue) throw new ArgumentException("Excel 窗口无效。");
        return ((uint)root).ToString("x8", CultureInfo.InvariantCulture) +
            Convert.ToHexString(RandomNumberGenerator.GetBytes(12)).ToLowerInvariant();
    }
    internal static nint Window(string? key)
    {
        if (key is not {Length:32} || !key.All(char.IsAsciiHexDigitLower) ||
            !uint.TryParse(key.AsSpan(0,8),NumberStyles.AllowHexSpecifier,CultureInfo.InvariantCulture,out uint hwnd) ||
            hwnd==0)
            throw new InvalidOperationException("没有有效的工作簿绑定。请先导入或选择一个 Excel 窗口。");
        return (nint)hwnd;
    }
    internal static void Require(nint root, string? key, nint? pinned=null)
    {
        if (Window(key)!=root || pinned.HasValue && pinned.Value!=root) throw new InvalidOperationException(Lost);
    }
    internal static void RequireTurn(string? requestId,string? configured,string? stamp)
    {
        // Offline protocol/validation fixtures have neither a live binding
        // nor an Excel handle. Any COM access still requires Attach.
        if(requestId==null && configured==null) return;
        _=Window(configured);
        if(configured!=requestId || stamp is not {Length:64} || !stamp.All(char.IsAsciiHexDigitUpper))
            throw new InvalidOperationException(Lost);
        if(OperatingSystem.IsWindows()) RequireTurnMarker(configured!,stamp);
    }
    internal static void Validate(WorkbookIdentity expected, WorkbookIdentity actual, bool sameObject)
    {
        if (!sameObject || actual!=expected) throw new InvalidOperationException(Lost);
    }
}
