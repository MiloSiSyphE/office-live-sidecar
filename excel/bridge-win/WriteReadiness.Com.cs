using System.Runtime.InteropServices;

namespace ExcelLive;

internal static partial class WriteReadiness
{
    private static partial Exception NotReady() => new COMException("Excel is not ready",unchecked((int)0x800AC472));
}
