using System.Runtime.InteropServices;

namespace ExcelLive;

internal static partial class Cells
{
    public static string? Error(object? value)
    {
        int n = value switch { ErrorWrapper w => w.ErrorCode, int i when (i & 0xFFFF0000) == 0x800A0000 => i, _ => 0 };
        return (n & 0xFFFF) switch
        {
            2000 => "#NULL!", 2007 => "#DIV/0!", 2015 => "#VALUE!", 2023 => "#REF!",
            2029 => "#NAME?", 2036 => "#NUM!", 2042 => "#N/A", 2043 => "#GETTING_DATA",
            2045 => "#SPILL!", 2046 => "#CONNECT!", 2047 => "#BLOCKED!", 2048 => "#UNKNOWN!",
            2049 => "#FIELD!", 2050 => "#CALC!", _ => n == 0 ? null : $"#ERROR({n & 0xFFFF})"
        };
    }

    // Excel returns a scalar for one cell and a 1-based SAFEARRAY for rectangles.
    public static object? At(object? data, int row, int col)
    {
        if (data is Array a && a.Rank == 2)
            return a.GetValue(row + a.GetLowerBound(0), col + a.GetLowerBound(1));
        if (row != 0 || col != 0) throw new InvalidOperationException("Excel returned fewer cells than expected.");
        return data;
    }

    public static object?[][] Matrix(object? data, int rows, int cols)
    {
        var output = new object?[rows][];
        for (int r = 0; r < rows; r++)
        {
            output[r] = new object?[cols];
            for (int c = 0; c < cols; c++)
            {
                var value = At(data, r, c);
                output[r][c] = Error(value) ?? value;
            }
        }
        return output;
    }
}
