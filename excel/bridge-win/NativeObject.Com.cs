using System.Text.Json;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    object NativeObject()
    {
        string? sheetName = Opt("sheet");
        if (sheetName?.Length > 31) throw new ArgumentException("Use an exact sheet name of up to 31 characters.");
        var target = sheetName == null ? book : VisualNamed(book.Object("Sheets"), sheetName);
        string kind = sheetName == null ? "Workbook" : target.Is(NativeRules.Iid("Worksheet")) ? "Worksheet" : "Chart";
        void Verify()
        {
            if (!target.Is(NativeRules.Iid(kind))) throw new InvalidOperationException($"Excel did not return the requested {kind} interface.");
        }
        Verify();
        if (args.TryGetProperty("path", out var path))
        {
            if (path.ValueKind != JsonValueKind.Array || path.GetArrayLength() > 16)
                throw new ArgumentException("Use at most 16 object path steps.");
            foreach (var step in path.EnumerateArray())
            {
                var (edge, next, values) = NativeRules.Step(kind, step);
                if (values is [string name] && edge != "Range")
                {
                    if (edge is "Shapes" or "ChartObjects")
                    {
                        var drawings = target.Object("Shapes");
                        int count = drawings.Int("Count"), matches = 0;
                        for (int i = 1; i <= count; i++)
                        {
                            using var batch = scope.Batch();
                            if (VisualSame(drawings.Item(i).Text("Name"), name)) matches++;
                        }
                        if (matches != 1) throw new ArgumentException("Identify one drawing with a unique name.");
                    }
                    target = VisualNamed(target.Object(edge), name);
                }
                else if (values is [int index] && edge != "Borders")
                {
                    var collection = edge == "Item" ? target : target.Object(edge);
                    int count = collection.Int("Count");
                    if (index > count) throw new ArgumentException($"{edge} has only {count} items.");
                    target = collection.Item(index);
                }
                else target = target.Object(edge, values);
                kind = next;
                Verify();
            }
        }
        string action = Arg("action");
        var input = Scalars("args");
        if (action == "capabilities")
        {
            if (input.Length > 0 || Opt("member") != null) throw new ArgumentException("For capabilities omit member and args.");
            var node = NativeRules.Types[kind];
            return new
            {
                workbook = Workbook,
                sheet = sheetName,
                kind,
                paths = node.Paths,
                get = node.Readable,
                set = node.Writable,
                call = node.Calls,
                notation = "member[:resultType[:argument]]. name = exact name; index = one-based; axes = type (1 category, 2 value, 3 series) and optional group (1 primary, 2 secondary); border = 5..12; a1 = rectangle up to 10,000 cells. Formula/Value2 are single-cell reads. Patterned takes pattern ID 1..54. Other methods have no arguments. Availability depends on Excel and object state."
            };
        }
        string member = Need("member");
        var valuesForCall = NativeRules.Arguments(kind, action, member, input);
        object? result = null;
        if (action == "get")
        {
            if (kind == "Range" && member is "Formula" or "Value2" && Convert.ToDouble(target.Get("CountLarge")) != 1)
                throw new ArgumentException("Use read_range for a matrix.");
            result = target.Get(member);
            if (result is not (null or string or bool or double or int or short or float or long or decimal))
                throw new InvalidOperationException("The property is not a scalar.");
            if (kind == "Range" && member == "Value2") result = Cells.Error(result) ?? result;
        }
        else if (action == "set") target.Set(member, valuesForCall[0]);
        else target.Call(member, valuesForCall);
        return new { workbook = Workbook, sheet = sheetName, kind, action, member, value = result, applied = action != "get" };
    }
}
