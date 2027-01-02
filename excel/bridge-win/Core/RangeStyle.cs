using System.Text.Json;

namespace ExcelLive;

// A sparse patch. Only literal property names from this file reach Excel.
// Validate the entire patch before taking a snapshot or starting COM writes.
internal sealed class RangeStyle
{
    internal static readonly Dictionary<string, int> Horizontal = new()
        { ["general"] = 1, ["left"] = -4131, ["center"] = -4108, ["right"] = -4152 };
    internal static readonly Dictionary<string, int> Vertical = new()
        { ["top"] = -4160, ["center"] = -4108, ["bottom"] = -4107 };
    internal readonly List<(string Member, object Value)> Range = [];
    internal readonly List<(string Member, object Value)> Font = [];
    internal readonly List<int> Borders = [];
    internal readonly List<string> Fit = [];
    internal readonly int? Background, BorderColor;
    internal readonly (double Threshold, int Color)? Highlight;

    // Tool.Validate has already checked types and enum membership.
    internal RangeStyle(JsonElement args)
    {
        var (a, b) = Cell.Rectangle(args.GetProperty("range").GetString()!);
        string? Text(string key) => args.TryGetProperty(key, out var x) ? x.GetString() : null;
        int? Color(string key) => Text(key) is string hex ? Cells.OleColor(hex) : null;
        string Literal(string value, int limit)
        {
            if (value.Length > limit || value.Any(char.IsControl) || value.TrimStart().StartsWith('='))
                throw new ArgumentException($"Use literal format text of up to {limit} characters.");
            return value;
        }
        if (Text("number_format") is string number) Range.Add(("NumberFormat", Literal(number, 255)));
        if (Text("horizontal_align") is string h) Range.Add(("HorizontalAlignment", Horizontal[h]));
        if (Text("vertical_align") is string v) Range.Add(("VerticalAlignment", Vertical[v]));
        if (args.TryGetProperty("wrap_text", out var wrap)) Range.Add(("WrapText", wrap.GetBoolean()));
        Background = Color("bg_color_hex");
        if (Text("font_name") is string face) Font.Add(("Name", Literal(face, 31)));
        if (args.TryGetProperty("font_size", out var points))
        {
            double size = points.GetDouble();
            if (size is < 1 or > 400) throw new ArgumentException("Use font_size between 1 and 400 points.");
            Font.Add(("Size", size));
        }
        if (Color("font_color_hex") is int ink) Font.Add(("Color", ink));
        if (args.TryGetProperty("font_bold", out var bold)) Font.Add(("Bold", bold.GetBoolean()));
        if (args.TryGetProperty("font_italic", out var italic)) Font.Add(("Italic", italic.GetBoolean()));

        BorderColor = Color("border_color_hex");
        string? border = Text("border");
        if (border == null && BorderColor != null)
            throw new ArgumentException("Specify border when using border_color_hex.");
        if (border == "bottom") Borders.Add(9);
        if (border is "outline" or "grid")
        {
            Borders.AddRange([7, 8, 9, 10]); // left, top, bottom, right. Never touch diagonals.
            if (border == "grid" && a.Col < b.Col) Borders.Add(11);
            if (border == "grid" && a.Row < b.Row) Borders.Add(12);
        }
        // Measure the requested rectangle, not the entire UsedRange. Fit columns
        // first because wrapped text height depends on the final column width.
        if (Text("autofit") is "columns" or "both") Fit.Add("Columns");
        if (Text("autofit") is "rows" or "both") Fit.Add("Rows");
        if (args.TryGetProperty("highlight_above", out var threshold) != args.TryGetProperty("highlight_color", out var highlight))
            throw new ArgumentException("Supply both highlight_above and highlight_color.");
        if (threshold.ValueKind == JsonValueKind.Number)
            Highlight = (threshold.GetDouble(), Cells.OleColor(highlight.GetString()!));
        if (Range.Count + Font.Count + Borders.Count + Fit.Count == 0 && Background == null && Highlight == null)
            throw new ArgumentException("No format options provided.");
    }
}
