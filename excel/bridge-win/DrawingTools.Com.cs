using System.Text.Json;

namespace ExcelLive;

internal sealed partial class ExcelComClient
{
    internal object RunDrawing(string name)
    {
        if (Opt("expected_workbook") is string expected && expected != Workbook)
            throw new InvalidOperationException("Pinned workbook changed. Refresh the context.");
        return name switch
        {
            "list_shapes" => ListShapes(),
            "modify_shape" => ModifyShape(),
            "list_slicers" => ListSlicers(),
            "filter_slicer" => FilterSlicer(),
            "create_slicer" => CreateSlicer(),
            _ => throw new ArgumentException("Unknown drawing tool.")
        };
    }

    int DrawingOffset => args.TryGetProperty("offset", out var offset) ? offset.GetInt32() : 0;

    static Com DrawingNamed(Com collection, string name)
    {
        var item = collection.Item(name);
        if (item.Text("Name") != name)
            throw new InvalidOperationException("Object name mismatch. Inspect the workbook again.");
        return item;
    }

    Com UniqueShape(Com shapes, string name)
    {
        // Excel allows duplicate names after pasting. Item(name) alone
        // silently targets the first copy, even if another copy was selected.
        int count = shapes.Int("Count"), matches = 0;
        for (int i = 1; i <= count; i++)
        {
            using var batch = scope.Batch();
            if (StringComparer.OrdinalIgnoreCase.Equals(shapes.Item(i).Text("Name"), name)) matches++;
        }
        if (matches != 1)
            throw new InvalidOperationException($"Found {matches} drawings named {name}. Confirm a unique name with list_shapes.");
        return DrawingNamed(shapes, name);
    }

    static string? DrawingColor(Com layer) => Probe(() =>
    {
        if (layer.Int("Visible") == 0) return null;
        int color = layer.Object("ForeColor").Int("RGB");
        return Cells.HexColor(color);
    });

    static object DescribeShape(Com shape)
    {
        var text = Probe(() => shape.Object("TextFrame2").Object("TextRange"));
        var font = Probe(() => text?.Object("Font"));
        return new
        {
            name = shape.Text("Name"), shapeType = shape.Int("Type"),
            range = Probe(() => shape.Object("TopLeftCell").Address() + ":" + shape.Object("BottomRightCell").Address()),
            left = shape.Get("Left"), top = shape.Get("Top"), width = shape.Get("Width"), height = shape.Get("Height"),
            text = Probe(() => text == null ? null : Clip(text.Text("Text"), 2000)),
            altText = Probe(() => Clip(shape.Text("AlternativeText"), 1000)),
            fontSize = Probe(() => font?.Get("Size")), bold = Probe<bool?>(() => font == null ? null : font.Int("Bold") == -1),
            fontColor = Probe(() => font == null ? null : DrawingColor(font.Object("Fill"))),
            fillColor = Probe(() => DrawingColor(shape.Object("Fill"))),
            lineColor = Probe(() => DrawingColor(shape.Object("Line")))
        };
    }

    object ListShapes()
    {
        var shapes = Sheet(Arg("sheet")).Object("Shapes");
        int total = shapes.Int("Count"), offset = DrawingOffset;
        var output = new List<object>();
        if (Opt("shape_name") is string name)
            output.Add(DescribeShape(UniqueShape(shapes, name)));
        else
            for (int i = offset; i < total && output.Count < 100; i++)
            {
                using var batch = scope.Batch();
                output.Add(DescribeShape(shapes.Item(i+1)));
            }
        return new { workbook = Workbook, sheet = Arg("sheet"), total, shapes = output,
            nextOffset = Opt("shape_name") == null && offset < total - output.Count ? offset + output.Count : (int?)null };
    }

    readonly record struct DrawingBox(double Left, double Top, double Width, double Height);

    DrawingBox DrawingArea(Com sheet, string address, string name, bool moving)
    {
        var (a, b) = Cell.Rectangle(address);
        if ((long)(b.Row - a.Row + 1) * (b.Col - a.Col + 1) > 50000)
            throw new ArgumentException("Choose a smaller destination.");
        var area = sheet.Range(address);
        if (Convert.ToDouble(app.Object("WorksheetFunction").Call("CountA", area.Raw)) != 0)
            throw new ArgumentException("The destination contains data.");
        var box = new DrawingBox(Convert.ToDouble(area.Get("Left")), Convert.ToDouble(area.Get("Top")),
            Convert.ToDouble(area.Get("Width")), Convert.ToDouble(area.Get("Height")));
        if (box.Width < 1 || box.Height < 1) throw new ArgumentException("Destination is hidden.");
        var shapes = sheet.Object("Shapes");
        int count = shapes.Int("Count");
        for (int i = 1; i <= count; i++)
        {
            using var batch = scope.Batch();
            var shape = shapes.Item(i);
            if (StringComparer.OrdinalIgnoreCase.Equals(shape.Text("Name"), name))
            {
                if (moving) continue;
                throw new ArgumentException("Drawing name already in use.");
            }
            double x = Convert.ToDouble(shape.Get("Left")), y = Convert.ToDouble(shape.Get("Top"));
            if (x < box.Left + box.Width && x + Convert.ToDouble(shape.Get("Width")) > box.Left &&
                y < box.Top + box.Height && y + Convert.ToDouble(shape.Get("Height")) > box.Top)
                throw new ArgumentException("The destination overlaps another drawing.");
        }
        return box;
    }

    static void DrawColor(Com layer, int color, bool solid)
    {
        layer.Set("Visible", -1);
        if (solid) layer.Call("Solid");
        layer.Object("ForeColor").Set("RGB", color);
    }

    object ModifyShape()
    {
        var sheet = Sheet(Arg("sheet"));
        var shapes = sheet.Object("Shapes");
        string name = Arg("shape_name");
        bool add = Opt("action") == "add_textbox";
        string? text = Opt("text"), alt = Opt("alt_text"), dest = Opt("dest_range");
        int? Color(string key) => Opt(key) is string c ? Cells.OleColor(c) : null;
        int? fill = Color("fill_color_hex"), line = Color("line_color_hex"), ink = Color("font_color_hex");
        double? size = args.TryGetProperty("font_size", out var sz) ? sz.GetDouble() : null;
        bool? bold = args.TryGetProperty("font_bold", out var b) ? b.GetBoolean() : null;
        bool fontEdit = size != null || ink != null || bold != null;
        if (size is < 1 or > 400 || text?.Length > 32767) throw new ArgumentException("Invalid font size or text length.");
        if (!fontEdit && text == null && fill == null && line == null && dest == null && alt == null)
            throw new ArgumentException("Provide at least one change.");
        if (add && (name.Length > 255 || name.Any(char.IsControl) || text == null || dest == null || args.TryGetProperty("expected_type", out _)))
            throw new ArgumentException("Provide a short new shape name, text and dest_range for add_textbox.");
        DrawingBox box = dest == null ? default : DrawingArea(sheet, dest, name, !add);
        var shape = add ? shapes.Object("AddTextbox", 1, box.Left, box.Top, box.Width, box.Height)
                        : UniqueShape(shapes, name);
        try
        {
            int type = shape.Int("Type");
            if (args.TryGetProperty("expected_type", out var t) && t.GetInt32() != type || type is 3 or 25)
                throw new ArgumentException("Unexpected shape type or specialized object. Inspect the target again.");
            if ((fontEdit || text != null || fill != null) && type is not (1 or 17 or 2))
                throw new ArgumentException("Text and fills require an AutoShape, callout or text box.");
            if (add) shape.Set("Name", name);
            if (fontEdit || text != null)
            {
                var range = shape.Object("TextFrame2").Object("TextRange");
                if (text != null) range.Set("Text", text);
                if (fontEdit)
                {
                    var font = range.Object("Font");
                    if (size != null) font.Set("Size", size.Value);
                    if (bold != null) font.Set("Bold", bold.Value ? -1 : 0);
                    if (ink != null) DrawColor(font.Object("Fill"), ink.Value, true);
                }
            }
            if (fill != null) DrawColor(shape.Object("Fill"), fill.Value, true);
            if (line != null) DrawColor(shape.Object("Line"), line.Value, false);
            if (alt != null) shape.Set("AlternativeText", alt);
            if (!add && dest != null)
            {
                if (shape.Int("LockAspectRatio") == -1)
                {
                    double width = Convert.ToDouble(shape.Get("Width")), height = Convert.ToDouble(shape.Get("Height"));
                    if (width * box.Height >= height * box.Width) shape.Set("Width", box.Width);
                    else shape.Set("Height", box.Height);
                }
                else { shape.Set("Width", box.Width); shape.Set("Height", box.Height); }
                shape.Set("Left", box.Left);
                shape.Set("Top", box.Top);
            }
            return new { workbook = Workbook, sheet = Arg("sheet"), shape = DescribeShape(shape) };
        }
        catch
        {
            if (add) shape.Call("Delete");
            throw;
        }
    }

    // Yield only inside the caller's iteration. Each cache and all its child
    // dispatches are released on advancing, including on early return.
    IEnumerable<(Com Cache, Com Slicer)> DrawingSlicers(string? sheet, string? name)
    {
        var caches = book.Object("SlicerCaches");
        int count = caches.Int("Count");
        for (int i = 1; i <= count; i++)
        {
            using var batch = scope.Batch();
            var cache = caches.Item(i);
            var controls = cache.Object("Slicers");
            int n = controls.Int("Count");
            for (int j = 1; j <= n; j++)
            {
                using var itemBatch = scope.Batch();
                var control = controls.Item(j);
                if (name != null && control.Text("Name") != name) continue;
                if (sheet != null && control.Object("Shape").Object("Parent").Text("Name") != sheet) continue;
                yield return (cache, control);
            }
        }
    }

    object DescribeSlicer(Com cache, Com slicer)
    {
        var frame = slicer.Object("Shape");
        var source = Probe(() => cache.Maybe("SlicerItems"));
        int total = source?.Int("Count") ?? 0, offset = DrawingOffset;
        var items = new List<object>();
        for (int i = offset; i < total && items.Count < 100; i++)
        {
            using var batch = scope.Batch();
            var item = source!.Item(i+1);
            items.Add(new { name = item.Text("Name"), caption = item.Text("Caption"), selected = item.Get("Selected") });
        }
        return new
        {
            name = slicer.Text("Name"), caption = slicer.Text("Caption"),
            sheet = frame.Object("Parent").Text("Name"), shapeName = frame.Text("Name"),
            range = Probe(() => frame.Object("TopLeftCell").Address() + ":" + frame.Object("BottomRightCell").Address()),
            cache = cache.Text("Name"), source = Probe(() => cache.Text("SourceName")),
            olap = Probe(() => cache.Get("OLAP")), filterCleared = Probe(() => cache.Get("FilterCleared")),
            table = Probe(() => cache.Object("ListObject").Text("Name")),
            pivots = Probe(() => SampleNames(cache.Object("PivotTables"), 50), []),
            slicerCount = cache.Object("Slicers").Int("Count"),
            itemCount = source == null ? (int?)null : total, items,
            nextOffset = offset < total - items.Count ? offset + items.Count : (int?)null
        };
    }

    object ListSlicers()
    {
        var slicers = DrawingSlicers(Opt("sheet"), Opt("slicer_name"))
            .Select(pair => DescribeSlicer(pair.Cache, pair.Slicer)).ToList();
        return new { workbook = Workbook, slicers };
    }

    object FilterSlicer()
    {
        bool clear = args.TryGetProperty("clear", out var c) && c.GetBoolean();
        if (clear == args.TryGetProperty("items", out var values))
            throw new ArgumentException("Specify either clear=true or items.");
        var names = new HashSet<string>(StringComparer.Ordinal);
        if (!clear)
        {
            foreach (var value in values.EnumerateArray())
                if (value.ValueKind != JsonValueKind.String || !names.Add(value.GetString()!))
                    throw new ArgumentException("Use unique item name strings.");
            if (names.Count == 0) throw new ArgumentException("To clear a filter use clear=true.");
        }
        foreach (var (cache, slicer) in DrawingSlicers(Arg("sheet"), Arg("slicer_name")))
        {
            if (Opt("expected_cache") is string expected && cache.Text("Name") != expected)
                throw new InvalidOperationException("The slicer cache changed. Inspect the slicer again.");
            if (clear) cache.Call("ClearAllFilters");
            else
            {
                if (cache.Get("OLAP") is true || Probe(() => cache.Int("SlicerCacheType")) == 2)
                    throw new ArgumentException("Item selection requires a non-OLAP, non-timeline slicer.");
                var items = cache.Object("SlicerItems");
                int count = items.Int("Count");
                if (count > 5000) throw new ArgumentException("This slicer has too many items to edit in one call.");
                var changes = new List<(string Name, bool Select)>();
                int matched = 0;
                for (int i = 1; i <= count; i++)
                {
                    using var batch = scope.Batch();
                    var item = items.Item(i);
                    string name = item.Text("Name");
                    bool select = names.Contains(name);
                    if (select) matched++;
                    if (select != (bool)item.Get("Selected")!) changes.Add((name, select));
                }
                if (matched != names.Count) throw new ArgumentException("Unknown slicer item. Check list_slicers.");
                // Never deselect the final visible item. Resolve by name since
                // Excel may reorder the cache while its filter is changing.
                var applied = new Stack<(string Name, bool Select)>();
                try
                {
                    foreach (var edit in changes.OrderByDescending(e => e.Select))
                    {
                        using var batch = scope.Batch();
                        DrawingNamed(items, edit.Name).Set("Selected", edit.Select);
                        applied.Push(edit);
                    }
                }
                catch
                {
                    foreach (var edit in applied)
                    {
                        using var batch = scope.Batch();
                        DrawingNamed(items, edit.Name).Set("Selected", !edit.Select);
                    }
                    throw;
                }
            }
            return new { workbook = Workbook, slicer = DescribeSlicer(cache, slicer) };
        }
        throw new ArgumentException("Slicer missing on this sheet. Inspect the workbook again.");
    }

    object CreateSlicer()
    {
        string? table = Opt("table_name"), pivot = Opt("pivot_name");
        if ((table == null) == (pivot == null)) throw new ArgumentException("Specify table_name or pivot_name.");
        string field = Arg("field"), name = Arg("slicer_name"), caption = Opt("caption") ?? field;
        if (name.Any(char.IsControl) || name.Length > 255 || caption.Length > 255 || DrawingSlicers(null, name).Any())
            throw new ArgumentException("Use a unique slicer name and a short caption.");
        var src = Sheet(Arg("source_sheet"));
        var dst = Sheet(Arg("dest_sheet"));
        var data = DrawingNamed(src.Object(table != null ? "ListObjects" : "PivotTables"), table ?? pivot!);
        if (pivot != null && data.Object("PivotCache").Get("OLAP") is true)
            throw new ArgumentException("This tool supports non-OLAP pivots.");
        var column = DrawingNamed(data.Object(table != null ? "ListColumns" : "PivotFields"), field);
        var box = DrawingArea(dst, Arg("dest_range"), name, false);
        var caches = book.Object("SlicerCaches");
        var before = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int count = caches.Int("Count");
        for (int i = 1; i <= count; i++)
        {
            using var batch = scope.Batch();
            before.Add(caches.Item(i).Text("Name"));
        }
        var cache = caches.Object(table != null ? "Add2" : "Add", data.Raw,
            table != null ? column.Text("Name") : column.Text("SourceName"));
        Com? added = null;
        try
        {
            // Slicers.Add uses Top, Left (opposite to Shapes.AddTextbox).
            added = cache.Object("Slicers").Object("Add", dst.Raw, Type.Missing, name, caption,
                box.Top, box.Left, box.Width, box.Height);
            return new { workbook = Workbook, slicer = DescribeSlicer(cache, added) };
        }
        catch
        {
            if (!before.Contains(cache.Text("Name"))) cache.Call("Delete");
            else added?.Call("Delete");
            throw;
        }
    }
}
