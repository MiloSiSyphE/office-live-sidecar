// COM-free contract shared by the v2.1 style / solver / critic layers.
// RULE: nothing under bridge-win/Optical/ may reference COM, `dynamic`, System.Runtime.InteropServices
// or the `Office` class. tests/optical-boundary.py enforces this. The only COM-touching code lives
// in bridge-win/OpticalHost.cs and implements the interfaces below.
using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

/// <summary>One shape on a slide, in points. Kind: title, body, text, picture, chart, table, shape.</summary>
internal sealed record ShapeBox(int Id, string Kind, double X, double Y, double W, double H, double FontPt = 0, int TextChars = 0, bool Locked = false, bool MixedFonts = false)
{
    public double Right => X + W;
    public double Bottom => Y + H;
    public bool HasText => TextChars > 0 && (FontPt > 0 || TextMinHeight > 0);
    public int TextLineCount { get; init; } = 1;
    public double TextMinHeight { get; init; }
    public double TextMinWidth { get; init; }
}

internal sealed record Slide2D(double Width, double Height, IReadOnlyList<ShapeBox> Boxes);

/// <summary>Target geometry for one shape. FontPt 0 means leave the font untouched.</summary>
internal sealed record Move(int Id, double X, double Y, double W, double H, double FontPt);

internal sealed record Plan(IReadOnlyList<Move> Moves)
{
    public static readonly Plan Empty = new(Array.Empty<Move>());
}

/// <summary>Distribution of one style metric across reference decks.</summary>
internal sealed record Dist(double Mean, double Variance, double P10, double P50, double P90, int N, double Confidence)
{
    public double Std => Math.Sqrt(Math.Max(0, Variance));
    public J ToJson() => new() { { "mean", Mean }, { "variance", Variance }, { "p10", P10 }, { "p50", P50 }, { "p90", P90 }, { "n", (double)N }, { "confidence", Confidence } };
    public static Dist FromJson(JsonNode? node)
    {
        var o = node as J ?? throw new FormatException("distribution must be an object");
        double D(string k) => o[k]?.GetValue<double>() ?? 0;
        return new Dist(D("mean"), D("variance"), D("p10"), D("p50"), D("p90"), (int)D("n"), D("confidence"));
    }
}

/// <summary>Hard limits and soft targets the solvers enforce. Derived from a Style Profile or defaults.</summary>
internal sealed record Constraints(
    double MarginLeft, double MarginRight, double MarginTop, double MarginBottom,
    double MinFontPt, double MinGap, int GridCols = 24, int GridRows = 16, double LineSpacing = 1.2)
{
    public static Constraints Default(double slideWidth, double slideHeight) => new(
        slideWidth * 0.05, slideWidth * 0.05, slideHeight * 0.06, slideHeight * 0.06, 11, 6);
}

internal enum OpticalStage { ShadowClone, GeometrySolve, VisualReview, Apply }

internal sealed record OpticalProgress(OpticalStage Stage, string State, string Detail = "");

/// <summary>Structured result of the visual critic. Scores are 0..10.</summary>
internal sealed record CriticVerdict(double Whitespace, double Contrast, double Flow, double Balance, bool Pass,
    IReadOnlyList<CriticHint> Hints, string Summary, IReadOnlyList<CriticHintIssue> RejectedHints);

/// <summary>A suggestion from the critic: nudge/resize/scale font of one shape, in points. Advisory only.</summary>
internal sealed record CriticHint(int Id, double Dx, double Dy, double Dw, double Dh, double FontScale);

internal sealed record CriticHintIssue(int? Id, string Reason);

// ---- boundary interfaces: COM implementations live only in OpticalHost.cs ----

/// <summary>Host boundary 1: SaveCopyAs of the pinned deck to a private path. Returns the shadow .pptx path.</summary>
internal interface IShadowCloner { string Clone(CancellationToken ct); }

/// <summary>Host boundary 2: off-screen PNG export of one slide of a shadow deck. Must not touch the foreground window.</summary>
internal interface ISlideRenderer { void RenderPng(string deckPath, int slideIndex, string pngPath, CancellationToken ct); }

internal sealed record WriteBack(bool Verified, IReadOnlyList<ShapeBox> Actual, string Detail);

/// <summary>Host boundary 3: one-shot in-place batch write to the pinned deck with readback.</summary>
internal interface ISlideWriter { WriteBack Apply(Plan plan, CancellationToken ct); }

/// <summary>Local multimodal / text model. Implemented by ClaudeCli (already logged-in local Claude Code, no API key).</summary>
internal interface ILlmClient
{
    bool Available { get; }
    /// <summary>Read-only call. imagePath (optional) is a single temp PNG the model may read. Throws LlmUnavailableException.</summary>
    string Complete(string system, string prompt, string? imagePath, CancellationToken ct);
}

internal class LlmUnavailableException(string message, Exception? inner = null) : Exception(message, inner);
internal sealed class LlmEmptyReplyException() : LlmUnavailableException("Claude Code returned an empty reply.");
