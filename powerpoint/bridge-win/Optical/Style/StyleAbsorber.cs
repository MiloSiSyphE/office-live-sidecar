using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

/// <summary>Extract, model, then synthesize. 2-3 decks are recommended; a single deck is accepted but flagged.</summary>
internal static class StyleAbsorber
{
    const int MaxDecks = 5;

    public static J Absorb(IReadOnlyList<string> paths, ILlmClient? llm, string? name, CancellationToken ct)
    {
        if (paths.Count is < 1 or > MaxDecks) throw new ArgumentException($"Give 1 to {MaxDecks} decks (2-3 recommended).");
        var decks = new List<DeckFeatures>();
        foreach (var path in paths)
        {
            ct.ThrowIfCancellationRequested();
            decks.Add(StyleExtractor.Extract(path));
        }
        if (decks.All(d => d.Slides.Count == 0)) throw new InvalidDataException("No readable slides in the given decks.");
        var profile = StyleModeler.Build(decks, name);
        if (decks.Count == 1) ((JsonArray)profile["lowConfidence"]!).Add("singleDeck");
        return StyleSynthesizer.Synthesize(profile, llm, ct);
    }
}
