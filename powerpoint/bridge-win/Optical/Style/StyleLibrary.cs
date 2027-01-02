using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using J = System.Text.Json.Nodes.JsonObject;

/// <summary>
/// Personal style library on disk. Layout under <c>dir</c>:
///   active.json                  {"id"}
///   &lt;id&gt;/v&lt;N&gt;.json            one immutable profile version, never rewritten
///   &lt;id&gt;/current.json          {"version","name"} pointer, the only mutable file of a profile
/// Every write goes through a temp file and a move, so a crash never leaves a torn file.
/// </summary>
internal sealed class StyleLibrary(string dir)
{
    static readonly Regex IdPattern = new("^[0-9a-f-]{8,36}$"), VersionFile = new(@"^v(\d{1,6})\.json$");
    readonly object gate = new();

    public string? ActiveId
    {
        get
        {
            lock (gate)
            {
                var id = Read(Path.Combine(dir, "active.json"))?["id"]?.ToString();
                return id != null && IdPattern.IsMatch(id) && File.Exists(Pointer(id)) ? id : null;
            }
        }
    }

    /// <summary>Stores the profile as a new version of its id (or v1 of a new id) and makes it current. Returns the stored copy.</summary>
    public J Save(J profile)
    {
        lock (gate)
        {
            var saved = (J)profile.DeepClone();
            string id = saved["id"]?.ToString() ?? Guid.NewGuid().ToString("D");
            saved["id"] = id;
            Directory.CreateDirectory(Dir(id));
            int version = Versions(id).DefaultIfEmpty(0).Max() + 1;
            saved["version"] = version;
            string name = StyleModeler.Clean(saved["name"]?.ToString(), 80) is { Length: > 0 } n ? n : id[..8];
            saved["name"] = name;
            Write(VersionPath(id, version), saved, overwrite: false);
            WritePointer(id, version, name);
            return saved;
        }
    }

    /// <summary>One summary row per profile: id, name, version (current), versions, llmSynthesized, createdUtc, active.</summary>
    public IReadOnlyList<J> List()
    {
        lock (gate)
        {
            var rows = new List<J>();
            if (!Directory.Exists(dir)) return rows;
            string? active = ActiveId;
            foreach (var folder in Directory.GetDirectories(dir).Select(Path.GetFileName).OfType<string>().Where(f => IdPattern.IsMatch(f)))
            {
                try
                {
                    var pointer = Read(Pointer(folder));
                    if (pointer == null) continue;
                    int current = (int)Stats.Num(pointer["version"]);
                    var profile = Read(VersionPath(folder, current));
                    rows.Add(new J
                    {
                        ["id"] = folder,
                        ["name"] = pointer["name"]?.ToString() ?? "",
                        ["version"] = current,
                        ["versions"] = new JsonArray(Versions(folder).Order().Select(v => (JsonNode)v).ToArray()),
                        ["llmSynthesized"] = profile?["llmSynthesized"]?.GetValue<bool>() ?? false,
                        ["createdUtc"] = profile?["createdUtc"]?.ToString() ?? "",
                        ["active"] = folder == active,
                    });
                }
                catch (Exception e) when (e is IOException or System.Text.Json.JsonException or InvalidOperationException) { }   // a damaged profile must not hide the others
            }
            return rows.OrderBy(r => r["name"]!.ToString()).ThenBy(r => r["id"]!.ToString()).ToList();
        }
    }

    /// <summary>The given version, or the current one. The name always reflects the latest rename.</summary>
    public J Get(string id, int? version = null)
    {
        lock (gate)
        {
            var pointer = Read(Pointer(id)) ?? throw new KeyNotFoundException("No such style profile.");
            var profile = Read(VersionPath(id, version ?? (int)Stats.Num(pointer["version"]))) ?? throw new KeyNotFoundException("No such profile version.");
            profile["name"] = pointer["name"]?.ToString() ?? "";
            return profile;
        }
    }

    public void Activate(string id)
    {
        lock (gate)
        {
            if (!File.Exists(Pointer(id))) throw new KeyNotFoundException("No such style profile.");
            Directory.CreateDirectory(dir);
            Write(Path.Combine(dir, "active.json"), new J { ["id"] = id }, overwrite: true);
        }
    }

    public void Rename(string id, string name)
    {
        lock (gate)
        {
            var pointer = Read(Pointer(id)) ?? throw new KeyNotFoundException("No such style profile.");
            if (StyleModeler.Clean(name, 80) is not { Length: > 0 } clean) throw new ArgumentException("Name must not be empty.");
            WritePointer(id, (int)Stats.Num(pointer["version"]), clean);
        }
    }

    /// <summary>Removes the profile with all its versions. Returns false when it did not exist.</summary>
    public bool Delete(string id)
    {
        lock (gate)
        {
            string folder = Dir(id);
            if (!Directory.Exists(folder)) return false;
            if (ActiveId == id) File.Delete(Path.Combine(dir, "active.json"));
            Directory.Delete(folder, recursive: true);
            return true;
        }
    }

    /// <summary>Points current at an older version. Newer versions stay on disk and can be restored the same way.</summary>
    public J Rollback(string id, int toVersion)
    {
        lock (gate)
        {
            var pointer = Read(Pointer(id)) ?? throw new KeyNotFoundException("No such style profile.");
            if (!File.Exists(VersionPath(id, toVersion))) throw new KeyNotFoundException("No such profile version.");
            WritePointer(id, toVersion, pointer["name"]?.ToString() ?? id[..8]);
            return Get(id);
        }
    }

    string Dir(string id) => Path.Combine(dir, IdPattern.IsMatch(id) ? id : throw new ArgumentException("Invalid profile id."));
    string Pointer(string id) => Path.Combine(Dir(id), "current.json");
    string VersionPath(string id, int version) => Path.Combine(Dir(id), $"v{(version > 0 ? version : throw new ArgumentException("Invalid version."))}.json");

    IEnumerable<int> Versions(string id) =>
        Directory.GetFiles(Dir(id), "v*.json").Select(Path.GetFileName).Select(f => VersionFile.Match(f!)).Where(m => m.Success).Select(m => int.Parse(m.Groups[1].Value));

    void WritePointer(string id, int version, string name) => Write(Pointer(id), new J { ["version"] = version, ["name"] = name }, overwrite: true);

    static J? Read(string path) => File.Exists(path) ? JsonNode.Parse(File.ReadAllText(path, Encoding.UTF8)) as J : null;

    static void Write(string path, J content, bool overwrite)
    {
        string temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        File.WriteAllText(temp, content.ToJsonString(Wire.Json), new UTF8Encoding(false));
        try { File.Move(temp, path, overwrite); }
        catch { File.Delete(temp); throw; }
    }
}
