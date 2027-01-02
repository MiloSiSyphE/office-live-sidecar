using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace ExcelLive;

// Only the digest is persisted. A second copy with the same filename must
// never be allowed to borrow another window's backup.
internal readonly record struct WorkbookIdentity(nint Window, uint Pid, string Name, string FullName, int Format, string? BindingId=null)
{
    internal string Stamp => Convert.ToHexString(SHA256.HashData(JsonSerializer.SerializeToUtf8Bytes(
        new {window=(long)Window,Pid,Name,FullName,Format,BindingId})));

    internal string Extension
    {
        get
        {
            string extension=Path.GetExtension(Name).ToLowerInvariant();
            string format=Format switch
            {
                51 or 61 => ".xlsx", 52 => ".xlsm", 50 => ".xlsb",
                56 or 43 or 39 or -4143 => ".xls",
                _ => ""
            };
            if (format.Length==0 || extension.Length>0 && extension!=format)
                throw new InvalidOperationException("工作簿格式不支持自动备份，请先在 Excel 中保存为原生格式。");
            return format;
        }
    }
}

internal sealed partial class TurnJournal
{
    readonly string root, folder;
    const string Binding="binding.id", Journal="journal.jsonl", Proof="snapshot.id";
    internal static TurnJournal? Current() =>
        Environment.GetEnvironmentVariable("EXCEL_SIDECAR_TURNS") is string root ? new(root) : null;

    internal TurnJournal(string parent)
    {
        root=LocalDirectory(parent);
        folder=CurrentFolder();
    }

    static InvalidOperationException UnsafePath() => new("未能验证本机快照目录或文件，已停止操作。");

    static string LocalDirectory(string path)
    {
        // Excel SaveCopyAs expects a drive path, not Rust's canonical \\?\ prefix.
        if (OperatingSystem.IsWindows() && path.StartsWith(@"\\?\",StringComparison.Ordinal))
            path=path[4..];
        if (!Path.IsPathFullyQualified(path) || path.Split(Path.DirectorySeparatorChar,Path.AltDirectorySeparatorChar)
            .Any(s=>s is "." or "..")) throw UnsafePath();
        if (OperatingSystem.IsWindows() && (path.Length<3 || !char.IsAsciiLetter(path[0]) ||
            path[1]!=':' || path[2..].Contains(':') ||
            new DriveInfo(path[..3]).DriveType is not (DriveType.Fixed or DriveType.Removable or DriveType.Ram)))
            throw UnsafePath();
        var dir=new DirectoryInfo(path);
        for (var part=dir;part!=null;part=part.Parent)
            if (!part.Exists || part.Attributes.HasFlag(FileAttributes.ReparsePoint)) throw UnsafePath();
        return Path.TrimEndingDirectorySeparator(dir.FullName);
    }

    static bool Regular(string path)
    {
        try
        {
            var attrs=File.GetAttributes(path);
            if ((attrs & (FileAttributes.Directory|FileAttributes.ReparsePoint|FileAttributes.Device))!=0)
                throw UnsafePath();
            return true;
        }
        catch(FileNotFoundException) { return false; }
    }

    static string ReadSmall(string path)
    {
        if (!Regular(path)) throw UnsafePath();
        using var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read|FileShare.Delete);
        if (stream.Length is <1 or >256) throw UnsafePath();
        byte[] bytes=new byte[stream.Length];
        stream.ReadExactly(bytes);
        return Encoding.UTF8.GetString(bytes);
    }

    string CurrentFolder()
    {
        string number=ReadSmall(Path.Combine(root,"current.txt"));
        if (number.EndsWith('\n')) number=number[..^1].TrimEnd('\r');
        if (!ulong.TryParse(number,NumberStyles.None,CultureInfo.InvariantCulture,out var id) ||
            id==0 || id.ToString(CultureInfo.InvariantCulture)!=number) throw UnsafePath();
        return LocalDirectory(Path.Combine(root,number));
    }

    static void CreateMarker(string path,string stamp)
    {
        using var output=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None);
        output.Write(Encoding.ASCII.GetBytes(stamp));
        output.Flush(true);
    }

    internal static void RequireBinding(string directory,WorkbookIdentity identity)
    {
        if (ReadSmall(Path.Combine(LocalDirectory(directory),Binding))!=identity.Stamp)
            throw new InvalidOperationException("本轮记录与当前 Excel 窗口或工作簿不一致，请切回原工作簿。");
    }

    static void Match(WorkbookIdentity source,Func<WorkbookIdentity> identify)
    {
        if (identify()!=source) throw new InvalidOperationException("Excel 窗口或文件已变更，未继续操作。");
    }

    // Shared by the pre-write snapshot and the explicit pre-recovery checkpoint.
    // Excel serialises the live workbook, including edits not saved to its source.
    internal static string Save(string stem,WorkbookIdentity source,Func<WorkbookIdentity> identify,Action<string> save)
    {
        if (!Path.IsPathFullyQualified(stem)) throw UnsafePath();
        string folder=LocalDirectory(Path.GetDirectoryName(stem)??throw UnsafePath());
        string name=Path.GetFileName(stem);
        if (name.Length==0 || name.Any(c=>!char.IsAsciiLetterOrDigit(c) && c is not ('-' or '_')))
            throw UnsafePath();
        string ext=source.Extension;
        string final=Path.Combine(folder,name+ext);
        if (Regular(final)) throw new IOException("安全副本已经存在，请使用新的目标文件名。");
        string temp=Path.Combine(folder,Guid.NewGuid().ToString("N")+ext);
        if (Regular(temp)) throw UnsafePath();
        Match(source,identify);
        try
        {
            save(temp);
            if (!Regular(temp) || new FileInfo(temp).Length==0)
                throw new IOException("Excel 未生成完整的安全副本，已停止操作。");
            Match(source,identify);
            File.Move(temp,final,overwrite:false);
            return final;
        }
        finally
        {
            try { File.Delete(temp); } catch(IOException) { } catch(UnauthorizedAccessException) { }
        }
    }

    static string ProofOf(string path,WorkbookIdentity identity)
    {
        if (!Regular(path)) throw UnsafePath();
        var file=new FileInfo(path);
        if (file.Length<=0) throw UnsafePath();
        return FormattableString.Invariant($"{identity.Stamp}:{file.Length}:{file.LastWriteTimeUtc.Ticks}");
    }

    void EnsureSnapshot(WorkbookIdentity identity,Func<WorkbookIdentity> identify,Action<string> save)
    {
        string stem=Path.Combine(folder,"before"), marker=Path.Combine(folder,Proof);
        if (Regular(marker))
        {
            if (ReadSmall(marker)!=ProofOf(stem+identity.Extension,identity)) throw UnsafePath();
            return;
        }
        // An orphaned or incomplete previous snapshot must not be replaced by
        // a newer copy that might already include some edits from this turn.
        if (Directory.EnumerateFileSystemEntries(folder,"before.*").Any()) throw UnsafePath();
        string published=Save(stem,identity,identify,save);
        CreateMarker(marker,ProofOf(published,identity));
    }

    // Recover sequence after a Bridge restart without reading all prior history.
    static long LastSequence(FileStream journal)
    {
        if (journal.Length==0) return 0;
        int count=(int)Math.Min(4096,journal.Length);
        journal.Seek(-count,SeekOrigin.End);
        byte[] tail=new byte[count];
        journal.ReadExactly(tail);
        if (tail[^1]!='\n') throw UnsafePath();
        int start=tail.AsSpan(0,count-1).LastIndexOf((byte)'\n')+1;
        using var row=JsonDocument.Parse(tail.AsMemory(start,count-start-1));
        long seq=row.RootElement.GetProperty("seq").GetInt64();
        return seq is >0 and <long.MaxValue-2 ? seq : throw UnsafePath();
    }

    internal object Run(Tool tool,JsonElement args,WorkbookIdentity identity,
        Func<WorkbookIdentity> identify,Action<string> save,Func<object> execute)
    {
        var operation=Operation.Describe(tool,args);
        string path=Path.Combine(folder,Journal);
        string marker=Path.Combine(folder,Binding);
        if (CurrentFolder()!=folder) throw UnsafePath();
        Match(identity,identify);
        // A single live writer per turn, even if the CLI starts another Bridge.
        using var journal=new FileStream(path,Regular(path)?FileMode.Open:FileMode.CreateNew,
            FileAccess.ReadWrite,FileShare.Read);
        long seq=LastSequence(journal), callSeq=seq+1;
        if (!Regular(marker) && seq==0) CreateMarker(marker,identity.Stamp);
        RequireBinding(folder,identity);
        long start=Environment.TickCount64;
        void Write(string phase,Exception? error=null,string? stage=null)
        {
            var row=new Dictionary<string,object>{
                ["tsMs"]=DateTimeOffset.UtcNow.ToUnixTimeMilliseconds(), ["seq"]=++seq,
                ["callSeq"]=callSeq, ["tool"]=tool.Name, ["phase"]=phase,
                ["risk"]=operation.Risk, ["mutating"]=operation.Mutating
            };
            if (operation.Sheet!=null) row["sheet"]=operation.Sheet;
            if (operation.Range!=null) row["range"]=operation.Range;
            if (operation.Action!=null) row["action"]=operation.Action;
            if (phase!="started") row["durationMs"]=Environment.TickCount64-start;
            if (error!=null)
            {
                row["hresult"]=error.GetBaseException().HResult;
                row["stage"]=stage!;
            }
            journal.Write(JsonSerializer.SerializeToUtf8Bytes(row));
            journal.WriteByte((byte)'\n');
            journal.Flush(true);
        }
        Write("started");
        object result;
        string stage="snapshot";
        try
        {
            if (operation.Mutating) EnsureSnapshot(identity,identify,save);
            stage="binding";
            if (CurrentFolder()!=folder) throw UnsafePath();
            RequireBinding(folder,identity);
            Match(identity,identify);
            stage="execute";
            result=execute();
        }
        catch(Exception error)
        {
            Write("failed",error,stage);
            throw;
        }
        Write("succeeded");
        return result;
    }
}
