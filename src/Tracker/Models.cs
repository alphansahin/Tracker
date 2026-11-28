using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Tracker;

public sealed class Record
{
    Record? searchSource;
    public string Id { get; set; } = Guid.NewGuid().ToString("N");
    public string Source { get; set; } = "";
    public string Date { get; set; } = DateTime.Today.ToString("yyyyMMdd");
    public string Title { get; set; } = "";
    public string Author { get; set; } = "";
    public string Venue { get; set; } = "";
    public string Year { get; set; } = "";
    public string Details { get; set; } = "";
    public string Extension { get; set; } = "";
    public string Score { get; set; } = "";
    public string Review { get; set; } = "1";
    public string Category { get; set; } = "documents";
    public string Attachment { get; set; } = "";
    public string OriginalFilename { get; set; } = "";
    public string PendingAttachmentSource {get;set;}="";
    public string AddedVia { get; set; } = "Unknown";
    public bool Deleted { get; set; }
    public bool PermanentlyDeleted { get; set; }
    [JsonIgnore] public string MetadataPath { get; set; } = "";
    [JsonIgnore] public string Status => Review switch { "1" => "Unreviewed", "2" => "Abstract", "3" => "Skim", "4" => "Read", _ => Review };
    [JsonIgnore] public string[] Fields => [Source, Date, Title, Author, Venue, Year, Details, Extension, Score, Review];
    [JsonIgnore] public string AttachmentPath => SafeFiles.Resolve(Path.GetDirectoryName(MetadataPath)!, Attachment);
    public Record Copy(){var copy=(Record)MemberwiseClone();copy.MetadataPath="";copy.searchSource=null;return copy;}
    internal Record Snapshot(){var copy=(Record)MemberwiseClone();copy.searchSource=searchSource??this;return copy;}
}

public sealed class Metadata
{
    public int Version { get; set; } = 1;
    public List<Record> Records { get; set; } = [];
    [JsonExtensionData] public Dictionary<string,JsonElement>? Extra {get;set;}
}

public static class JsonIO
{
    public static readonly JsonSerializerOptions Options = new() { WriteIndented = true, PropertyNameCaseInsensitive = true,MaxDepth=int.MaxValue };
    public static T Read<T>(string path) => JsonSerializer.Deserialize<T>(File.ReadAllText(path), Options) ?? throw new InvalidDataException("Empty JSON: " + path);
    public static string Hash(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
    public static void Write<T>(string path, T value, bool createOnly = false)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
        string temp = TrackerTemp.StagingFile(path);
        try
        {
            using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            { JsonSerializer.Serialize(stream, value, Options); stream.Flush(true); }
            TrackerTemp.RetryAccess(()=>
            {
                if (createOnly) File.Move(temp, path, false);
                else if (File.Exists(path)) File.Replace(temp, path, path + ".bak", true);
                else File.Move(temp, path);
            });
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }
}

public static class SafeFiles
{
    public static string Resolve(string directory, string relative)
    {
        if (string.IsNullOrWhiteSpace(relative) || Path.IsPathRooted(relative)) throw new InvalidDataException("Attachment path must be relative.");
        string root = Path.GetFullPath(directory).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
        string result = Path.GetFullPath(Path.Combine(root, relative));
        if (!result.StartsWith(root, StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Attachment escapes its metadata folder.");
        return result;
    }
    public static string Name(string text) => string.Concat(text.Select(c => Path.GetInvalidFileNameChars().Contains(c) ? '_' : c)).Trim().TrimEnd('.');
}

