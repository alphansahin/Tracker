using System.Text.Json.Nodes;
namespace Tracker;

internal static class JsonOnlyTests
{
    internal static void Run(string scratch,Action<bool,string> check)
    {
        string root=LibraryLocation.CreateNew(scratch,"JSON library checks"),folder=Path.Combine(root,"documents"),unrelated=Path.Combine(folder,"unrelated.raw");
        File.WriteAllText(unrelated,"Unrelated file must stay untouched");string original=JsonIO.Hash(unrelated);
        using var library=new Library(root);
        using(var held=new FileStream(unrelated,FileMode.Open,FileAccess.Read,FileShare.None))
        {
            library.Refresh();check(library.Search("documents").Count==0&&!Directory.EnumerateFiles(folder,"*.tracker.json").Any()&&library.Issues.Count==0,"Indexing reads JSON records only and does not inspect unrelated files or issue format-conversion warnings");
        }
        check(JsonIO.Hash(unrelated)==original&&!Directory.EnumerateFiles(root,"*migration*.json").Any(),"Refreshing a JSON library leaves unrelated files alone and creates no migration markers");
        string attachment=Path.Combine(folder,"paper.pdf"),metadata=Path.Combine(folder,"existing.tracker.json");File.WriteAllText(attachment,"Publication contents");
        var record=new Record{Id="stable-record",Title="Existing publication",Author="Researcher",Year="2025",AddedVia="Single",Attachment="paper.pdf"};
        var json=JsonNode.Parse(System.Text.Json.JsonSerializer.Serialize(new Metadata{Records=[record]},JsonIO.Options))!.AsObject();json["ExternalNote"]="unrelated.raw";json["CustomRoot"]="Keep me";JsonIO.Write(metadata,json);
        library.Refresh();check(library.Search("documents","Existing publication").Single().Id==record.Id&&JsonIO.Hash(unrelated)==original,"Existing JSON retains its record identity and leaves other files unchanged");
        long revision=library.SearchRevision;string metadataHash=JsonIO.Hash(metadata);
        using(var index=new Sqlite(library.CachePath)){var info=new FileInfo(metadata);index.Execute("UPDATE files SET stamp=? WHERE path=?",info.Length+":"+info.LastWriteTimeUtc.Ticks+"|previous-stamp",Path.GetRelativePath(root,metadata).Replace(Path.DirectorySeparatorChar,'/'));}
        check(!library.Refresh()&&library.SearchRevision==revision&&library.LastRefresh.Updated==0&&JsonIO.Hash(metadata)==metadataHash,"Index timestamp normalization reuses records and does not rewrite valid JSON");
        var updated=library.Search("documents","Existing publication").Single();updated.Title="Edited in Tracker 3";library.Save(updated,JsonIO.Hash(metadata));
        var saved=JsonNode.Parse(File.ReadAllText(metadata))!;check(saved["CustomRoot"]!.GetValue<string>()=="Keep me"&&saved["ExternalNote"]!.GetValue<string>()=="unrelated.raw"&&JsonIO.Hash(unrelated)==original,"Editing preserves unknown root properties as inert JSON data");
        string valid=File.ReadAllText(metadata);File.WriteAllText(metadata,"{ invalid JSON");library.Refresh();check(File.ReadAllText(metadata)=="{ invalid JSON"&&library.Search("documents","Edited in Tracker 3").Count==1&&library.IssueFor(updated)?.Kind==RecordIssueKind.MetadataUnreadable,"Broken JSON retains its cached record and reports an error without replacing the file");File.WriteAllText(metadata,valid);library.Refresh();
        library.DeleteRecords([library.Search("documents","Edited in Tracker 3").Single()]);check(!File.Exists(metadata)&&!File.Exists(attachment)&&File.Exists(unrelated)&&JsonIO.Hash(unrelated)==original,"Deletion removes the JSON record and owned attachment while leaving unrelated files alone");
    }
}