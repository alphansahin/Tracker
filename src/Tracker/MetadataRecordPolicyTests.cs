using System.Text.Json.Nodes;

namespace Tracker;

internal static class MetadataRecordPolicyTests
{
    public static void Run(string scratch,Action<bool,string> check)
    {
        string root=LibraryLocation.CreateNew(scratch,"Latest record policy"),folder=Path.Combine(root,"documents");File.WriteAllText(Path.Combine(folder,"latest.txt"),"latest attachment");
        string path=Path.Combine(folder,"versions.tracker.json");var older=new Record{Title="Older version",Attachment="older.txt"};var latest=new Record{Title="Latest version",Attachment="latest.txt",Review="4",Score="90"};
        var json=JsonNode.Parse(System.Text.Json.JsonSerializer.Serialize(new Metadata{Records=[older,latest]},JsonIO.Options))!;json["ExtraRootProperty"]="preserve";json["Records"]![1]!["ExtraRecordProperty"]="preserve";JsonIO.Write(path,json);
        using(var library=new Library(root))
        {
            library.Refresh();var saved=JsonNode.Parse(File.ReadAllText(path))!;
            check(saved["Records"]!.AsArray().Count==1&&saved["Records"]![0]!["Id"]!.GetValue<string>()==latest.Id&&saved["ExtraRootProperty"]!.GetValue<string>()=="preserve"&&saved["Records"]![0]!["ExtraRecordProperty"]!.GetValue<string>()=="preserve","Existing document JSON keeps only its last record with the latest identity and extra properties preserved");
            check(library.Search("documents","Older version").Count==0&&library.Search("documents","Latest version").Single().Score=="90"&&File.ReadAllText(Path.Combine(folder,"latest.txt"))=="latest attachment","Older JSON versions disappear from the list without changing attachments");
            string hash=JsonIO.Hash(path);check(!library.Refresh()&&JsonIO.Hash(path)==hash,"Single-record JSON is not rewritten on unchanged refreshes");
            var next=latest.Copy();next.Id=Guid.NewGuid().ToString("N");next.Title="Later version";JsonIO.Write(path,new Metadata{Records=[latest,next]});library.Refresh();
            check(Library.ReadMetadata(path).Records.Single().Id==next.Id&&library.Search("documents").Single().Title=="Later version","Later multi-record writes are compacted to their last record too");
            string valid=File.ReadAllText(path);next.Attachment="../outside.txt";JsonIO.Write(path,new Metadata{Records=[latest,next]});string malformed=File.ReadAllText(path);library.Refresh();
            check(File.ReadAllText(path)==malformed&&library.Issues.Count>0,"Invalid last records are reported and left untouched instead of silently choosing an older version");File.WriteAllText(path,valid);library.Refresh();
        }
    }
}
