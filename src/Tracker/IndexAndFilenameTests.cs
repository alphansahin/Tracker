using System.Text.Json.Nodes;

namespace Tracker;

internal static class IndexAndFilenameTests
{
    public static void Run(string scratch,Action<bool,string> check)
    {
        long time=1000;var messages=new List<string>();var reporter=new IndexProgressReporter(messages.Add,()=>time);
        reporter.Report("Indexing",0,10,"first.pdf");for(int i=1;i<9;i++)reporter.Report("Indexing",i,10,"file.pdf");
        check(messages.Count==1,"Index progress is throttled between updates rather than posting for every record");
        time+=100;reporter.Report("Indexing",5,10,"example.pdf");reporter.Report("Indexing",10,10,force:true);
        check(messages[1].Contains("5/10 (50%)")&&messages[1].Contains("example.pdf")&&messages.Last().Contains("100%"),"Index progress includes processed counts, percentage, filename and completion");
        string root=Path.Combine(scratch,"old-json-library");Directory.CreateDirectory(Path.Combine(root,"documents"));
        string metadata=Path.Combine(root,"documents","old.tracker.json"),attachment=Path.Combine(root,"documents","old.txt");File.WriteAllText(attachment,"fixture");
        var old=new Record{Title="Old metadata",Attachment="old.txt"};var node=JsonNode.Parse(System.Text.Json.JsonSerializer.Serialize(new Metadata{Records=[old]},JsonIO.Options))!.AsObject();
        var record=node["Records"]![0]!.AsObject();record.Remove("AddedVia");record["CustomProperty"]="Keep me";JsonIO.Write(metadata,node);
        using(var library=new Library(root))
        {
            messages.Clear();library.Refresh(messages.Add);
            var stored=JsonNode.Parse(File.ReadAllText(metadata))!["Records"]![0]!;
            check(stored["AddedVia"]==null&&stored["CustomProperty"]!.GetValue<string>()=="Keep me"&&!File.Exists(metadata+".bak"),"Loading valid JSON does not rewrite missing addition methods or create conversion backups");
            check(library.Search("documents","Old metadata").Single().AddedVia=="Unknown"&&!Directory.EnumerateFiles(root,"*migration*.json").Any(),"Unspecified addition methods remain Unknown and no migration markers are created");
            check(library.Search("documents","Single").Count==0,"The addition-method field does not cause publication keyword searches for single to match every record");
            check(messages.Any(m=>m.StartsWith("Scanning"))&&messages.Any(m=>m.StartsWith("Building search index"))&&messages.Any(m=>m.StartsWith("Checking attachments"))&&messages.Last().StartsWith("Index ready — "),"Library refresh reports scanning, actual index building, attachment checks and reuse summary");
            string before=JsonIO.Hash(metadata);check(!library.Refresh()&&JsonIO.Hash(metadata)==before,"Normal JSON refresh does not rewrite metadata on later refreshes");
            string unknown=Path.Combine(root,"documents","future.tracker.json");var future=new Record{Title="Future unknown",Attachment="old.txt"};JsonIO.Write(unknown,new Metadata{Records=[future]});library.Refresh();
            check(library.Search("documents","Future unknown").Single().AddedVia=="Unknown","Future explicit Unknown values remain Unknown without compatibility upgrades");
            var missingMode=JsonNode.Parse(File.ReadAllText(unknown))!;missingMode["Records"]![0]!.AsObject().Remove("AddedVia");JsonIO.Write(unknown,missingMode);library.Refresh();
            check(library.Search("documents","Future unknown").Single().AddedVia=="Unknown","Future missing addition methods are left as Unknown");
            var single=library.Add(new Record{Title="Single addition"},null,"fixture");var bulk=library.Add(new Record{Title="Bulk addition"},null,"fixture",addedVia:"Bulk");
            check(Library.ReadMetadata(single.MetadataPath).Records.Single().AddedVia=="Single"&&Library.ReadMetadata(bulk.MetadataPath).Records.Single().AddedVia=="Bulk","Single and bulk additions persist their method in JSON");
            var edited=library.Search("documents","Bulk addition").Single();edited.Title="Edited bulk";library.Save(edited,JsonIO.Hash(edited.MetadataPath));check(library.Search("documents","Edited bulk").Single().AddedVia=="Bulk","Updating metadata preserves the recorded addition method");
        }
        string deep=Path.Combine(scratch,"long-path-library");while(deep.Length<178){int remaining=178-deep.Length;deep=remaining==1?deep+"f":Path.Combine(deep,new string('f',Math.Min(30,remaining-1)));}
        Directory.CreateDirectory(deep);
        using(var library=new Library(deep))
        {
            string title=new string('T',300)+"😀";var first=library.Add(new Record{Title=title,Author=new string('A',120)},null,"first");var second=library.Add(new Record{Title=title,Author=new string('A',120)},null,"second");
            check(first.MetadataPath.Length<=240&&second.MetadataPath.Length<=240&&first.Attachment!=second.Attachment&&File.ReadAllText(first.AttachmentPath)=="first","Deep library paths automatically shorten filenames and reserve space for duplicate suffixes and JSON");
            check(Library.ReadMetadata(first.MetadataPath).Records.Single().Title==title,"Filename shortening preserves the full document title in JSON");
            first.Details="Updated metadata";library.Save(first,JsonIO.Hash(first.MetadataPath));check(File.Exists(first.MetadataPath+".bak"),"Short temporary names allow long-path metadata updates and backups");
            var reserved=library.Add(new Record{Title="CON"},null,"reserved");check(reserved.Attachment.StartsWith("_CON")&&File.Exists(reserved.AttachmentPath),"Reserved Windows device names are repaired automatically");
        }
        bool explained=false;try{DocumentFilename.Create(Path.Combine(scratch,new string('p',200)),"Title",".pdf",0);}catch(PathTooLongException ex){explained=ex.Message.Contains("shorter library");}
        check(explained,"An excessively deep destination gives an actionable path-length explanation");
        string partialRoot=Path.Combine(scratch,"partially-invalid-json");Directory.CreateDirectory(Path.Combine(partialRoot,"documents"));string good=Path.Combine(partialRoot,"documents","good.tracker.json");
        var goodJson=JsonNode.Parse(System.Text.Json.JsonSerializer.Serialize(new Metadata{Records=[new Record{Title="Valid JSON record",Attachment="good.txt"}]},JsonIO.Options))!;goodJson["Records"]![0]!.AsObject().Remove("AddedVia");JsonIO.Write(good,goodJson);File.WriteAllText(Path.Combine(partialRoot,"documents","bad.tracker.json"),"{ invalid JSON");
        using(var library=new Library(partialRoot)){library.Refresh();long version=library.SearchRevision;check(!library.Refresh()&&library.SearchRevision==version,"A malformed metadata file does not force unchanged good records to be reindexed on every refresh");}
    }
}

