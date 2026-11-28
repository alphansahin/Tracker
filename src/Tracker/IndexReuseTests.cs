using System.Text.Json;

namespace Tracker;

internal static class IndexReuseTests
{
    public static void Run(string scratch,Action<bool,string> check)
    {
        const int count=40;
        string source=Path.Combine(scratch,"computer-a","Dropbox","Library"),destination=Path.Combine(scratch,"computer-b","Other Dropbox location","Research");
        string[] metadata;string[][] records;string revision;int grams;
        using(var library=new Library(source))
        {
            check(!library.HasCachedIndex,"A new empty library correctly requests its first index build");
            for(int i=0;i<count;i++)library.Add(new Record{Title=$"Portable publication {i:D3}",Details="wireless reusable index fixture"},null,"attachment",refresh:false);
            library.Refresh();metadata=Directory.GetFiles(source,"*.tracker.json",SearchOption.AllDirectories).Select(path=>Path.GetRelativePath(source,path)).ToArray();
            using var db=new Sqlite(library.CachePath);records=db.Query("SELECT key,path,payload FROM records ORDER BY key").ToArray();revision=db.Query("SELECT value FROM index_revision")[0][0];grams=int.Parse(db.Query("SELECT count(*) FROM grams")[0][0]);
        }
        foreach(string directory in Directory.GetDirectories(source,"*",SearchOption.AllDirectories))Directory.CreateDirectory(Path.Combine(destination,Path.GetRelativePath(source,directory)));
        Directory.CreateDirectory(destination);
        foreach(string path in Directory.GetFiles(source,"*",SearchOption.AllDirectories)){string target=Path.Combine(destination,Path.GetRelativePath(source,path));File.Copy(path,target);}
        foreach(string relative in metadata)File.SetLastWriteTimeUtc(Path.Combine(destination,relative),DateTime.UtcNow.AddDays(-2));
        var hashes=metadata.ToDictionary(relative=>relative,relative=>JsonIO.Hash(Path.Combine(destination,relative)));
        using(var library=new Library(destination))
        {
            check(library.HasCachedIndex&&library.Search("documents","Portable publication").Count==count,"A copied library at a different root can search its synced index before verification");
            var progress=new List<string>();check(!library.Refresh(progress.Add)&&library.LastRefresh.Reused==count&&library.LastRefresh.Updated==0,"Changed timestamps on another computer reuse every unchanged record instead of rebuilding the index");
            using(var db=new Sqlite(library.CachePath))
            {
                check(db.Query("SELECT value FROM index_revision")[0][0]==revision&&db.Query("SELECT key,path,payload FROM records ORDER BY key").Select(row=>string.Join('|',row)).SequenceEqual(records.Select(row=>string.Join('|',row)))&&int.Parse(db.Query("SELECT count(*) FROM grams")[0][0])==grams,"Timestamp-only reconciliation preserves record keys, payloads, revision and trigram entries");
                check(db.Query("SELECT path FROM files UNION SELECT path FROM records").All(row=>!Path.IsPathRooted(row[0])&&!row[0].Contains(source,StringComparison.OrdinalIgnoreCase)),"Reused index paths stay library-relative across different computer folders");
            }
            check(metadata.All(relative=>JsonIO.Hash(Path.Combine(destination,relative))==hashes[relative]),"Reusing a synced index does not rewrite document metadata or attachments");
            check(progress.Any(message=>message.StartsWith("Checking metadata"))&&!progress.Any(message=>message.StartsWith("Building search index"))&&progress.Last().Contains("0 updated"),"Startup progress distinguishes verification/reuse from an actual index build");
            string formatting=Path.Combine(destination,metadata[0]);File.WriteAllText(formatting,JsonSerializer.Serialize(Library.ReadMetadata(formatting)));
            check(!library.Refresh()&&library.LastRefresh.Updated==0,"JSON whitespace changes also preserve unchanged indexed search content");
            var changed=Library.ReadMetadata(formatting);changed.Records[0].Title="Actually changed on computer B";JsonIO.Write(formatting,changed);
            check(library.Refresh()&&library.LastRefresh.Updated==1&&library.Search("documents","Actually changed on computer B").Count==1,"A real metadata change updates just that document after the library moves");
            File.Delete(Path.Combine(destination,metadata[1]));
            check(library.Refresh()&&library.LastRefresh.Removed==1&&library.Search("documents").Count==count-1,"Verification still removes truly deleted metadata from an available category folder");
            string category=Path.Combine(destination,"documents"),held=Path.Combine(destination,"documents-offline");Directory.Move(category,held);
            check(!library.Refresh()&&library.LastRefresh.Removed==0&&library.Search("documents").Count==count-1&&library.Issues.Any(issue=>issue.Contains("saved index was retained")),"An unavailable category during cloud sync does not erase its saved index");
            Directory.Move(held,category);check(!library.Refresh()&&library.LastRefresh.Updated==0&&library.RecordIssues.Count==0,"Restoring an unavailable category reuses its index and clears temporary availability issues");
        }
        check(!Library.SkipTraversalLink(FileAttributes.ReparsePoint,null)&&!Library.SkipTraversalLink(FileAttributes.Directory|FileAttributes.ReparsePoint,null)&&Library.SkipTraversalLink(FileAttributes.Directory|FileAttributes.ReparsePoint,"outside"),"Cloud-style reparse placeholders remain visible while actual directory links are excluded from traversal");
    }
}
