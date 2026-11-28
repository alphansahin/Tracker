using System.Diagnostics;

namespace Tracker;

internal static class SearchPerformanceTests
{
    public static string Run(string scratch,Action<bool,string> check,List<string> log)
    {
        string root=LibraryLocation.CreateNew(scratch,"Search cache fixtures"),folder=Path.Combine(root,"documents");
        File.WriteAllText(Path.Combine(folder,"document.txt"),"fixture");
        string text=string.Concat(Enumerable.Repeat("Wireless radio neural network communications. OFDM signals and distributed learning. Publication abstract and experimental results. ",96));
        for(int i=0;i<3000;i++){File.WriteAllText(Path.Combine(folder,$"{i:D5}.txt"),"fixture");File.WriteAllText(Path.Combine(folder,$"{i:D5}.tracker.json"),System.Text.Json.JsonSerializer.Serialize(new Metadata{Records=[new Record{Title=$"Large publication {i:D5}",Author="Researcher",Details=text,Attachment=$"{i:D5}.txt"}]},JsonIO.Options));}
        using(var library=new Library(root))
        {
            var watch=Stopwatch.StartNew();library.Refresh();log.Add($"BENCHMARK: indexing 3,000 records with {text.Length:N0}-character PDF-style details: {watch.Elapsed.TotalSeconds:F2}s");
            using(var inspect=new Sqlite(library.CachePath))check(inspect.Query("EXPLAIN QUERY PLAN SELECT key FROM records INDEXED BY records_category_key WHERE category=?","documents").Any(row=>row.Last().Contains("COVERING INDEX")),"Candidate queries use a covering index without reading large PDF payloads for category checks");
            var progress=new List<SearchProgress>();watch.Restart();int before=library.SearchPayloadReads;var all=library.Search("documents",rules:["wireless","radio","wireless, radio"],progress:progress.Add);watch.Stop();
            var checkedRecords=progress.Where(update=>update.Stage=="Checking candidates").ToArray();
            check(checkedRecords.Length>2&&checkedRecords[0].Completed==0&&checkedRecords[^1].Completed==3000&&checkedRecords.All(update=>update.Total==3000)&&checkedRecords.Select(update=>update.Completed).SequenceEqual(checkedRecords.Select(update=>update.Completed).Order()),"Large indexed searches report real processed/total counts from zero through all candidates");
            check(checkedRecords.Any(update=>update.Percent>0&&update.Percent<100)&&checkedRecords[^1].Percent==100,"Search progress reports intermediate percentages and reaches 100 percent");
            check(all.Count==3000&&library.SearchPayloadReads-before==3000,"Overlapping OR keyword rules deserialize each candidate only once");
            log.Add($"BENCHMARK: first broad OR search over PDF-style details: {watch.Elapsed.TotalMilliseconds:F2}ms");
            int executions=library.SearchExecutions;before=library.SearchPayloadReads;watch.Restart();var repeated=library.Search("documents",rules:["wireless","radio","wireless, radio"]);watch.Stop();
            check(repeated.Count==all.Count&&library.SearchExecutions==executions&&library.SearchPayloadReads-before<3000,"Repeated queries reuse result identities and cached document bodies");
            check(library.SearchRecordCacheBytes<=64L*1024*1024,"Search document-body caching stays within its 64 MiB estimate budget");
            log.Add($"BENCHMARK: repeated broad OR search: {watch.Elapsed.TotalMilliseconds:F2}ms; payloads reloaded: {library.SearchPayloadReads-before:N0}");
            all[0].Title="Unsaved change to a visible row";before=library.SearchPayloadReads;
            check(library.Search("documents","publication 00000").Single().Title=="Large publication 00000"&&library.SearchPayloadReads==before,"Visible result snapshots retain reusable immutable sources without letting unsaved edits corrupt them");
            watch.Restart();var filtered=library.Search("documents",rules:["wireless; radio"],extraRules:["publication 02731"]);watch.Stop();
            check(filtered.Count==1&&filtered[0].Title=="Large publication 02731","Active Folder and Filter candidates are intersected before payload loading");
            log.Add($"BENCHMARK: indexed folder-plus-filter query: {watch.Elapsed.TotalMilliseconds:F2}ms");
            var isolated=library.Search("documents","publication 02731").Single();isolated.Title="Unsaved edit";
            check(library.Search("documents","publication 02731").Single().Title=="Large publication 02731","Search cache returns isolated record snapshots so unsaved edits cannot modify cached records");
            var copy=isolated.Copy();check(copy.MetadataPath==""&&copy.Title=="Unsaved edit"&&copy.Details==text,"Fast record copies preserve metadata values and existing copy-path semantics");
            var counts=library.Counts();counts["documents"]=0;check(library.Counts()["documents"]==3000,"Cached category counts cannot be changed through returned dictionaries");
            long unchangedVersion=library.SearchRevision;int unchangedPayloads=library.SearchPayloadReads;
            using(var bookkeeping=new Sqlite(library.CachePath))bookkeeping.Execute("INSERT INTO issues(path,message) VALUES(?,?)","bookkeeping","Temporary non-record issue");
            check(library.SearchRevision==unchangedVersion&&library.SearchPayloadReads==unchangedPayloads,"Issue bookkeeping commits preserve the record-cache revision");
            using(var routine=new Library(root))routine.Refresh();
            check(library.SearchRevision==unchangedVersion,"Routine background reconciliation preserves cached document results when records are unchanged");
            var r=library.Search("documents","publication 02731").Single();r.Title="Changed indexed title";library.Save(r,JsonIO.Hash(r.MetadataPath));
            check(library.Search("documents","Changed indexed title").Single().Id==r.Id&&library.Search("documents","publication 02731").Count==0,"Saving a record invalidates cached results and record bodies");
            using(var external=new Library(root))external.Add(new Record{Title="External connection addition"},null,"fixture");
            check(library.Counts()["documents"]==3001&&library.Search("documents","External connection addition").Count==1,"External SQLite commits invalidate search and count caches through data_version");
            check(library.Search("documents",rules:[],extraRules:["wireless"]).Count==0&&library.Search("documents",rules:["wireless"],extraRules:[]).Count==0,"Empty folder/filter rule groups retain their match-nothing semantics");
            check(library.Search("documents",rules:["wireless, neural"],extraRules:["publication 00001; publication 00002"]).Count==2,"AND/OR grouping remains independent between folder and filter expressions");
            library.Add(new Record{Title="Unicode ΔΟΚΙΜΗ 東京😀"},null,"Unicode fixture");
            check(library.Search("documents","δοκιμη").Count==1&&library.Search("documents","東京😀").Count==1,"Cached search preserves case-insensitive Unicode and supplementary characters");
        }
        return root;
    }
}

