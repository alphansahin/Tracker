using System.Diagnostics;
using System.Text;
namespace Tracker;
internal static class SelfTests
{
    public static int Run(string[] args)
    {
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
        using var additionConfirmations=AdditionConfirmation.TestPrompt((_,_)=>true);
        string report=Path.GetFullPath(args.SkipWhile(x=>x!="--report").Skip(1).FirstOrDefault() ?? "test-results.txt");
        string scratch=Path.Combine(Path.GetTempPath(),"TrackerV3-tests-"+Guid.NewGuid().ToString("N")); Directory.CreateDirectory(scratch);
        var log=new List<string>(); int checks=0;
        void Check(bool condition,string message){if(!condition)throw new Exception("FAIL: "+message);checks++;log.Add("PASS: "+message);}
        void Reject(Action action,string message){bool rejected=false;try{action();}catch(InvalidDataException){rejected=true;}Check(rejected,message);}
        try
        {
            TrackerTempTests.Run(scratch,Check);JsonOnlyTests.Run(scratch,Check);
            BuildIntegrityTests.Run(scratch,Check);
            if(args.Contains("--maintenance-only"))
            {
                ApplicationConfiguration.Initialize();MaintenanceTests.Run(scratch,report,Check,log);ModernizationTests.Run(scratch,Check);
                log.Add($"SUCCESS: {checks} maintenance checks passed.");File.WriteAllLines(report,log);return 0;
            }
            if(args.Contains("--native-large-copy-only"))
            {
                ApplicationConfiguration.Initialize();using(var main=new MainForm(null))main.VerifyNativePdfCopy(scratch,Check,large:true);
                log.Add($"SUCCESS: {checks} large-file native checks passed.");File.WriteAllLines(report,log);return 0;
            }
            if(args.Contains("--native-pdf-copy-only")||args.Contains("--native-pdf-explorer-only")||args.Contains("--native-cabinet-explorer-only"))
            {
                ApplicationConfiguration.Initialize();using(var main=new MainForm(null))main.VerifyNativePdfCopy(scratch,Check,args.Contains("--native-pdf-explorer-only")||args.Contains("--native-cabinet-explorer-only"),args.Contains("--native-cabinet-explorer-only"));
                log.Add($"SUCCESS: {checks} native PDF-copy checks passed.");File.WriteAllLines(report,log);return 0;
            }
            if(args.Contains("--header-check-only"))
            {
                ApplicationConfiguration.Initialize();using(var main=new MainForm(null))main.VerifyResultCheckHeader(scratch,report,Check);
                log.Add($"SUCCESS: {checks} header-checkbox checks passed.");File.WriteAllLines(report,log);return 0;
            }
            if(args.Contains("--version-only"))
            {
                ApplicationConfiguration.Initialize();VersionTests.Run(scratch,report,Check);ColumnOrderTests.Run(scratch,Check);
                log.Add($"SUCCESS: {checks} version checks passed.");File.WriteAllLines(report,log);return 0;
            }
            if(args.Contains("--pdf-copy-only"))
            {
                ApplicationConfiguration.Initialize();PdfCopyTests.Run(scratch,Check);
                log.Add($"SUCCESS: {checks} PDF-copy checks passed.");File.WriteAllLines(report,log);return 0;
            }
            if(args.Contains("--interface-only"))
            {
                ApplicationConfiguration.Initialize();AdditionUndoTests.Run(scratch,report,Check);SettingsTests.Run(scratch,report,Check);IndexReuseTests.Run(scratch,Check);SourceBrowserTests.Run(scratch,Check);MetadataRecordPolicyTests.Run(scratch,Check);
                DroppedDocumentsTests.Run(scratch,report,Check);
                CabinetImportTests.Run(scratch,report,Check);
                ModernizationTests.Run(scratch,Check);using(var header=new MainForm(null))header.VerifyResultCheckHeader(scratch,report,Check);PdfCopyTests.Run(scratch,Check);VersionTests.Run(scratch,report,Check);ColumnOrderTests.Run(scratch,Check);
                string root=LibraryLocation.CreateNew(scratch,"Interface fixtures");using(var fixtures=new Library(root))fixtures.Add(new Record{Title="Interface fixture",Details="MIMO radio"},null,"fixture");
                JsonIO.Write(FolderMap.FilePath(root),new FolderMap{Roots=[new FolderNode{Title="Projects",Expanded=true,Keywords=["MIMO"]}]});
                using(var main=new MainForm(null)){main.RenderTestPreview(root,Path.Combine(root,Library.IndexFilename),Path.Combine(Path.GetDirectoryName(report)!,"interface-preview.png"),Check);main.VerifyPortableClose(Check);}
                log.Add($"SUCCESS: {checks} interface checks passed.");File.WriteAllLines(report,log);return 0;
            }
            if(args.Contains("--search-performance-only"))
            {
                ApplicationConfiguration.Initialize();string performanceRoot=SearchPerformanceTests.Run(scratch,Check,log);
                using(var performance=new MainForm(null))performance.VerifyLargeLibraryViews(performanceRoot,Check,log);
                log.Add($"SUCCESS: {checks} search-performance checks passed.");File.WriteAllLines(report,log);return 0;
            }
            IndexReuseTests.Run(scratch,Check);IndexAndFilenameTests.Run(scratch,Check);RecordIssueTests.Run(scratch,Check);MetadataRecordPolicyTests.Run(scratch,Check);
            var schedule=new RefreshSchedule(0);Check(!schedule.Due(30000)&&!schedule.Due(120000),"Idle timer ticks do not request a library scan");
            schedule.Notify(1000);Check(!schedule.Due(2000)&&schedule.Due(2500),"File-change notifications are debounced before scanning");
            int revision=schedule.Begin();schedule.Notify(2600);schedule.Complete(revision,2700);Check(schedule.Due(4200),"Changes arriving during a scan are retained for the next pass");
            schedule.Complete(schedule.Begin(),4300);Check(!schedule.Due(60000)&&schedule.Due(4300+RefreshSchedule.ReconcileMilliseconds),"Unchanged libraries use only the five-minute fallback check");
            string emptySelection=Path.Combine(scratch,"empty-folder");Directory.CreateDirectory(emptySelection);
            Reject(()=>LibraryLocation.RequireExisting(emptySelection),"Open existing library rejects an empty folder");
            Check(Directory.GetFileSystemEntries(emptySelection).Length==0,"Rejecting an empty existing-library selection creates no files");
            Reject(()=>LibraryLocation.CreateNew(scratch,"../outside"),"New library rejects folder names containing a path");
            string createdLibrary=LibraryLocation.CreateNew(scratch,"Research Library");
            Check(LibraryLocation.IsLibrary(createdLibrary)&&Library.Categories.All(category=>Directory.Exists(Path.Combine(createdLibrary,category)))&&File.Exists(FolderMap.FilePath(createdLibrary))&&File.Exists(Path.Combine(createdLibrary,Library.IndexFilename)),"New library creates its named folder, categories, map and index");
            File.WriteAllText(Path.Combine(createdLibrary,"keep.txt"),"existing library data");bool existingNameRejected=false;try{LibraryLocation.CreateNew(scratch,"Research Library");}catch(IOException){existingNameRejected=true;}
            Check(existingNameRejected&&File.ReadAllText(Path.Combine(createdLibrary,"keep.txt"))=="existing library data","New library refuses an existing destination without overwriting data");
            string portableBundle=Path.Combine(scratch,"portable-original"),portableApp=Path.Combine(portableBundle,"app");Directory.CreateDirectory(portableApp);
            string portableRoot=LibraryLocation.CreateDefault(portableApp);string portableId;
            Check(LibraryLocation.Find(portableApp)==portableRoot&&Library.Categories.All(category=>Directory.Exists(Path.Combine(portableRoot,category))),"Default portable workflow discovers library beside the executable and creates category folders");
            using(var portable=new Library(portableRoot))
            {
                Check(portable.CachePath==Path.Combine(portableRoot,Library.IndexFilename),"Default search index lives directly in the selected library folder");
                portableId=portable.Add(new Record{Title="Portable library record",Details="portable index metadata"},null,"portable attachment").Id;
            }
            Check(!File.Exists(Path.Combine(portableRoot,Library.IndexFilename)+"-wal"),"Closing the last connection checkpoints the index for copying");
            using(var inspect=new Sqlite(Path.Combine(portableRoot,Library.IndexFilename)))
            {
                Check(inspect.Query("SELECT path FROM files UNION SELECT path FROM records").All(row=>!Path.IsPathRooted(row[0])&&!row[0].Contains(portableBundle,StringComparison.OrdinalIgnoreCase)),"Index file and record paths are relative to the library");
                Check(inspect.Query("PRAGMA quick_check")[0][0]=="ok","Portable SQLite index passes an integrity check");
            }
            LibraryLocation.Remember(portableApp,portableRoot);Check(!File.ReadAllText(LibraryLocation.SettingsPath(portableApp)).Contains(portableBundle,StringComparison.OrdinalIgnoreCase),"Application remembers a relative library location within a portable bundle");
            string movedBundle=Path.Combine(scratch,"portable-moved");Directory.Move(portableBundle,movedBundle);string movedApp=Path.Combine(movedBundle,"app"),movedRoot=Path.Combine(movedApp,"library");
            Check(LibraryLocation.Find(movedApp)==movedRoot,"Moving the whole application bundle preserves library discovery");
            using(var moved=new Library(movedRoot))
            {
                var r=moved.Search("documents","Portable library record").Single();
                Check(r.Id==portableId&&r.MetadataPath.StartsWith(movedRoot,StringComparison.OrdinalIgnoreCase)&&File.ReadAllText(r.AttachmentPath)=="portable attachment","Moved library index searches and opens attachments before rebuilding");
                Check(!moved.Refresh(),"Moved index is reused without reindexing unchanged metadata");
            }
            string customRoot=Path.Combine(scratch,"separate-library");Directory.CreateDirectory(customRoot);LibraryLocation.Remember(movedApp,customRoot);
            Check(LibraryLocation.Find(movedApp)==customRoot,"A custom library folder overrides the adjacent default");
            using(var custom=new Library(customRoot)){Check(custom.CachePath==Path.Combine(customRoot,Library.IndexFilename),"Custom libraries keep their own index independent of application location");}
            Directory.Move(customRoot,customRoot+"-renamed");Check(LibraryLocation.Find(movedApp)==null,"Unavailable custom library prompts for selection instead of silently opening a different library");
            Check(Library.IsIndexFile("tracker-index.sqlite")&&Library.IsIndexFile("tracker-index.sqlite-wal")&&!Library.IsIndexFile("document.tracker.json"),"Index and journal changes can be excluded from metadata notifications");
            Reject(()=>SafeFiles.Resolve(scratch,"..\\outside.pdf"),"Relative path traversal is rejected");
            Check(Library.Grams("A😀BC").SetEquals(["A😀B","😀BC"]),"Search trigrams preserve supplementary Unicode characters");
            Check(KeywordRules.Describe(["radio, network","MIMO"])=="(\"radio\" AND \"network\") OR \"MIMO\"","Keyword descriptions preserve AND/OR grouping");
            Check(KeywordRules.Describe(["radio, network; MIMO","OFDM, wireless"])=="(\"radio\" AND \"network\") OR \"MIMO\" OR (\"OFDM\" AND \"wireless\")","Semicolons within a keyword entry and separate entries both mean OR");
            Check(KeywordRules.Matches(new Record{Title="radio",Author="network"},["radio, network","MIMO"])&&!KeywordRules.Matches(new Record{Title="radio"},["radio, network","MIMO"]),"Multiple search terms can match different metadata fields and require all AND terms");
            Check(KeywordRules.Matches(new Record{Title="radio",Author="network"},KeywordRules.SearchRows("radio, network")),"Search box accepts comma-separated AND terms without typed operators");
            Check(KeywordRules.Matches(new Record{Title="MIMO"},KeywordRules.SearchRows("radio, network; MIMO"))&&!KeywordRules.Matches(new Record{Title="radio"},KeywordRules.SearchRows("radio, network; MIMO")),"Filter has independent comma-AND and semicolon-OR conditions");
            Check(ShortcutHints.Text(Keys.Control|Keys.Shift|Keys.E)=="Ctrl+Shift+E","Shortcut labels use readable modifier names");
            string mapText="<L0>\nProjects\n1\nradio, network,\n</L0>\n<L1>\nChild\n2\nMIMO,\nOFDM, AI,\n</L1>\n<L0>\nOther\n0\n</L0>\nend\n";
            var map=FolderMap.Parse(mapText,"1\n1\n0\n1\n1\n0\n0\n1\n");
            Check(map.Roots.Count==2&&map.Roots[0].Children.Count==1&&map.Roots[0].Children[0].Keywords[1]=="OFDM, AI","Map hierarchy, ordering and comma rows preserved");
            Check(map.Roots[0].Expanded&&map.Roots[0].KeywordsExpanded&&map.Roots[0].Children[0].Expanded&&map.Roots[1].Expanded,"Expansion imports account for keyword groups and keyword leaves");
            Reject(()=>FolderMap.Parse("<L1>\nOrphan\n0\n</L1>\nend"),"Orphan map branches rejected");
            Reject(()=>FolderMap.Parse("<L0>\nRoot\n0\n</L0>"),"Truncated map rejected");
            string samples=args.SkipWhile(x=>x!="--samples").Skip(1).FirstOrDefault()??Path.Combine(Environment.CurrentDirectory,"code_v3","test-fixtures","v2-converted");
            string libraryPath=Path.Combine(scratch,"library");Directory.CreateDirectory(libraryPath);
            int expected=0,files=0;var sourceHashes=new Dictionary<string,string>();
            if(Directory.Exists(samples))
            {
                foreach(string category in Library.Categories)
                {
                    string dir=Path.Combine(samples,category);if(!Directory.Exists(dir))continue;
                    foreach(string path in Directory.EnumerateFiles(dir,"*.tracker.json",SearchOption.AllDirectories))
                    {
                        sourceHashes[path]=JsonIO.Hash(path);string dest=Path.Combine(libraryPath,Path.GetRelativePath(samples,path));Directory.CreateDirectory(Path.GetDirectoryName(dest)!);File.Copy(path,dest);
                        var input=Library.ReadMetadata(path);expected+=input.Records.Count;files++;
                        foreach(var record in input.Records)if(File.Exists(record.AttachmentPath)){sourceHashes[record.AttachmentPath]=JsonIO.Hash(record.AttachmentPath);string target=SafeFiles.Resolve(Path.GetDirectoryName(dest)!,record.Attachment);if(!File.Exists(target))File.Copy(record.AttachmentPath,target);}
                    }
                }
                foreach(string file in new[]{"active-folders.tracker-map.json","map.txt","expansion.txt"})if(File.Exists(Path.Combine(samples,file))){string path=Path.Combine(samples,file);sourceHashes[path]=JsonIO.Hash(path);File.Copy(path,Path.Combine(libraryPath,file));}
            }
            string folder=Path.Combine(libraryPath,"documents","test");Directory.CreateDirectory(folder);string metadata=Path.Combine(folder,"sample.tracker.json");
            var first=new Record{Source="Internet",Date="20260101",Title="Radio, AI",Author="Zoë",Venue="IEEE",Year="2026",Details="MIMO\r\nnetwork notes",Extension="pdf",Score="75",Review="2",Category="documents",AddedVia="Single",Attachment="Radio, AI_Zoë_2026.pdf"};
            var second=new Record{Source="Local",Date="20260102",Title="OFDM study",Author="Tester",Venue="arXiv",Year="2025",Details="wireless",Extension="txt",Category="documents",AddedVia="Single",Attachment="OFDM study_Tester_2025.txt"};
            JsonIO.Write(metadata,new Metadata{Records=[first]});JsonIO.Write(Path.Combine(folder,"second.tracker.json"),new Metadata{Records=[second]});expected+=2;
            File.WriteAllText(Path.Combine(folder,first.Attachment),"test attachment");File.WriteAllText(Path.Combine(folder,second.Attachment),"test");
            using(var library=new Library(libraryPath,Path.Combine(scratch,"index.sqlite")))
            {
                library.Refresh();Check(Library.Categories.Sum(c=>library.Search(c).Count)==expected,$"All {files} supplied JSON files indexed ({expected} records with fixtures)");
                Check(library.Search("documents","Zoë").Count==1,"Unicode substring search");
                Check(library.Search("documents",rules:["MIMO,Zoë","OFDM,Tester"]).Count==2,"Active folders: AND across fields within a row, OR between rows");
                Check(library.Search("documents",rules:["MIMO,Zoë; OFDM,Tester"]).Count==2,"Indexed Active Folder search accepts semicolon OR inside one keyword entry");
                Check(library.Search("documents",rules:[]).Count==0,"Empty active-folder rules match nothing");
                Check(library.Search("documents","AI").Any(r=>r.Title=="Radio, AI"),"Short substring fallback");
                Check(library.Search("documents","%_' OR 1=1").Count==0,"Search treats SQL metacharacters literally");
                var meta=Library.ReadMetadata(metadata);string id=meta.Records[0].Id;string jsonHash=JsonIO.Hash(metadata);
                bool unchanged=library.Refresh();Check(!unchanged&&JsonIO.Hash(metadata)==jsonHash,"Unchanged JSON scans report no index changes or metadata rewrites");
                var record=library.Search("documents","Zoë").Single();string attachment=record.AttachmentPath;record.Title="Renamed publication";record.Author="Updated author";record.Year="2030";record.Venue="Updated venue";record.Review="4";record.Score="99";
                library.Save(record,jsonHash);var updated=library.Search("documents","Renamed publication").Single();
                Check(updated.Id==id&&updated.AttachmentPath==attachment&&updated.Status=="Read"&&updated.Score=="99"&&updated.Author=="Updated author"&&updated.Year=="2030","Title and detail editing preserves identity and attachment link");
                Check(Library.ReadMetadata(metadata).Records.Count==1&&library.Search("documents","OFDM study").Count==1,"Editing keeps one current JSON record while preserving other documents in their own metadata files");
                string source=Path.Combine(scratch,"added.txt");File.WriteAllText(source,"stored document contents");
                var added=library.Add(new Record{Title="Added cabinet",Category="cabinets"},source);File.Delete(source);
                Check(File.ReadAllText(added.AttachmentPath)=="stored document contents"&&library.Search("cabinets","Added cabinet").Count==1,"Adding stores an independent attachment copy in the library");
                Check(Path.GetDirectoryName(added.AttachmentPath)==Path.Combine(libraryPath,"cabinets",added.Date)&&added.Attachment=="Added cabinet.txt"&&added.OriginalFilename=="added.txt","New attachments use a YYYYMMDD folder and a shorter readable filename");
                Reject(()=>library.Add(new Record{Title="Invalid date",Date="../outside"},null,"fixture"),"Invalid date folders are rejected before writing attachments");
                var note=library.Add(new Record{Title="New chronicle",Category="chronicles"},null,"chronicle text");
                Check(File.ReadAllText(note.AttachmentPath)=="chronicle text"&&library.Search("chronicles","New chronicle").Count==1,"Chronicles store actual text attachments");
                var duplicate=library.Add(new Record{Title="New chronicle",Category="chronicles"},null,"second chronicle");Check(duplicate.Attachment.EndsWith(" (2).txt")&&File.ReadAllText(note.AttachmentPath)=="chronicle text"&&File.ReadAllText(duplicate.AttachmentPath)=="second chronicle","Duplicate metadata filenames receive a numeric suffix without overwriting attachments");
                library.DeleteRecords([added],true);Check(!File.Exists(added.AttachmentPath)&&!File.Exists(added.MetadataPath),"Permanent deletion removes JSON and its independently owned attachment");
                var noteMeta=Library.ReadMetadata(note.MetadataPath);var sharedNote=noteMeta.Records[0].Copy();sharedNote.Id=Guid.NewGuid().ToString("N");sharedNote.Title="Shared note";JsonIO.Write(note.MetadataPath.Replace(".tracker.json","-shared.tracker.json"),new Metadata{Records=[sharedNote]});library.Refresh();
                library.DeleteRecords([note],true);Check(!File.Exists(note.AttachmentPath)&&library.Search("chronicles","Shared note").Count==1&&File.Exists(library.Search("chronicles","Shared note").Single().AttachmentPath),"Shared legacy links are separated before deletion so other records retain independent attachments");
                bool conflict=false;try{library.Save(updated,jsonHash);}catch(IOException){conflict=true;}Check(conflict,"Stale metadata edits rejected");
                string export=Path.Combine(scratch,"export","documents");library.Export([updated],export);
                Check(Directory.GetFiles(export).Length==1&&Directory.GetFiles(export,"*.tracker.json").Length==0&&File.Exists(updated.MetadataPath),"Exports contain only attachments and leave source JSON metadata in the library");
                library.Export([updated],export);Check(Directory.GetDirectories(export).Length==0&&Directory.GetFiles(export).Length==2&&Directory.GetFiles(export,"*.tracker.json").Length==0&&Directory.GetFiles(export).Any(path=>path.EndsWith(" (2).pdf")),"Attachment-only exports remain flat and protect repeated filenames with numeric suffixes");
                updated.Deleted=true;library.Save(updated,JsonIO.Hash(updated.MetadataPath));Check(library.Search("documents","Renamed publication").Count==0&&File.Exists(attachment),"Soft delete removes search record and retains attachment");
                // Malformed JSON must retain the last good index entry without overwriting the file.
                string before=File.ReadAllText(metadata);File.WriteAllText(metadata,"{ broken JSON");library.Refresh();Check(library.Issues.Any(x=>x.Contains("sample.tracker.json"))&&File.ReadAllText(metadata)=="{ broken JSON","Malformed authoritative JSON is reported and retained");File.WriteAllText(metadata,before);library.Refresh();
                // Test actual disk-backed index at a representative library size.
                string benchmarkFolder=Path.Combine(folder,"benchmark");Directory.CreateDirectory(benchmarkFolder);File.WriteAllText(Path.Combine(benchmarkFolder,"benchmark.txt"),"fixture");
                var benchmarkFiles=new List<string>();for(int i=0;i<10000;i++){string file=Path.Combine(benchmarkFolder,$"{i:D5}.tracker.json");File.WriteAllText(Path.Combine(benchmarkFolder,$"{i:D5}.txt"),"fixture");File.WriteAllText(file,System.Text.Json.JsonSerializer.Serialize(new Metadata{Records=[new Record{Title=$"Benchmark wireless publication {i:D5}",Author="Researcher",Details="neural radio communications",Attachment=$"{i:D5}.txt",Source="Benchmark"}]},JsonIO.Options));benchmarkFiles.Add(file);}
                var watch=Stopwatch.StartNew();library.Refresh();log.Add($"BENCHMARK: cold indexing 10,000 synthetic records: {watch.Elapsed.TotalSeconds:F2}s");watch.Restart();var result=library.Search("documents","publication 07321");watch.Stop();
                Check(result.Count==1&&result[0].Title.EndsWith("07321"),"Indexed substring query across 10,000 synthetic records returns exact result");log.Add($"BENCHMARK: selective search: {watch.Elapsed.TotalMilliseconds:F2}ms");
                log.Add($"BENCHMARK: index size: {new FileInfo(library.CachePath).Length/1048576.0:F2} MiB plus WAL");
                watch.Restart();library.Refresh();watch.Stop();log.Add($"BENCHMARK: unchanged refresh: {watch.Elapsed.TotalMilliseconds:F2}ms");
                foreach(string file in Directory.EnumerateFiles(benchmarkFolder))File.Delete(file);Directory.Delete(benchmarkFolder);library.Refresh();Check(library.Search("documents","Benchmark wireless publication").Count==0,"Removing metadata removes stale search entries");
            }
            var roundTrip=FolderMap.Load(libraryPath);JsonIO.Write(FolderMap.FilePath(libraryPath),roundTrip);var again=FolderMap.Load(libraryPath);Check(again.Roots.Select(x=>x.Id).SequenceEqual(roundTrip.Roots.Select(x=>x.Id)),"JSON map round-trip preserves stable IDs");
            foreach(var entry in sourceHashes)Check(JsonIO.Hash(entry.Key)==entry.Value,"Original untouched: "+Path.GetFileName(entry.Key));
            // Instantiate and lay out the actual forms to catch splitter, docking, icon and control construction errors.
            ApplicationConfiguration.Initialize();AdditionUndoTests.Run(scratch,report,Check);SettingsTests.Run(scratch,report,Check);using(var main=new MainForm(null)){main.RenderTestPreview(libraryPath,Path.Combine(scratch,"index.sqlite"),Path.Combine(Path.GetDirectoryName(report)!,"preview.png"),Check);Check(main.Controls.Count>0,"Main window renders with data and legacy icons");main.VerifyPortableClose(Check);}
            SourceBrowserTests.Run(scratch,Check);
            MaintenanceTests.Run(scratch,report,Check,log);using(var header=new MainForm(null))header.VerifyResultCheckHeader(scratch,report,Check);PdfCopyTests.Run(scratch,Check);
            VersionTests.Run(scratch,report,Check);ColumnOrderTests.Run(scratch,Check);
            string performanceLibrary=SearchPerformanceTests.Run(scratch,Check,log);
            using(var performance=new MainForm(null))performance.VerifyLargeLibraryViews(performanceLibrary,Check,log);
            using(var editor=new RecordEditor(new Record{Title="Publication title",Author="Author",Venue="Venue",Year="2026",Source="Internet",Details="Keywords and review notes",Score="85",Review="3"}))
            {
                editor.ShowInTaskbar=false;editor.StartPosition=FormStartPosition.Manual;editor.Location=new(-20000,-20000);editor.Show();Application.DoEvents();using var bitmap=new Bitmap(editor.Width,editor.Height);editor.DrawToBitmap(bitmap,new Rectangle(0,0,editor.Width,editor.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"editor-preview.png"));editor.Hide();Check(editor.Controls.Count>0,"Metadata editor renders all editable fields");
                IEnumerable<Control> All(Control root)=>root.Controls.Cast<Control>().SelectMany(c=>new[]{c}.Concat(All(c)));
                editor.Show();var controls=All(editor).ToList();var details=controls.OfType<TextBox>().Single(x=>x.Multiline);editor.ExecuteShortcut(Keys.Alt|Keys.K);Check(details.Text==""&&controls.OfType<TextBox>().Any(x=>x.Text=="Publication title"),"Clear keywords shortcut keeps other article fields intact");
                string originalDate=editor.Value.Date;Check(!controls.OfType<TextBox>().Any(box=>box.Name=="Date"),"Metadata editor has no editable Date field");
                string attachment=controls.OfType<TextBox>().Single(x=>x.ReadOnly).Text;editor.ExecuteShortcut(Keys.Alt|Keys.A);Check(controls.OfType<TextBox>().Single(x=>x.ReadOnly).Text==attachment&&!controls.OfType<TextBox>().Any(x=>x.Text=="Publication title"),"Clear entries shortcut preserves the attachment selection");
                Check(editor.Value.Date==originalDate,"Clearing metadata fields preserves the immutable library-folder date");
                Check(controls.OfType<Button>().All(button=>!string.IsNullOrWhiteSpace(button.AccessibleDescription)&&button.Text.Contains('(')),"Every details-editor button has a named shortcut and descriptive hint");Check(!editor.ExecuteShortcut(Keys.Control|Keys.A),"Editor shortcuts preserve standard Ctrl+A text selection");editor.Hide();
            }
            AutofillTests.Run(scratch,samples,report,Check);
            DocumentImportTests.Run(scratch,report,Check);
            DroppedDocumentsTests.Run(scratch,report,Check);
            CabinetImportTests.Run(scratch,report,Check);
            ModernizationTests.Run(scratch,Check);
            using(var recorder=new Recorder())
            {
                recorder.ShowInTaskbar=false;recorder.StartPosition=FormStartPosition.Manual;recorder.Location=new(-20000,-20000);recorder.Show();Application.DoEvents();using var bitmap=new Bitmap(recorder.Width,recorder.Height);recorder.DrawToBitmap(bitmap,new Rectangle(0,0,recorder.Width,recorder.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"recorder-preview.png"));Check(recorder.Controls[0].Controls.OfType<TrackBar>().Count()==1,"Recording form renders format controls and playback-position slider (microphone not exercised)");recorder.Hide();
                var formatInputs=recorder.Controls[0].Controls.Find("RecordingFormat",false).Single().Controls.OfType<ComboBox>().ToArray();Check(formatInputs.Length==3&&formatInputs.Select(input=>input.Top).Distinct().Count()==1&&formatInputs.Max(input=>input.Width)-formatInputs.Min(input=>input.Width)<=2,"Recording format inputs occupy three aligned equal columns");
                var recordingButtons=recorder.Controls[0].Controls.Find("RecordingActions",false).Single().Controls.OfType<Button>().ToArray();Check(recordingButtons.Length==4&&recordingButtons.Select(button=>button.Top).Distinct().Count()==1&&recordingButtons.Max(button=>button.Width)-recordingButtons.Min(button=>button.Width)<=2,"Recording action buttons share a single aligned row");
                Check(recordingButtons.All(button=>!string.IsNullOrWhiteSpace(button.AccessibleDescription)&&button.Text.Contains('(')),"Recording buttons retain their names with shortcuts and descriptive hints");
            }
            using(var createLibrary=new NewLibraryDialog(scratch))
            {
                createLibrary.ShowInTaskbar=false;createLibrary.StartPosition=FormStartPosition.Manual;createLibrary.Location=new(-20000,-20000);createLibrary.Show();Application.DoEvents();using var bitmap=new Bitmap(createLibrary.Width,createLibrary.Height);createLibrary.DrawToBitmap(bitmap,new Rectangle(0,0,createLibrary.Width,createLibrary.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"new-library-preview.png"));Check(createLibrary.LibraryRoot==null,"New-library dialog opens without creating a library before confirmation");createLibrary.Hide();
            }
            log.Add($"SUCCESS: {checks} checks passed.");File.WriteAllLines(report,log);return 0;
        }
        catch(Exception ex){log.Add(ex.ToString());File.WriteAllLines(report,log);return 1;}
        finally
        {
            // Only our unique temporary test tree is removed; user library paths are never cleanup targets.
            if(Path.GetFileName(scratch).StartsWith("TrackerV3-tests-",StringComparison.Ordinal))try{Directory.Delete(scratch,true);}catch{}
        }
    }
}


