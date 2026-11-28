using System.Diagnostics;
using System.Text.Json.Nodes;

namespace Tracker;

internal static class ModernizationTests
{
    static void Wait(Task task){var watch=Stopwatch.StartNew();while(!task.IsCompleted&&watch.ElapsedMilliseconds<30000){Application.DoEvents();Thread.Sleep(5);}if(!task.IsCompleted)throw new TimeoutException("Import navigation did not finish.");task.GetAwaiter().GetResult();Application.DoEvents();}
    static void Show(Form form){form.ShowInTaskbar=false;form.StartPosition=FormStartPosition.Manual;form.Location=new(-20000,-20000);form.Show();Application.DoEvents();}
    static IEnumerable<Control> All(Control parent)=>parent.Controls.Cast<Control>().SelectMany(control=>new[]{control}.Concat(All(control)));
    public static void Run(string scratch,Action<bool,string> check)
    {
        using(var fields=new RecordFields(new Record{Title="Original",Author="Author",Details="First line\r\nSecond line"}))
        {
            var title=All(fields).OfType<TextBox>().Single(box=>box.Name=="Title");
            var author=All(fields).OfType<TextBox>().Single(box=>box.Name=="Author");
            title.Text="  A fascinating\r\npolynomial\nsequence\u2028with\ttabs  ";
            author.Text="First [replace] Last";author.Select(6,9);author.SelectedText="  Jane\r\nResearcher  ";
            var draft=fields.ReadDraft();
            check(draft.Title=="A fascinating polynomial sequence with tabs"&&draft.Author=="First Jane Researcher Last","Metadata fields join pasted line breaks and tabs without discarding text or replacing surrounding text");
            check(draft.Details=="First line\r\nSecond line","Details and keywords retain their multiline formatting");
        }
        string locationRoot=LibraryLocation.CreateNew(scratch,"Import preferences");string chosen=Path.Combine(locationRoot,"source");Directory.CreateDirectory(chosen);
        check(ImportLocations.Find(locationRoot,"documents")==locationRoot,"New import source defaults to the selected library root");
        using(var dialog=new NewDocumentDialog(locationRoot,Path.Combine(locationRoot,Library.IndexFilename)))
        {
            Show(dialog);Wait(dialog.SingleBrowser.NavigationTask);check(dialog.SingleBrowser.CurrentFolder==locationRoot&&All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Source").Text=="Internet","New document initially browses the library and defaults Source to Internet");
            dialog.SingleBrowser.Navigate(chosen);Wait(dialog.SingleBrowser.NavigationTask);dialog.Close();
        }
        using(var dialog=new NewDocumentDialog(locationRoot,Path.Combine(locationRoot,Library.IndexFilename)))
        {
            Show(dialog);Wait(dialog.SingleBrowser.NavigationTask);check(dialog.SingleBrowser.CurrentFolder==chosen,"Reopening New document remembers the user-selected source folder");dialog.Close();
        }
        check(ImportLocations.Find(locationRoot,"cabinets")==locationRoot,"Cabinets has an independent source-folder preference");
        string moved=locationRoot+" moved";Directory.Move(locationRoot,moved);check(ImportLocations.Find(moved,"documents")==Path.Combine(moved,"source"),"Relative import locations remain portable when the library moves");Directory.Delete(Path.Combine(moved,"source"));check(ImportLocations.Find(moved,"documents")==moved,"Unavailable saved source folders fall back to the library");
        check(new ImportDraft(Path.Combine(scratch,"example.pdf"),"documents").Value.Source=="Internet","Bulk and dropped-file drafts default Source to Internet");
        using(var dialog=new DeleteRecordsDialog(3))
        {
            Show(dialog);var controls=All(dialog).ToArray();string text=string.Join(" ",controls.OfType<Label>().Select(label=>label.Text));
            check(!controls.OfType<CheckBox>().Any()&&text.Contains("JSON")&&text.Contains("attachment")&&text.Contains("cannot be undone")&&!text.Contains("trash",StringComparison.OrdinalIgnoreCase),"Delete confirmation clearly removes JSON plus attachment, without a trash checkbox");dialog.Close();
        }
        string deepRoot=LibraryLocation.CreateNew(scratch,"Deep tree");var map=new FolderMap();var rootNode=new FolderNode{Title="Level 0"};map.Roots.Add(rootNode);var node=rootNode;
        for(int level=1;level<=100;level++){var child=new FolderNode{Title="Level "+level};node.Children.Add(child);node=child;}node.Keywords.Add("deep keyword");JsonIO.Write(FolderMap.FilePath(deepRoot),map);
        var loaded=FolderMap.Load(deepRoot);int depth=0;for(var current=loaded.Roots[0];current.Children.Count>0;current=current.Children[0])depth++;
        check(depth==100,"Tree map JSON supports 100 levels without the former four/64-level restrictions");
        using(var icons=TreeIcons.Create(100))check(icons.Images.ContainsKey("L0")&&icons.Images.ContainsKey("L4")&&icons.Images.ContainsKey("L5")&&icons.Images.ContainsKey("L100")&&icons.Images.ContainsKey("K")&&icons.Images.ContainsKey("LK")&&icons.Images["L100"]!.Width>=16,"Embedded original shapes and generated L5 through L100 icons are available without external files");
        using(var main=new MainForm(null))main.VerifyDeepTreeIcons(deepRoot,check);

        string libraryRoot=LibraryLocation.CreateNew(scratch,"Ownership and deletion"),folder=Path.Combine(libraryRoot,"documents");string shared=Path.Combine(folder,"shared.txt");File.WriteAllText(shared,"shared legacy contents");
        string a=Path.Combine(folder,"a.tracker.json"),b=Path.Combine(folder,"b.tracker.json");JsonIO.Write(a,new Metadata{Records=[new Record{Title="Owner A",Attachment="shared.txt"}]});
        var custom=JsonNode.Parse(System.Text.Json.JsonSerializer.Serialize(new Metadata{Records=[new Record{Title="Owner B",Attachment="shared.txt"}]},JsonIO.Options))!;custom["CustomRoot"]="Preserve me";custom["Records"]![0]!["CustomRecord"]="Preserve record";JsonIO.Write(b,custom);
        using(var library=new Library(libraryRoot))
        {
            library.Refresh();var records=library.Search("documents");check(records.Count==2&&records.Select(record=>record.AttachmentPath).Distinct(StringComparer.OrdinalIgnoreCase).Count()==2&&records.All(record=>File.ReadAllText(record.AttachmentPath)=="shared legacy contents"),"Existing shared links become independently owned attachment copies");
            var preserved=JsonNode.Parse(File.ReadAllText(b))!;check(preserved["CustomRoot"]!.GetValue<string>()=="Preserve me"&&preserved["Records"]![0]!["CustomRecord"]!.GetValue<string>()=="Preserve record","Ownership repair preserves extra JSON metadata properties");
            var first=records.Single(record=>record.Title=="Owner A");var other=records.Single(record=>record.Title=="Owner B");
            other.Attachment=first.Attachment;JsonIO.Write(b,new Metadata{Records=[other]});var info=new FileInfo(b);
            using(var legacyCache=new Sqlite(library.CachePath))
            {
                string relative=Path.GetRelativePath(libraryRoot,b).Replace('\\','/');legacyCache.Execute("UPDATE records SET payload=? WHERE path=?",System.Text.Json.JsonSerializer.Serialize(other,JsonIO.Options),relative);legacyCache.Execute("UPDATE files SET stamp=? WHERE path=?",info.Length+":"+info.LastWriteTimeUtc.Ticks,relative);
            }
            using(var handle=new FileStream(first.AttachmentPath,FileMode.Open,FileAccess.Read,FileShare.None))library.Refresh();
            library.Refresh();records=library.Search("documents");check(records.Select(record=>record.AttachmentPath).Distinct().Count()==2&&records.All(record=>File.ReadAllText(record.AttachmentPath)=="shared legacy contents"),"Ownership repair retries cached legacy shared links after a temporary source lock is released");
            first=records.Single(record=>record.Title=="Owner A");other=records.Single(record=>record.Title=="Owner B");library.DeleteRecords([first]);check(!File.Exists(first.MetadataPath)&&!File.Exists(first.AttachmentPath)&&File.Exists(other.MetadataPath)&&File.Exists(other.AttachmentPath)&&library.Search("documents").Count==1,"Permanent deletion removes the selected JSON and attachment without affecting another independent record");
            var locked=library.Add(new Record{Title="Locked deletion"},null,"Locked contents");bool rejected=false;
            using(var handle=new FileStream(locked.AttachmentPath,FileMode.Open,FileAccess.Read,FileShare.None))try{library.DeleteRecords([locked]);}catch(IOException){rejected=true;}
            check(rejected&&File.Exists(locked.MetadataPath)&&File.Exists(locked.AttachmentPath)&&library.Search("documents","Locked deletion").Count==1,"Failure to remove an attachment rolls its metadata back instead of leaving half-deleted records");
            string interrupted=Path.Combine(libraryRoot,".tracker-delete-pending",Guid.NewGuid().ToString("N"));Directory.CreateDirectory(interrupted);
            JsonIO.Write(Path.Combine(interrupted,"operation.json"),new{Committed=false,Moves=new[]{new{Original=Path.GetRelativePath(libraryRoot,locked.MetadataPath),Staged="metadata.data"},new{Original=Path.GetRelativePath(libraryRoot,locked.AttachmentPath),Staged="attachment.data"}}});File.Move(locked.MetadataPath,Path.Combine(interrupted,"metadata.data"));File.Move(locked.AttachmentPath,Path.Combine(interrupted,"attachment.data"));
            library.Refresh();check(File.Exists(locked.MetadataPath)&&File.Exists(locked.AttachmentPath)&&!Directory.Exists(interrupted),"An interrupted uncommitted deletion restores both files on the next library load");
            locked.Title="Backup deletion";library.Save(locked,JsonIO.Hash(locked.MetadataPath));library.DeleteRecords([locked]);check(!File.Exists(locked.MetadataPath)&&!File.Exists(locked.MetadataPath+".bak")&&!File.Exists(locked.AttachmentPath),"Permanent deletion also removes metadata backups so deleted records do not reappear");
            string committed=Path.Combine(libraryRoot,".tracker-delete-pending",Guid.NewGuid().ToString("N"));Directory.CreateDirectory(committed);
            string staged=Path.Combine(committed,"000000.data"),journal=Path.Combine(committed,"operation.json");File.WriteAllText(staged,"Sync-locked deleted attachment");
            JsonIO.Write(journal,new{Committed=true,Moves=new[]{new{Original="documents/deleted.txt",Staged="000000.data"}}});
            using(var handle=new FileStream(staged,FileMode.Open,FileAccess.Read,FileShare.ReadWrite))
            {
                library.Refresh();
                string local=Path.Combine(library.DeletionCleanupRoot,Path.GetFileName(committed));
                check((File.Exists(journal)||File.Exists(Path.Combine(local,"operation.json")))&&(File.Exists(staged)||File.Exists(Path.Combine(local,"000000.data")))&&library.Issues.Any(issue=>issue.Contains("Deletion cleanup pending")),"A sync lock retains the committed deletion journal and reports pending cleanup without failing Refresh");
                library.Refresh();check(File.Exists(journal)||File.Exists(Path.Combine(local,"operation.json")),"Repeated cleanup retries preserve recovery information while a file remains locked");
            }
            library.Refresh();check(!Directory.Exists(committed)&&!Directory.Exists(Path.Combine(library.DeletionCleanupRoot,Path.GetFileName(committed)))&&!library.Issues.Any(issue=>issue.Contains("Deletion cleanup pending")),"After a sync lock is released, Refresh permanently removes staged files and clears the pending issue");
            string localCleanup=Path.Combine(library.DeletionCleanupRoot,Guid.NewGuid().ToString("N"));Directory.CreateDirectory(localCleanup);
            JsonIO.Write(Path.Combine(localCleanup,"operation.json"),new{Committed=true,Moves=Array.Empty<object>()});File.WriteAllText(Path.Combine(localCleanup,"000000.data"),"Already committed temporary deletion");
            library.Refresh();check(!Directory.Exists(localCleanup)&&!Directory.Exists(library.DeletionCleanupRoot)&&Path.GetFullPath(library.DeletionCleanupRoot).StartsWith(Path.GetFullPath(Path.GetTempPath()),StringComparison.OrdinalIgnoreCase),"Tracker retries committed cleanup in Windows temporary storage and removes its empty temporary folders afterward");
            Directory.CreateDirectory(Path.GetDirectoryName(library.DeletionCleanupRoot)!);File.WriteAllText(library.DeletionCleanupRoot,"Simulated unavailable temporary directory");
            try
            {
                var fallback=library.Add(new Record{Title="Temporary storage fallback"},null,"Fallback attachment");library.DeleteRecords([fallback]);
                check(!File.Exists(fallback.MetadataPath)&&!File.Exists(fallback.AttachmentPath)&&!library.Issues.Any(issue=>issue.Contains("Deletion cleanup pending")),"Unavailable user temporary storage falls back to library cleanup without elevation or failed deletion");
            }
            finally{File.Delete(library.DeletionCleanupRoot);}
            string emptyStage=Path.Combine(libraryRoot,".tracker-delete-pending",Guid.NewGuid().ToString("N"));Directory.CreateDirectory(emptyStage);library.Refresh();
            check(!Directory.Exists(emptyStage),"An empty staging directory left after journal removal is safely cleaned on retry");
        }
        string missingRoot=LibraryLocation.CreateNew(scratch,"Missing shared attachments"),missingFolder=Path.Combine(missingRoot,"documents");
        foreach(string title in new[]{"First","Second"})JsonIO.Write(Path.Combine(missingFolder,title+".tracker.json"),new Metadata{Records=[new Record{Title=title,Attachment="missing.txt"}]});
        using(var library=new Library(missingRoot))
        {
            library.Refresh();var records=library.Search("documents");check(records.Count==2&&records.Select(record=>record.AttachmentPath).Distinct().Count()==2&&records.Any(record=>record.PendingAttachmentSource=="missing.txt"),"Missing shared attachments receive distinct owned destinations while retaining their original recovery source");
            File.WriteAllText(Path.Combine(missingFolder,"missing.txt"),"Late file contents");library.Refresh();records=library.Search("documents");check(records.All(record=>record.PendingAttachmentSource.Length==0&&File.ReadAllText(record.AttachmentPath)=="Late file contents"),"A missing shared source arriving later automatically produces independent attachment copies");
        }
    }
}
