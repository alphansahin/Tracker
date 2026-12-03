using System.Diagnostics;
using System.Text.Json.Nodes;

namespace Tracker;

internal static class MaintenanceTests
{
    internal static void Run(string scratch,string report,Action<bool,string> check,List<string> log)
    {
        var primary=new Rectangle(0,0,1920,1040);var secondary=new Rectangle(-1920,0,1920,1040);var minimum=new Size(900,600);
        check(MainWindowPlacement.Fit(new(100,90,1100,750),[primary],minimum)==new Rectangle(100,90,1100,750),"Window restoration keeps a valid remembered position and size");
        check(MainWindowPlacement.Fit(new(-1800,70,1100,750),[primary,secondary],minimum)==new Rectangle(-1800,70,1100,750),"Valid negative coordinates on a connected monitor are retained");
        foreach(var saved in new[]{new Rectangle(15000,-9000,1200,800),new Rectangle(100,50,8000,6000),new Rectangle(1800,900,1300,800),new Rectangle(int.MaxValue,int.MinValue,int.MaxValue,1)})
            check(primary.Contains(MainWindowPlacement.Fit(saved,[primary],minimum)),"Off-screen, oversized or corrupt saved window geometry is recovered onto the working screen: "+saved);
        var small=new Rectangle(0,0,800,540);check(small.Contains(MainWindowPlacement.Fit(new(200,200,1440,900),[small],minimum)),"Restored window fits a screen smaller than the normal minimum size");
        string app=Path.Combine(scratch,"Window preferences");Directory.CreateDirectory(app);JsonIO.Write(LibraryLocation.SettingsPath(app),new{Library="library",DefaultUserName="Example Writer",CustomPreference="Keep me"});
        using(var window=new Form{Bounds=new(60,70,1000,650),MinimumSize=new(500,300)})MainWindowPlacement.Save(window,app,maximized:true);
        var stored=MainWindowPlacement.Read(app);var json=JsonNode.Parse(File.ReadAllText(LibraryLocation.SettingsPath(app)))!;
        check(stored is{Width:1000,Height:650,Maximized:true}&&json["Library"]!.GetValue<string>()=="library"&&json["DefaultUserName"]!.GetValue<string>()=="Example Writer"&&json["CustomPreference"]!.GetValue<string>()=="Keep me","Window placement saves in existing portable settings without overwriting the library, author or custom preferences");
        LibraryLocation.SaveUserName(app,"Changed Writer");check(MainWindowPlacement.Read(app)==stored,"Changing the default author preserves window placement");
        json=JsonNode.Parse(File.ReadAllText(LibraryLocation.SettingsPath(app)))!;json["MainWindow"]=new JsonObject{["Width"]="bad"};JsonIO.Write(LibraryLocation.SettingsPath(app),json);
        check(MainWindowPlacement.Read(app)==null&&LibraryLocation.UserName(app)=="Changed Writer","Malformed optional window settings do not discard the existing author preference");
        using(var fresh=new Form{MinimumSize=new(900,600)}){MainWindowPlacement.Restore(fresh,app);check(Screen.AllScreens.Any(screen=>screen.WorkingArea.Contains(fresh.Bounds)),"First launch or invalid optional settings use bounds that fit an available working area");}
        string root=LibraryLocation.CreateNew(scratch,"Deletion benchmark");using var library=new Library(root);
        string folder=Path.Combine(root,"documents","fixture");Directory.CreateDirectory(folder);
        for(int i=0;i<1500;i++)
        {
            string name=$"fixture-{i:0000}.txt";File.WriteAllText(Path.Combine(folder,name),"source fixture");
            File.WriteAllText(Path.Combine(folder,name+".tracker.json"),System.Text.Json.JsonSerializer.Serialize(new Metadata{Records=[new Record{Title=$"Deletion fixture {i:0000}",Details="indexed metadata fixture, wireless network reading",Attachment=name,Extension="txt"}]},JsonIO.Options));
        }
        library.Refresh();var selected=library.Search("documents","Deletion fixture 0000").Single();var messages=new List<string>();var watch=Stopwatch.StartNew();library.DeleteRecords([selected],progress:messages.Add);watch.Stop();
        check(library.LastDeletionMetadataReads==1,"Deleting one indexed record rereads only its selected metadata after the safety refresh, not all 1,500 JSON files");
        check(messages.Count(message=>message.Contains("Reading search index"))==1&&messages.Any(message=>message.Contains("Updating deleted search entries")),"Deletion performs one reconciliation scan and then removes targeted index entries directly");
        check(library.Counts()["documents"]==1499&&library.Search("documents","Deletion fixture 0000").Count==0&&!File.Exists(selected.MetadataPath)&&!File.Exists(selected.AttachmentPath),"Targeted deletion removes the JSON, attachment, cached count and indexed search result together");
        check(messages.Last().Contains("100%"),"Deletion reports actual progress through completion");
        log.Add($"BENCHMARK: delete one record from 1,500 indexed records: {watch.Elapsed.TotalMilliseconds:F1} ms, {library.LastDeletionMetadataReads} post-refresh metadata read(s).");
        string lockedRoot=LibraryLocation.CreateNew(scratch,"Sync cleanup backlog");using(var lockedLibrary=new Library(lockedRoot))
        {
            var handles=new List<FileStream>();var journals=new List<string>();
            try
            {
                for(int i=0;i<8;i++)
                {
                    string stage=Path.Combine(lockedLibrary.DeletionCleanupRoot,Guid.NewGuid().ToString("N"));Directory.CreateDirectory(stage);
                    string file=Path.Combine(stage,"000000.data"),journal=Path.Combine(stage,"operation.json");File.WriteAllText(file,"committed sync-locked file");
                    JsonIO.Write(journal,new{Committed=true,Moves=Array.Empty<object>()});journals.Add(journal);handles.Add(new FileStream(file,FileMode.Open,FileAccess.Read,FileShare.Read));
                }
                string rollback=Path.Combine(lockedRoot,Library.DeletePending,Guid.NewGuid().ToString("N"));Directory.CreateDirectory(rollback);
                string original="documents/restored.txt";File.WriteAllText(Path.Combine(rollback,"000000.data"),"uncommitted file");JsonIO.Write(Path.Combine(rollback,"operation.json"),new{Committed=false,Moves=new[]{new{Original=original,Staged="000000.data"}}});
                var cleanup=Stopwatch.StartNew();lockedLibrary.Refresh();cleanup.Stop();
                check(cleanup.ElapsedMilliseconds<2500&&journals.All(File.Exists),"A backlog of sync-locked committed files has bounded retry time and retains every recovery journal");
                check(File.Exists(Path.Combine(lockedRoot,original))&&!Directory.Exists(rollback),"Pending committed locks never skip rollback of an uncommitted deletion");
                log.Add($"BENCHMARK: reconciliation with eight locked committed operations: {cleanup.Elapsed.TotalMilliseconds:F1} ms.");
            }
            finally{foreach(var handle in handles)handle.Dispose();lockedLibrary.CleanupTemporaryDeletions();}
            check(journals.All(journal=>!File.Exists(journal)),"Committed cleanup completes after sync-style file locks are released");
        }
        using var main=new MainForm(null);main.VerifyAsyncDeletion(root,check);
    }
}

public sealed partial class MainForm
{
    internal void VerifyAsyncDeletion(string root,Action<bool,string> check)
    {
        previewMode=true;timer.Stop();library=new Library(root);library.Refresh();map=FolderMap.Load(root);mapHash=JsonIO.Hash(FolderMap.FilePath(root));BuildTree();RunSearch();
        ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;Location=new(-20000,-20000);Show();Application.DoEvents();timer.Stop();
        var selected=rows[0];int heartbeats=0;using var pulse=new System.Windows.Forms.Timer{Interval=1};pulse.Tick+=(_,_)=>heartbeats++;pulse.Start();
        var task=DeleteSelectedAsync([selected]);check(!task.IsCompleted&&busy&&!work.Enabled&&!tools.Enabled,"Deletion begins asynchronously and guards other library operations");
        var watch=Stopwatch.StartNew();while(!task.IsCompleted&&watch.ElapsedMilliseconds<30000){Application.DoEvents();Thread.Sleep(2);}if(!task.IsCompleted)throw new TimeoutException("Asynchronous deletion did not finish within 30 seconds.");task.GetAwaiter().GetResult();pulse.Stop();timer.Stop();
        check(heartbeats>0&&!busy&&work.Enabled&&tools.Enabled&&rows.All(record=>record.Id!=selected.Id),$"Windows UI messages keep running and the list refreshes: ticks={heartbeats}, busy={busy}, work={work.Enabled}, tools={tools.Enabled}, remains={rows.Any(record=>record.Id==selected.Id)}, status={status.Text}");
        check(status.Text!.StartsWith("Deleted 1 records."),"Asynchronous deletion reports successful completion");mapDirty=false;Hide();
    }
}
