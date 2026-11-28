using System.Diagnostics;

namespace Tracker;

internal static class AdditionUndoTests
{
    static IEnumerable<Control> All(Control parent)=>parent.Controls.Cast<Control>().SelectMany(control=>new[]{control}.Concat(All(control)));
    static void Wait(Task task)
    {
        var watch=Stopwatch.StartNew();while(!task.IsCompleted&&watch.ElapsedMilliseconds<45000){Application.DoEvents();Thread.Sleep(5);}
        if(!task.IsCompleted)throw new TimeoutException("Addition/undo did not finish.");task.GetAwaiter().GetResult();Application.DoEvents();
    }
    static void Show(Form form){form.ShowInTaskbar=false;form.StartPosition=FormStartPosition.Manual;form.Location=new(-20000,-20000);form.Show();Application.DoEvents();}
    public static void Run(string scratch,string report,Action<bool,string> check)
    {
        string sources=Path.Combine(scratch,"undo-sources");Directory.CreateDirectory(sources);
        string a=Path.Combine(sources,"first.pdf"),b=Path.Combine(sources,"second.pdf");File.WriteAllText(a,"first document");File.WriteAllText(b,"second document");
        var sourceHashes=new[]{a,b}.ToDictionary(path=>path,JsonIO.Hash);
        string root=LibraryLocation.CreateNew(scratch,"Undo library");var history=new AdditionUndoHistory(root);
        using(var library=new Library(root,null,history))
        {
            check(history.Latest==null,"Undo starts empty and has no persistent journal");
            var single=library.Add(new Record{Title="Single"},a);var first=history.Latest!;
            using(history.BeginBatch()){library.Add(new Record{Title="Batch A",Category="cabinets"},a,refresh:false);library.Add(new Record{Title="Batch B",Category="cabinets"},b,refresh:false);}
            library.Refresh();var batch=history.Latest!;
            check(batch.Entries.Count==2&&library.Search("cabinets").Count==2,"Multiple successful additions form one undo batch");
            library.Additions!.Undo(library,batch);
            check(library.Search("cabinets").Count==0&&library.Search("documents").Single().Id==single.Id&&ReferenceEquals(history.Latest,first),"Undo removes a complete batch and preserves earlier additions");
            history.Undo(library,first);
            check(history.Latest==null&&library.Search("documents").Count==0&&!File.Exists(single.MetadataPath)&&!File.Exists(single.AttachmentPath),"Undo single removes its JSON and owned library copy");
            using(history.BeginBatch()){}check(history.Latest==null,"Empty or entirely failed batches create no undo action");
            var edited=library.Add(new Record{Title="Edited metadata"},a);string before=File.ReadAllText(edited.MetadataPath);
            File.WriteAllText(edited.MetadataPath,before+" ");bool rejected=false;try{history.Undo(library,history.Latest!);}catch(IOException){rejected=true;}
            check(rejected&&File.Exists(edited.AttachmentPath)&&history.Latest!=null,"Undo refuses externally edited metadata without removing files or losing its receipt");
            File.WriteAllText(edited.MetadataPath,before);history.Undo(library,history.Latest!);
            var changed=library.Add(new Record{Title="Changed attachment"},a);var time=File.GetLastWriteTimeUtc(changed.AttachmentPath);
            File.WriteAllText(changed.AttachmentPath,"FIRST DOCUMENT");File.SetLastWriteTimeUtc(changed.AttachmentPath,time);rejected=false;
            try{history.Undo(library,history.Latest!);}catch(IOException){rejected=true;}
            check(rejected&&File.Exists(changed.MetadataPath),"Undo detects changed attachment contents even with unchanged size and timestamp");
            File.Copy(a,changed.AttachmentPath,true);File.SetLastWriteTimeUtc(changed.AttachmentPath,time);history.Undo(library,history.Latest!);
            using(history.BeginBatch()){library.Add(new Record{Title="Locked A"},a,refresh:false);library.Add(new Record{Title="Locked B"},b,refresh:false);}library.Refresh();
            var lockedBatch=history.Latest!;
            using(var locked=File.Open(lockedBatch.Entries[1].Record.AttachmentPath,FileMode.Open,FileAccess.Read,FileShare.None))
            {rejected=false;try{history.Undo(library,lockedBatch);}catch(IOException){rejected=true;}check(rejected&&lockedBatch.Entries.All(entry=>File.Exists(entry.Record.MetadataPath)&&File.Exists(entry.Record.AttachmentPath)),"A locked member prevents undoing any part of a batch");}
            history.Undo(library,lockedBatch);check(library.Search("documents").Count==0,"A blocked undo can be retried after the file lock is released");
            using(var cancellation=new CancellationTokenSource())
            {
                var session=new DocumentImportSession("documents");session.Get(a).Checked=session.Get(b).Checked=true;
                var progress=new InlineProgress(message=>{if(message.StartsWith("Adding 1/"))cancellation.Cancel();});
                try{DocumentImportSession.Import(session.Entries,root,library.CachePath,cancellation.Token,progress,history);}catch(OperationCanceledException){}
                check(history.Latest?.Entries.Count==1,"Successful work in a cancelled bulk operation remains undoable as one partial batch");
                history.Undo(library,history.Latest!);
            }
        }
        using(var library=new Library(root,null,history))
        {
            var added=Enumerable.Range(0,25).Select(i=>library.Add(new Record{Title=$"Uncapped addition {i}"},a,refresh:false)).ToArray();
            library.Refresh();int undone=0;
            while(history.Latest is {} batch){history.Undo(library,batch);undone++;}
            check(undone==25&&added.All(r=>!File.Exists(r.MetadataPath)&&!File.Exists(r.AttachmentPath)),"All 25 separate additions remain undoable, including those beyond the former history limit");
        }
        check(sourceHashes.All(pair=>File.Exists(pair.Key)&&JsonIO.Hash(pair.Key)==pair.Value),"Every undo preserves all original source bytes");
        CheckWindow("documents",root,sources,a,report,check);
        CheckWindow("cabinets",root,sources,a,report,check);
        CheckRecording(root,a,check);
        check(!Directory.EnumerateFiles(root,"*undo*",SearchOption.AllDirectories).Any(),"Closing addition windows leaves no undo JSON or temporary undo store in the library");
    }
    sealed class InlineProgress(Action<string> report):IProgress<string>{public void Report(string value)=>report(value);}
    static void CheckWindow(string category,string root,string sources,string file,string report,Action<bool,string> check)
    {
        string cache=Path.Combine(root,Library.IndexFilename);using var dialog=new NewDocumentDialog(root,cache,category,sources);
        Show(dialog);Wait(dialog.SingleBrowser.NavigationTask);dialog.SingleBrowser.SelectFile(file);Application.DoEvents();
        var undo=All(dialog).OfType<Button>().Single(button=>button.AccessibleName=="Undo addition");
        check(!undo.Enabled,$"New {category} window has no undo from another window");
        var title=All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title");title.Text="Details to complete";
        var create=All(dialog).OfType<Button>().Single(button=>button.Visible&&button.AccessibleName=="Create");
        string confirmation="";using(AdditionConfirmation.TestPrompt((_,message)=>{confirmation=message;return false;})){create.PerformClick();Wait(dialog.BatchTask);}
        check(!dialog.SingleAdded&&title.Text=="Details to complete"&&confirmation.Contains(root)&&confirmation.Contains(category)&&confirmation.Contains("1 record")&&!undo.Enabled,$"Declining single {category} confirmation keeps entries without creating a record");
        create.PerformClick();Wait(dialog.BatchTask);var saved=dialog.SelectedRecord!;
        check(dialog.Visible&&dialog.SingleAdded&&undo.Enabled&&File.Exists(saved.AttachmentPath),$"Single {category} stays open after Create with Undo enabled");
        Wait(dialog.UndoAddition(confirm:false));
        check(!dialog.SingleAdded&&!File.Exists(saved.MetadataPath)&&!File.Exists(saved.AttachmentPath)&&title.Enabled&&title.Text=="Details to complete"&&!undo.Enabled,$"Single {category} undo re-enables the retained details for correction");
        dialog.SelectTab(1);Wait(dialog.BulkBrowser.NavigationTask);dialog.CheckVisible();
        using(AdditionConfirmation.TestPrompt((_,_)=>false)){Wait(dialog.StartImport());}
        check(!dialog.AnyImported&&dialog.BulkSession.Entries.All(d=>!d.Imported),$"Declining bulk {category} confirmation adds nothing");
        Wait(dialog.StartImport());check(undo.Enabled&&dialog.BulkSession.Entries.Count(d=>d.Imported)==2,$"Bulk {category} addition enables one batch undo");
        Wait(dialog.UndoAddition(confirm:false));
        check(dialog.BulkSession.Entries.All(d=>!d.Imported&&d.Checked)&&!undo.Enabled,$"Bulk {category} undo restores queued drafts and checkboxes");
        dialog.SelectTab(2);dialog.DropQueue.QueueFiles([file]);
        using(AdditionConfirmation.TestPrompt((_,_)=>false)){Wait(dialog.StartImport());}
        check(!dialog.DropQueue.AnyImported,$"Declining dropped {category} confirmation creates no records");
        Wait(dialog.StartImport());Wait(dialog.UndoAddition(confirm:false));
        check(dialog.DropQueue.Session.Entries.All(d=>!d.Imported&&d.Checked)&&File.Exists(file),$"Dropped {category} additions undo and retain their source queue");
        dialog.SelectTab(1);Wait(dialog.StartImport());
        if(category=="documents"){using var bitmap=new Bitmap(dialog.Width,dialog.Height);dialog.DrawToBitmap(bitmap,new Rectangle(0,0,dialog.Width,dialog.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"addition-undo-preview.png"));}
        dialog.Close();
        using var next=new NewDocumentDialog(root,cache,category,sources);Show(next);Wait(next.SingleBrowser.NavigationTask);
        check(!All(next).OfType<Button>().Single(button=>button.AccessibleName=="Undo addition").Enabled,$"Closing {category} addition clears its undo history; reopening starts empty");next.Close();
    }
    static void CheckRecording(string root,string source,Action<bool,string> check)
    {
        using var library=new Library(root);using var dialog=new RecordEditor(new Record{Title="Recording fixture"},true,source);
        dialog.EnableAdditionUndo(library,false);Show(dialog);
        using(AdditionConfirmation.TestPrompt((_,_)=>false)){dialog.ExecuteShortcut(Keys.Control|Keys.S);Wait(dialog.AdditionTask);}
        check(!dialog.LibraryChanged,"Declining recording metadata confirmation adds nothing");
        dialog.ExecuteShortcut(Keys.Control|Keys.S);Wait(dialog.AdditionTask);
        var undo=All(dialog).OfType<Button>().Single(button=>button.AccessibleName=="Undo addition");
        check(dialog.Visible&&dialog.LibraryChanged&&undo.Enabled,"Recording metadata stays open after saving with Undo enabled");
        Wait(dialog.UndoAddition(confirm:false));
        check(!undo.Enabled&&All(dialog).OfType<TextBox>().Single(box=>box.Name=="Title").Enabled&&File.Exists(source),"Recording undo re-enables details and retains its temporary/source audio for another Create");
        dialog.ExecuteShortcut(Keys.Control|Keys.S);Wait(dialog.AdditionTask);check(undo.Enabled,"A recording can be created again after correcting an undone addition");dialog.Close();
    }
}
