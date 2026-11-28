using System.Diagnostics;

namespace Tracker;

internal static class DroppedDocumentsTests
{
    static void Wait(Task task){var watch=Stopwatch.StartNew();while(!task.IsCompleted&&watch.ElapsedMilliseconds<30000){Application.DoEvents();Thread.Sleep(5);}if(!task.IsCompleted)throw new TimeoutException("Dropped-document batch did not finish.");task.GetAwaiter().GetResult();Application.DoEvents();}
    static IEnumerable<Control> All(Control parent)=>parent.Controls.Cast<Control>().SelectMany(control=>new[]{control}.Concat(All(control)));
    public static void Run(string scratch,string report,Action<bool,string> check)
    {
        string firstFolder=Path.Combine(scratch,"drop-one"),secondFolder=Path.Combine(scratch,"drop-two");Directory.CreateDirectory(firstFolder);Directory.CreateDirectory(secondFolder);
        string first=Path.Combine(firstFolder,"same-name.txt"),second=Path.Combine(secondFolder,"same-name.txt"),companion=first+".tracker.json",missing=Path.Combine(firstFolder,"missing.pdf");
        File.WriteAllText(first,"First dropped document content");File.WriteAllText(second,"Second dropped document content");File.WriteAllText(companion,"{}");string firstHash=JsonIO.Hash(first),secondHash=JsonIO.Hash(second);
        check(DroppedDocumentsPanel.AcceptedFiles([first,second,first,firstFolder,companion,missing]).SequenceEqual(new[]{first,second}),"Dropped paths deduplicate full paths, retain matching names from different directories, and exclude folders/metadata/missing files");
        string root=LibraryLocation.CreateNew(scratch,"Dropped document library"),cache=Path.Combine(root,Library.IndexFilename);
        using(var dialog=new NewDocumentDialog(root,cache,droppedFiles:[first,first]))
        {
            dialog.ShowInTaskbar=false;dialog.StartPosition=FormStartPosition.Manual;dialog.Location=new(-20000,-20000);dialog.Show();Application.DoEvents();
            dialog.DropQueue.QueueFiles([first,second]);
            check(dialog.DropQueue.DisplayedSources.SequenceEqual(new[]{first,second})&&dialog.DropQueue.Session.Entries.Count(d=>d.Checked)==2,"Drag-and-drop tab shows and checks only the supplied files across directories");
            check(dialog.SelectedTab==2&&All(dialog).OfType<TabControl>().Single().TabCount==3&&!All(dialog.DropQueue).OfType<TreeView>().Any()&&All(dialog.DropQueue).OfType<ComboBox>().Single(box=>box.Items.Contains("documents")).Enabled==false,"New document exposes three tabs; the drag-and-drop tab has a file queue and locks category to Documents");
            using(var library=new Library(root))check(library.Counts().Values.Sum()==0&&!Directory.GetFiles(Path.Combine(root,"documents"),"*",SearchOption.AllDirectories).Any(),"Opening the dropped-file review does not copy files or create library records");
            dialog.DropQueue.SelectSource(first);All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text="Reviewed first document";
            dialog.DropQueue.SelectSource(second);dialog.DropQueue.SelectSource(first);
            check(All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text=="Reviewed first document","Dropped-file metadata drafts survive switching between different source directories");
            dialog.ExecuteShortcut(Keys.Alt|Keys.D1);check(dialog.SelectedTab==0,"Alt+1 returns from the dropped-file queue to single-document addition");
            All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text="Separate single draft";
            dialog.ExecuteShortcut(Keys.Alt|Keys.D2);Wait(dialog.BulkBrowser.NavigationTask);check(dialog.SelectedTab==1,"Alt+2 opens the folder-based bulk tab independently of the dropped queue");
            dialog.ExecuteShortcut(Keys.Alt|Keys.D3);check(dialog.SelectedTab==2&&All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text=="Reviewed first document"&&dialog.DropQueue.Session.Entries.Count(d=>d.Checked)==2,"Alt+3 restores dropped-file edits and checks after visiting both other tabs");
            dialog.SelectTab(0);check(All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text=="Separate single draft","Single-document edits survive a round trip through Drag and drop");dialog.SelectTab(2);
            check(!All(dialog.DropQueue).OfType<RecordFields>().Single().ExecuteShortcut(Keys.Escape),"Embedded queue editors leave Escape available to the New document window");
            var autofill=dialog.StartAutofill();dialog.SelectTab(0);check(dialog.SelectedTab==2&&dialog.DropQueue.IsRunning,"Tab switching is blocked during a dropped-file batch");
            dialog.Close();check(!dialog.IsDisposed&&dialog.Visible,"Closing during a dropped-file batch requests stop and keeps New document open until the batch finishes");Wait(autofill);Wait(dialog.StartAutofill());check(dialog.DropQueue.Session.Get(first).Value.Title=="Reviewed first document"&&dialog.DropQueue.Session.Get(first).Value.Details.Contains("First dropped")&&dialog.DropQueue.Session.Get(second).Value.Details.Contains("Second dropped"),"Dropped-file autofill processes each selected source and preserves manual metadata");
            using(var bitmap=new Bitmap(dialog.Width,dialog.Height)){dialog.DrawToBitmap(bitmap,new Rectangle(0,0,dialog.Width,dialog.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"dropped-documents-preview.png"));}
            dialog.DropQueue.Session.Get(second).Checked=false;Wait(dialog.StartImport());check(dialog.AnyImported&&dialog.DropQueue.Session.Get(first).Imported&&!dialog.DropQueue.Session.Get(second).Imported,"Create checked imports only checked dropped files");
            dialog.DropQueue.SetChecked(true);Wait(dialog.StartImport());check(dialog.DropQueue.Session.Entries.All(d=>d.Imported)&&dialog.DropQueue.Session.Entries.All(d=>!d.Checked),"A subsequent dropped-file batch imports remaining files without readding completed entries");
            using(var library=new Library(root)){var records=library.Search("documents");check(records.Count==2&&records.All(record=>record.AddedVia=="Bulk"&&record.Date==DateTime.Today.ToString("yyyyMMdd")&&Path.GetFileName(Path.GetDirectoryName(record.AttachmentPath))==record.Date)&&records.Select(record=>File.ReadAllText(record.AttachmentPath)).Distinct().Count()==2,"Dropped files become separate Bulk documents in automatic date folders with both original contents intact");}
            check(All(dialog).OfType<Button>().Where(button=>button.Visible).All(button=>!string.IsNullOrWhiteSpace(button.AccessibleDescription)),"Dropped-file action buttons expose shortcuts and explanatory hover hints");dialog.Close();
        }
        string doomed=Path.Combine(secondFolder,"removed.txt");File.WriteAllText(doomed,"Unavailable after drop");
        using(var dialog=new NewDocumentDialog(root,cache,droppedFiles:[doomed]))
        {
            dialog.ShowInTaskbar=false;dialog.StartPosition=FormStartPosition.Manual;dialog.Location=new(-20000,-20000);dialog.Show();Application.DoEvents();File.Delete(doomed);Wait(dialog.StartImport());
            check(!dialog.AnyImported&&dialog.DropQueue.Session.Entries.Single().Checked&&dialog.DropQueue.Session.Entries.Single().Status.StartsWith("Not added:"),"Sources removed after dropping remain queued with an actionable failure status");dialog.Close();
        }
        using(var dialog=new NewDocumentDialog(root,cache,droppedFiles:[first])){dialog.ShowInTaskbar=false;dialog.StartPosition=FormStartPosition.Manual;dialog.Location=new(-20000,-20000);dialog.Show();Application.DoEvents();dialog.Close();}
        using(var library=new Library(root))check(library.Search("documents").Count==2,"Closing dropped-file review without Create checked leaves the library unchanged");
        using(var dialog=new NewDocumentDialog(root,cache,initialFolder:firstFolder))
        {
            dialog.ShowInTaskbar=false;dialog.StartPosition=FormStartPosition.Manual;dialog.Location=new(-20000,-20000);dialog.Show();Wait(dialog.SingleBrowser.NavigationTask);
            check(dialog.SelectedTab==0&&dialog.DropQueue.DisplayedSources.Length==0,"Normal New document still opens Single document with an empty third-tab queue");
            dialog.ExecuteShortcut(Keys.Alt|Keys.D3);dialog.DropQueue.QueueFiles([second]);check(dialog.SelectedTab==2&&dialog.DropQueue.DisplayedSources.SequenceEqual(new[]{second}),"The third tab accepts files without first dropping onto the main list");dialog.Close();
        }
        check(JsonIO.Hash(first)==firstHash&&JsonIO.Hash(second)==secondHash,"Dropped-file review, autofill and import leave all source files unchanged");
    }
}

