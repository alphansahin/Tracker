using System.Diagnostics;

namespace Tracker;

internal static class DocumentImportTests
{
    sealed class InlineProgress(Action<string> action):IProgress<string>{public void Report(string value)=>action(value);}
    static void Wait(Task task)
    {
        var watch=Stopwatch.StartNew();while(!task.IsCompleted&&watch.ElapsedMilliseconds<30000){Application.DoEvents();Thread.Sleep(5);}
        if(!task.IsCompleted)throw new TimeoutException("Document import UI did not finish.");task.GetAwaiter().GetResult();Application.DoEvents();
    }
    public static void Run(string scratch,string report,Action<bool,string> check)
    {
        string source=Path.Combine(scratch,"import-source");Directory.CreateDirectory(source);
        string first=Path.Combine(source,"first.pdf"),second=Path.Combine(source,"second.pdf"),notes=Path.Combine(source,"notes.txt");
        File.Copy(Path.Combine(scratch,"autofill.pdf"),first);File.Copy(Path.Combine(scratch,"fallback.pdf"),second);File.WriteAllText(notes,"Notes");
        File.WriteAllText(Path.Combine(source,"first.pdf.tracker.json"),"{}");File.WriteAllText(Path.Combine(source,"ignored.tracker.json.bak"),"fixture");
        string firstHash=JsonIO.Hash(first),secondHash=JsonIO.Hash(second);
        var session=new DocumentImportSession("documents");var a=session.Get(first);var b=session.Get(second);var uncheckedDraft=session.Get(notes);
        check(ReferenceEquals(a,session.Get(first)),"Bulk queue keeps one persistent draft per source path");
        a.Checked=b.Checked=true;a.Value.Author="Manual author";a.EditedFields.Add("Author");
        string fixedDate=a.Value.Date;DocumentImportSession.ApplyShared([a],new Record{Date="20000101"},["Date"]);check(a.Value.Date==fixedDate&&!DocumentImportSession.SharedFields.Contains("Date"),"Bulk editing excludes the immutable folder date");
        DocumentImportSession.Autofill(session.Entries,CancellationToken.None);
        check(a.Value.Author=="Manual author"&&a.Value.Details.Contains("PAGE 4")&&b.Value.Title=="Neural Radio Communications"&&uncheckedDraft.Value.Details=="","Bulk autofill reads checked PDFs only and preserves manual metadata");
        string bTitle=b.Value.Title;DocumentImportSession.ApplyShared(session.Entries.Where(d=>d.Checked),new Record{Source="Shared source",Venue="Shared venue"},["Source","Venue"]);
        check(a.Value.Source=="Shared source"&&b.Value.Venue=="Shared venue"&&b.Value.Title==bTitle&&uncheckedDraft.Value.Source!="Shared source","Apply fields changes only chosen fields on checked drafts");
        DocumentImportSession.Autofill([a],CancellationToken.None);check(a.Value.Venue=="Shared venue","Bulk autofill preserves explicitly applied common fields");
        a.Value.Title=b.Value.Title="Collision paper";a.Value.Author=b.Value.Author="Author";a.Value.Year=b.Value.Year="2025";
        string root=LibraryLocation.CreateNew(scratch,"Bulk library");string cache=Path.Combine(root,Library.IndexFilename);
        int added=DocumentImportSession.Import(session.Entries,root,cache,CancellationToken.None);
        using(var library=new Library(root))
        {
            check(added==2&&a.Imported&&b.Imported&&!a.Checked&&!b.Checked&&library.Counts().GetValueOrDefault("documents")==2,"Bulk import copies checked files, indexes them and unchecks completed entries");
            check(library.Search("documents").All(record=>record.AddedVia=="Bulk"),"Bulk imports save and display the Bulk addition method in indexed results");
            var imported=library.Search("documents","Collision paper");check(imported.Count==2&&imported.Select(r=>r.Attachment).Distinct().Count()==2&&imported.Any(r=>r.Attachment.Contains("(2)")),"Bulk import safely handles matching document filenames with numeric suffixes");
            check(library.Search("documents","PAGE 4").Count==2&&imported.All(r=>Path.GetFileName(Path.GetDirectoryName(r.AttachmentPath))==r.Date),"Bulk imports preserve first-four-page text, indexed search and date folders");
        }
        a.Checked=b.Checked=true;check(DocumentImportSession.Import(session.Entries,root,cache,CancellationToken.None)==0,"Retrying a batch skips files already imported in this session");
        var invalid=session.Get(Path.Combine(source,"missing.pdf"));invalid.Checked=true;uncheckedDraft.Checked=true;uncheckedDraft.Value.Score="999";
        check(DocumentImportSession.Import(session.Entries,root,cache,CancellationToken.None)==0&&invalid.Status.Contains("missing")&&uncheckedDraft.Status.Contains("Score"),"Missing sources and invalid metadata report per-file failures without adding bad records");
        uncheckedDraft.Value.Score="90";check(DocumentImportSession.Import([uncheckedDraft],root,cache,CancellationToken.None)==1,"Corrected drafts can be retried without repeating completed imports");
        string cancelledRoot=LibraryLocation.CreateNew(scratch,"Cancelled bulk library");var cancellationSession=new DocumentImportSession("documents");cancellationSession.Get(first).Checked=cancellationSession.Get(second).Checked=true;
        using(var cancellation=new CancellationTokenSource())
        {
            bool cancelled=false;try{DocumentImportSession.Import(cancellationSession.Entries,cancelledRoot,Path.Combine(cancelledRoot,Library.IndexFilename),cancellation.Token,new InlineProgress(_=>cancellation.Cancel()));}catch(OperationCanceledException){cancelled=true;}
            using var library=new Library(cancelledRoot);check(cancelled&&cancellationSession.Entries.Count(d=>d.Imported)==1&&library.Counts()["documents"]==1,"Stopping a batch retains and indexes completed files while leaving remaining files queued");
        }
        check(JsonIO.Hash(first)==firstHash&&JsonIO.Hash(second)==secondHash,"Bulk operations leave source PDFs unchanged");
        string accessRoot=LibraryLocation.CreateNew(scratch,"Inaccessible batch sources");var accessSession=new DocumentImportSession("documents");
        var blocked=accessSession.Get(first);var accessible=accessSession.Get(second);blocked.Checked=accessible.Checked=true;
        using(var held=new FileStream(first,FileMode.Open,FileAccess.Read,FileShare.None))
        {
            int accessAdded=DocumentImportSession.Import(accessSession.Entries,accessRoot,Path.Combine(accessRoot,Library.IndexFilename),CancellationToken.None);
            using var inspected=new Library(accessRoot);
            check(accessAdded==1&&!blocked.Imported&&blocked.Checked&&blocked.Status.StartsWith("Not added:")&&accessible.Imported&&inspected.Search("documents").Count==1,"Create checked skips an inaccessible source, reports it per file, and continues importing accessible sources");
            check(Directory.GetFiles(Path.Combine(accessRoot,"documents"),"*",SearchOption.AllDirectories).Length==2,"An inaccessible checked source creates neither a JSON record nor an empty attachment");
        }
        check(DocumentImportSession.Import([blocked],accessRoot,Path.Combine(accessRoot,Library.IndexFilename),CancellationToken.None)==1&&blocked.Imported,"A skipped inaccessible source can be retried once its lock is released");
        string uiRoot=LibraryLocation.CreateNew(scratch,"Bulk UI library");
        using(var dialog=new NewDocumentDialog(uiRoot,Path.Combine(uiRoot,Library.IndexFilename),initialFolder:source))
        {
            dialog.ShowInTaskbar=false;dialog.StartPosition=FormStartPosition.Manual;dialog.Location=new(-20000,-20000);dialog.Show();Wait(dialog.SingleBrowser.NavigationTask);
            check(dialog.SingleBrowser.CurrentFolder==source&&dialog.SingleBrowser.VisibleFileCount==3,"New document opens an embedded folder/file browser and hides Tracker companions");
            IEnumerable<Control> All(Control parent)=>parent.Controls.Cast<Control>().SelectMany(c=>new[]{c}.Concat(All(c)));
            check(!All(dialog).OfType<Button>().Any(button=>button.Visible&&button.AccessibleName=="Browse…"),"New document navigation requires no Browse button or file-picker prompt");
            dialog.SingleBrowser.Navigate(Path.Combine(source,"unavailable-folder"));Wait(dialog.SingleBrowser.NavigationTask);
            check(dialog.SingleBrowser.CurrentFolder==source&&dialog.SingleBrowser.VisibleFileCount==3,"Unavailable source folders retain the previous file list and location");
            dialog.SingleBrowser.SelectFile(first);Application.DoEvents();
            var title=All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title");title.Text="My single draft";
            dialog.SingleBrowser.SelectFile(second);Application.DoEvents();dialog.SingleBrowser.SelectFile(first);Application.DoEvents();
            check(All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text=="My single draft","Single-document metadata is retained when changing file selections");
            using(var bitmap=new Bitmap(dialog.Width,dialog.Height)){dialog.DrawToBitmap(bitmap,new Rectangle(0,0,dialog.Width,dialog.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"new-document-preview.png"));}
            dialog.SelectTab(1);Wait(dialog.BulkBrowser.NavigationTask);dialog.CheckVisible();dialog.BulkBrowser.SelectFile(first);Application.DoEvents();
            check(dialog.BulkBrowser.VisibleFileCount==2&&dialog.BulkSession.Entries.Count(d=>d.Checked)==2,"Bulk tab shares the source folder, defaults to PDFs and checks displayed files");
            All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text="My bulk title";
            dialog.BulkBrowser.SelectFile(second);Application.DoEvents();dialog.BulkBrowser.SelectFile(first);Application.DoEvents();
            check(All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text=="My bulk title","Bulk metadata edits are retained when changing file selections");
            Wait(dialog.StartAutofill());
            check(dialog.BulkSession.Entries.Where(d=>d.Checked).All(d=>d.Value.Details.Contains("PAGE 4"))&&dialog.BulkSession.Get(first).Value.Title=="My bulk title","Bulk autofill operates asynchronously and preserves manual per-file edits through the new-document window");
            using(var bitmap=new Bitmap(dialog.Width,dialog.Height)){dialog.DrawToBitmap(bitmap,new Rectangle(0,0,dialog.Width,dialog.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"bulk-import-preview.png"));}
            Wait(dialog.StartImport());check(dialog.AnyImported&&dialog.BulkSession.Entries.Count(d=>d.Imported)==2,"Create checked imports selected PDFs through the bulk window");
            dialog.Close();
        }
        using(var dialog=new NewDocumentDialog(uiRoot,Path.Combine(uiRoot,Library.IndexFilename),initialFolder:source))
        {
            dialog.ShowInTaskbar=false;dialog.StartPosition=FormStartPosition.Manual;dialog.Location=new(-20000,-20000);dialog.Show();Wait(dialog.SingleBrowser.NavigationTask);dialog.SingleBrowser.SelectFile(first);Application.DoEvents();
            IEnumerable<Control> All(Control parent)=>parent.Controls.Cast<Control>().SelectMany(c=>new[]{c}.Concat(All(c)));
            var title=All(dialog).OfType<TextBox>().Single(c=>c.Visible&&c.Name=="Title");title.Text="Single retry draft";
            var create=All(dialog).OfType<Button>().Single(c=>c.Visible&&c.AccessibleName=="Create");
            using(var locked=new FileStream(first,FileMode.Open,FileAccess.Read,FileShare.None)){create.PerformClick();Wait(dialog.BatchTask);}
            check(!dialog.SingleAdded&&dialog.DialogResult==DialogResult.None&&title.Text=="Single retry draft"&&create.Enabled,"Single-document save failures keep the entry window and edited fields available for retry");
            create.PerformClick();Wait(dialog.BatchTask);check(dialog.SingleAdded&&dialog.DialogResult==DialogResult.None&&dialog.Visible,"A failed single addition retries successfully and stays open for Undo");
            using var library=new Library(uiRoot);check(library.Search("documents","Single retry draft").Single().AddedVia=="Single","Single additions persist their method and update the index before closing");
        }
    }
}
