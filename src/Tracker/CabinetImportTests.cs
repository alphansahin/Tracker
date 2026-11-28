using System.Diagnostics;

namespace Tracker;

internal static class CabinetImportTests
{
    static IEnumerable<Control> All(Control parent)=>parent.Controls.Cast<Control>().SelectMany(control=>new[]{control}.Concat(All(control)));
    static void Wait(Task task){var watch=Stopwatch.StartNew();while(!task.IsCompleted&&watch.ElapsedMilliseconds<30000){Application.DoEvents();Thread.Sleep(5);}if(!task.IsCompleted)throw new TimeoutException("Cabinet import did not finish.");task.GetAwaiter().GetResult();Application.DoEvents();}
    static void Show(Form dialog){dialog.ShowInTaskbar=false;dialog.StartPosition=FormStartPosition.Manual;dialog.Location=new(-20000,-20000);dialog.Show();Application.DoEvents();}
    public static void Run(string scratch,string report,Action<bool,string> check)
    {
        string source=Path.Combine(scratch,"cabinet-source"),other=Path.Combine(scratch,"other-cabinet-source");Directory.CreateDirectory(source);Directory.CreateDirectory(other);
        string first=Path.Combine(source,"same.txt"),second=Path.Combine(source,"cabinet.md"),third=Path.Combine(other,"same.txt");
        File.WriteAllText(first,"First cabinet content");File.WriteAllText(second,"Second cabinet content");File.WriteAllText(third,"Cabinet from another folder");File.WriteAllText(first+".tracker.json","{}");
        var hashes=new[]{first,second,third}.ToDictionary(file=>file,JsonIO.Hash);
        string root=LibraryLocation.CreateNew(scratch,"Cabinet import library"),cache=Path.Combine(root,Library.IndexFilename);
        using(var dialog=new NewDocumentDialog(root,cache,"cabinets",source))
        {
            Show(dialog);Wait(dialog.SingleBrowser.NavigationTask);
            var tabs=All(dialog).OfType<TabControl>().Single();
            check(dialog.Text=="New cabinet"&&tabs.TabPages.Cast<TabPage>().Select(page=>page.Text).SequenceEqual(new[]{"Single cabinet","Bulk import","Drag and drop"}),"New cabinet offers Single cabinet, Bulk import and Drag and drop tabs");
            dialog.SingleBrowser.SelectFile(first);Application.DoEvents();
            var category=All(dialog).OfType<ComboBox>().Single(box=>box.Visible&&box.Items.Contains("cabinets"));
            check(!category.Enabled&&(string?)category.SelectedItem=="cabinets","Single cabinet metadata is locked to Cabinets");
            All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text="Single cabinet fixture";
            All(dialog).OfType<Button>().Single(button=>button.Visible&&button.AccessibleName=="Create").PerformClick();Wait(dialog.BatchTask);
            check(dialog.SingleAdded&&dialog.SelectedRecord?.Category=="cabinets"&&dialog.SelectedRecord.AddedVia=="Single","Single cabinet saves as a Single cabinet through the shared import window");
        }
        using(var dialog=new NewDocumentDialog(root,cache,"cabinets",source))
        {
            Show(dialog);Wait(dialog.SingleBrowser.NavigationTask);dialog.ExecuteShortcut(Keys.Alt|Keys.D2);Wait(dialog.BulkBrowser.NavigationTask);
            check(dialog.SelectedTab==1&&dialog.BulkBrowser.VisibleFileCount==2,"Cabinet bulk import defaults to all attachment types and excludes metadata companions");
            dialog.CheckVisible();dialog.BulkBrowser.SelectFile(second);Application.DoEvents();
            check(!All(dialog).OfType<ComboBox>().Single(box=>box.Visible&&box.Items.Contains("cabinets")).Enabled&&dialog.BulkSession.Entries.All(draft=>draft.Value.Category=="cabinets"),"Cabinet bulk drafts retain Cabinets and cannot change their category");
            All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text="Bulk cabinet fixture";
            dialog.ExecuteShortcut(Keys.Alt|Keys.D3);dialog.ExecuteShortcut(Keys.Alt|Keys.D2);
            check(All(dialog).OfType<TextBox>().Single(box=>box.Visible&&box.Name=="Title").Text=="Bulk cabinet fixture"&&dialog.BulkSession.Entries.Count(draft=>draft.Checked)==2,"Cabinet tab switching preserves bulk edits and checked files");
            Wait(dialog.StartImport());check(dialog.AnyImported&&dialog.BulkSession.Entries.Count(draft=>draft.Imported)==2,"Cabinet bulk import creates the checked cabinet attachments");dialog.Close();
        }
        using(var dialog=new NewDocumentDialog(root,cache,"cabinets",source,droppedFiles:[first,third,first]))
        {
            Show(dialog);
            check(dialog.SelectedTab==2&&dialog.DropQueue.DisplayedSources.SequenceEqual(new[]{first,third})&&dialog.DropQueue.Session.Entries.All(draft=>draft.Value.Category=="cabinets"),"Cabinet dropped-file tab queues distinct source paths from different folders as Cabinets");
            Wait(dialog.StartAutofill());check(dialog.DropQueue.Session.Entries.All(draft=>draft.Value.Details.Contains("cabinet",StringComparison.OrdinalIgnoreCase)),"Cabinet dropped-file autofill reads each checked attachment");
            using(var bitmap=new Bitmap(dialog.Width,dialog.Height)){dialog.DrawToBitmap(bitmap,new Rectangle(0,0,dialog.Width,dialog.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"cabinet-import-preview.png"));}
            Wait(dialog.StartImport());check(dialog.AnyImported&&dialog.DropQueue.Session.Entries.Count(draft=>draft.Imported)==2,"Cabinet dropped-file import completes through Create checked");dialog.Close();
        }
        using(var library=new Library(root))
        {
            var records=library.Search("cabinets");
            check(records.Count==5&&library.Search("documents").Count==0&&library.Search("chronicles").Count==0,"Single, bulk and dropped cabinet imports never create Documents or Chronicles");
            check(records.Count(record=>record.AddedVia=="Single")==1&&records.Count(record=>record.AddedVia=="Bulk")==4&&records.All(record=>Path.GetDirectoryName(record.AttachmentPath)==Path.Combine(root,"cabinets",DateTime.Today.ToString("yyyyMMdd")))&&records.Select(record=>record.AttachmentPath).Distinct().Count()==5,"Cabinet imports preserve addition methods and use unique files under cabinets/YYYYMMDD");
            check(library.Search("cabinets","Bulk cabinet fixture").Count==1&&records.Any(record=>File.ReadAllText(record.AttachmentPath)=="Cabinet from another folder"),"Imported cabinet metadata is indexed and cross-directory contents are retained");
        }
        check(hashes.All(pair=>JsonIO.Hash(pair.Key)==pair.Value),"All cabinet source files remain unchanged");
    }
}
