using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace Tracker;

// Developer-only documentation harness. It renders real controls with synthetic data.
internal static class ManualScreenshots
{
    internal static string Images="",Work="",Root="",Sources="",App="";
    [STAThread] static int Main(string[] args)
    {
        string repo=Path.GetFullPath(args[0]);Images=Path.Combine(repo,"docs","images");
        Work=Path.Combine(Path.GetTempPath(),"TrackerV3-manual-"+Guid.NewGuid().ToString("N"));Root=Path.Combine(Work,"library");Sources=Path.Combine(Work,"import-sources");App=Path.Combine(Work,"application");
        try
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);ApplicationConfiguration.Initialize();
            Copy(Path.Combine(repo,"examples","library"),Root);Copy(Path.Combine(repo,"examples","import-sources"),Sources);Directory.CreateDirectory(App);
            LibraryLocation.SaveUserName(App,"Demo User");
            using(var main=new MainForm(null))main.RenderManual(Root,Images);
            using(var form=new NewLibraryDialog(Work)){Show(form);Save(form,"03-new-library.png");form.Close();}
            using(var settings=new SettingsDialog(App,Root))
            {
                Show(settings);var tabs=All(settings).OfType<TabControl>().Single();
                for(int i=0;i<4;i++){tabs.SelectedIndex=i;Pump(1200);Save(settings,$"settings-{i}.png");}settings.Close();
            }
            using(var edit=new RecordEditor(new Record{Title="Reliable Wireless Networks",Author="Alex Morgan",Year="2026",Venue="Demo Research Notes",Source="Internet",Details="wireless; network; reliability\r\nRead the introduction; compare the evaluation methods.",Review="3",Score="85",AddedVia="Single"}))
            {Show(edit);Save(edit,"09-edit-details.png");edit.Close();}
            CaptureImport("documents");CaptureImport("cabinets");
            using(var recorder=new Recorder()){Show(recorder);Save(recorder,"18-recording.png");recorder.Close();}
            using(var library=new Library(Root))using(var note=new RecordEditor(new Record{Title="Experiment journal",Author="Demo User",Source="Internet",Year="2026",Category="chronicles",Details="Objective: compare two receiver designs.\r\nFinding: record assumptions alongside measured results."},true,null,true))
            {note.EnableAdditionUndo(library,true);Show(note);Save(note,"19-note-chronicle.png");note.Close();}
            using(var deletion=new DeleteRecordsDialog(2)){Show(deletion);Save(deletion,"21-delete-confirmation.png");deletion.Close();}
            File.WriteAllText(Path.Combine(Images,"capture-log.txt"),"Real Tracker V3 controls rendered with synthetic examples. Display paths normalized to C:\\Tracker. No private library opened.\n");
            return 0;
        }
        catch(Exception ex){File.WriteAllText(Path.Combine(repo,"manual-capture-error.txt"),ex.ToString());return 1;}
        finally
        {
            TrackerTemp.Cleanup(includeCommitted:false);
            string full=Path.GetFullPath(Work),parent=Path.GetFullPath(Path.GetTempPath());
            if(full.StartsWith(parent,StringComparison.OrdinalIgnoreCase)&&Path.GetFileName(full).StartsWith("TrackerV3-manual-"))try{Directory.Delete(full,true);}catch{}
        }
    }
    static void Copy(string source,string destination){Directory.CreateDirectory(destination);foreach(string file in Directory.GetFiles(source))File.Copy(file,Path.Combine(destination,Path.GetFileName(file)));foreach(string folder in Directory.GetDirectories(source))Copy(folder,Path.Combine(destination,Path.GetFileName(folder)));}
    internal static IEnumerable<Control> All(Control parent)=>parent.Controls.Cast<Control>().SelectMany(c=>new[]{c}.Concat(All(c)));
    internal static void Show(Form form){form.StartPosition=FormStartPosition.Manual;form.Location=new(-18000,-18000);form.ShowInTaskbar=false;form.Show();Pump(100);}
    internal static void Pump(int ms=60){var watch=Stopwatch.StartNew();while(watch.ElapsedMilliseconds<ms){Application.DoEvents();Thread.Sleep(5);}}
    internal static void Wait(Task task){var watch=Stopwatch.StartNew();while(!task.IsCompleted&&watch.ElapsedMilliseconds<45000)Pump(10);if(!task.IsCompleted)throw new TimeoutException();task.GetAwaiter().GetResult();Pump();}
    static string PublicText(string text)=>text.Replace(Sources,@"C:\Tracker\import-sources",StringComparison.OrdinalIgnoreCase).Replace(Root,@"C:\Tracker\library",StringComparison.OrdinalIgnoreCase).Replace(App,@"C:\Tracker",StringComparison.OrdinalIgnoreCase).Replace(Work,@"C:\Tracker",StringComparison.OrdinalIgnoreCase).Replace(TrackerTemp.Root,@"%TEMP%\TrackerV3",StringComparison.OrdinalIgnoreCase);
    internal static void Save(Control form,string filename)
    {
        var controls=All(form).Prepend(form).ToArray();var saved=new List<(Control,string)>();var listText=new List<(ListViewItem.ListViewSubItem,string)>();var tools=new List<(ToolStripItem,string)>();
        foreach(var c in controls)
        {
            if(c is not ComboBox&&c.Text.Contains(Work,StringComparison.OrdinalIgnoreCase)||c is TextBox&&c.Text.Contains(TrackerTemp.Root,StringComparison.OrdinalIgnoreCase))
            {string prior=c.Text;saved.Add((c,prior));c.Text=PublicText(prior);}
            if(c is ListView list)foreach(ListViewItem item in list.Items)foreach(ListViewItem.ListViewSubItem sub in item.SubItems){string next=PublicText(sub.Text);if(next!=sub.Text){listText.Add((sub,sub.Text));sub.Text=next;}}
            if(c is ToolStrip strip)foreach(ToolStripItem item in strip.Items){string next=PublicText(item.Text??"");if(next!=item.Text){tools.Add((item,item.Text??""));item.Text=next;}}
        }
        try{form.PerformLayout();Pump();using var bitmap=new Bitmap(form.Width,form.Height);form.DrawToBitmap(bitmap,new Rectangle(0,0,form.Width,form.Height));bitmap.Save(Path.Combine(Images,filename));}
        finally{foreach(var item in tools)item.Item1.Text=item.Item2;foreach(var item in listText)item.Item1.Text=item.Item2;foreach(var item in saved)item.Item1.Text=item.Item2;}
    }
    static void CaptureImport(string category)
    {
        using var confirmation=AdditionConfirmation.TestPrompt((_,_)=>true);
        using var dialog=new NewDocumentDialog(Root,Path.Combine(Root,Library.IndexFilename),category,Sources);
        Show(dialog);Wait(dialog.SingleBrowser.NavigationTask);dialog.SingleBrowser.SelectFile(Path.Combine(Sources,"wireless-demo.pdf"));Pump();
        All(dialog).OfType<TextBox>().Single(c=>c.Visible&&c.Name=="Title").Text="Wireless Design Field Notes";
        string prefix=category=="documents"?"10":"17";Save(dialog,prefix+"-single-"+category+".png");
        var create=All(dialog).OfType<Button>().Single(c=>c.Visible&&c.AccessibleName=="Create");
        if(category=="documents")
        {
            var autofill=All(dialog).OfType<CheckBox>().Single(c=>c.Visible&&c.Name=="Autofill");autofill.Checked=true;
            Pump(2200);Save(dialog,"11-pdf-autofill.png");
            NativeMessage("14-create-confirmation.png",()=>AdditionConfirmation.Confirm(dialog,@"C:\Tracker\library",[new Record{Category="documents"}]));
            create.PerformClick();Wait(dialog.BatchTask);Save(dialog,"15-undo-ready.png");
            Wait(dialog.UndoAddition(confirm:false));Save(dialog,"16-undo-complete.png");
        }
        dialog.SelectTab(1);Wait(dialog.BulkBrowser.NavigationTask);dialog.CheckVisible();dialog.BulkBrowser.SelectFile(Path.Combine(Sources,"wireless-demo.pdf"));Pump();
        Save(dialog,category=="documents"?"12-bulk-import.png":"17b-cabinet-bulk.png");
        if(category=="documents")ManagedModal("Apply fields to checked files","12b-apply-fields.png",()=>typeof(NewDocumentDialog).GetMethod("ApplyCommonFields",System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Instance)!.Invoke(dialog,null));
        dialog.SelectTab(2);dialog.DropQueue.QueueFiles([Path.Combine(Sources,"wireless-demo.pdf"),Path.Combine(Sources,"networks-demo.pdf")]);Pump();Save(dialog,category=="documents"?"13-drag-and-drop.png":"17c-cabinet-drop.png");dialog.Close();
    }
    internal static void ManagedModal(string title,string image,Action open)
    {
        using var timer=new System.Windows.Forms.Timer{Interval=250};timer.Tick+=(_,_)=>{var dialog=Application.OpenForms.Cast<Form>().FirstOrDefault(f=>f.Text==title);if(dialog==null)return;timer.Stop();Save(dialog,image);dialog.Close();};timer.Start();open();timer.Stop();
    }
    delegate bool EnumProc(IntPtr hwnd,IntPtr param);
    [DllImport("user32.dll")]static extern bool EnumThreadWindows(uint id,EnumProc proc,IntPtr param);
    [DllImport("kernel32.dll")]static extern uint GetCurrentThreadId();
    [DllImport("user32.dll",CharSet=CharSet.Unicode)]static extern int GetClassName(IntPtr h,StringBuilder text,int count);
    [DllImport("user32.dll")]static extern bool GetWindowRect(IntPtr h,out RECT rect);
    [DllImport("user32.dll")]static extern bool PrintWindow(IntPtr h,IntPtr dc,uint flags);
    [DllImport("user32.dll")]static extern bool PostMessage(IntPtr h,uint msg,IntPtr w,IntPtr l);
    struct RECT{public int L,T,R,B;}
    static void NativeMessage(string image,Action open)
    {
        using var realPrompt=AdditionConfirmation.TestPrompt((owner,message)=>MessageBox.Show(owner,message,"Confirm addition",MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.Yes);
        using var timer=new System.Windows.Forms.Timer{Interval=250};timer.Tick+=(_,_)=>EnumThreadWindows(GetCurrentThreadId(),(h,_)=>{var name=new StringBuilder(50);GetClassName(h,name,50);if(name.ToString()!="#32770")return true;timer.Stop();GetWindowRect(h,out var rect);using var bitmap=new Bitmap(rect.R-rect.L,rect.B-rect.T);using var g=Graphics.FromImage(bitmap);IntPtr dc=g.GetHdc();try{PrintWindow(h,dc,0);}finally{g.ReleaseHdc(dc);}bitmap.Save(Path.Combine(Images,image));PostMessage(h,0x111,new IntPtr(7),IntPtr.Zero);return false;},IntPtr.Zero);
        timer.Start();open();timer.Stop();
    }
}

public sealed partial class MainForm
{
    internal void RenderManual(string root,string output)
    {
        previewMode=true;library=new Library(root);library.Refresh();map=FolderMap.Load(root);mapHash=JsonIO.Hash(FolderMap.FilePath(root));BuildTree();libraryLocation.Text="Library: "+root;Text="Tracker V3 - Demonstration library";
        Width=1320;Height=820;ManualScreenshots.Show(this);tree.ExpandAll();activeFolder=false;RunSearch();if(rows.Count>0)grid.CurrentCell=grid.Rows[0].Cells[5];
        ManualScreenshots.Save(this,"01-workspace.png");libraryMenu.ShowDropDown();ManualScreenshots.Pump();ManualScreenshots.Save(libraryMenu.DropDown,"02-library-menu.png");libraryMenu.HideDropDown();
        if(tree.Nodes[0].Nodes.Count>0){tree.SelectedNode=tree.Nodes[0].Nodes[0];SetActiveFolder(true);}ManualScreenshots.Save(this,"04-active-folder.png");
        search.Text="wireless, network; MIMO";RunSearch();ManualScreenshots.Save(this,"05-content-filter.png");ShowAllContents();
        treeFilter.Text="wireless";ManualScreenshots.Pump(600);ManualScreenshots.Save(this,"06-tree-filter.png");ClearTreeFilter();SetTreeExpansion(false);ManualScreenshots.Save(this,"07-collapse-tree.png");SetTreeExpansion(false);tree.ExpandAll();
        tabs.SelectedIndex=1;ManualScreenshots.Save(this,"08-chronicles.png");tabs.SelectedIndex=0;ShowAllContents();
        foreach(var record in rows.Take(2))checks.Add(Key(record));grid.Invalidate();ManualScreenshots.Save(this,"20-checked-records.png");checks.Clear();
        bool captured=false;library.Refresh(message=>{ShowIndexProgress(message);if(!captured&&message.Contains('%')){captured=true;ManualScreenshots.Save(this,"22-indexing-progress.png");}});
        var missing=rows.First();File.Delete(missing.AttachmentPath);library.Refresh();RunSearch();ManualScreenshots.Save(this,"23-issue-highlights.png");
        ManualScreenshots.ManagedModal("Library issues","24-issues.png",ShowIssues);ManualScreenshots.ManagedModal("Tracker help","25-help.png",ShowHelp);
        mapDirty=false;timer.Stop();Hide();
    }
}
