using System.Diagnostics;

namespace Tracker;

public sealed partial class MainForm
{
    internal void VerifyResultColumnWidths(string scratch,Action<bool,string> check)
    {
        string root=LibraryLocation.CreateNew(scratch,"Column widths library");
        previewMode=true;timer.Stop();library=new Library(root);library.Add(new Record{Title="Width fixture"},null,"fixture");
        map=FolderMap.Load(root);mapHash=JsonIO.Hash(FolderMap.FilePath(root));BuildTree();RunSearch();
        ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;Location=new(-20000,-20000);Show();Application.DoEvents();timer.Stop();
        for(int i=0;i<grid.Columns.Count;i++)grid.Columns[i].Width=40+i*37;
        grid.Columns["Title"]!.DisplayIndex=1;
        var wanted=grid.Columns.Cast<DataGridViewColumn>().ToDictionary(column=>column.Name,column=>column.Width);
        // A resize must persist without needing a tab switch, reordering or exit.
        Application.DoEvents();grid.Columns["Title"]!.Width=612;wanted["Title"]=612;
        string path=LibraryViewState.FilePath(root);string before=File.ReadAllText(path);
        for(int i=0;i<20;i++)grid.Columns["Title"]!.Width=613+i;
        wanted["Title"]=632;
        check(File.ReadAllText(path)==before,"Rapid column-width changes wait for the debounce instead of rewriting synced preferences for each pixel");
        var wait=Stopwatch.StartNew();while(wait.ElapsedMilliseconds<700){Application.DoEvents();Thread.Sleep(5);}
        var saved=LibraryViewState.Load(root);
        check(saved.ColumnWidths["documents"].OrderBy(pair=>pair.Key).SequenceEqual(wanted.OrderBy(pair=>pair.Key)),"Every resized column saves automatically by stable column name after resizing settles");
        check(saved.ColumnOrders["documents"][1]=="Title","Saving widths preserves the personalized column order");
        tabs.SelectedIndex=1;
        check(grid.Columns["Title"]!.Width==DefaultResultColumnWidths["Title"],"A new category does not inherit another category's custom widths");
        grid.Columns["Title"]!.Width=287;tabs.SelectedIndex=2;grid.Columns["Title"]!.Width=423;tabs.SelectedIndex=0;
        check(grid.Columns.Cast<DataGridViewColumn>().All(column=>column.Width==wanted[column.Name]),"Switching Documents, Chronicles and Cabinets retains every Documents width");
        SaveViewState();saved=LibraryViewState.Load(root);
        check(saved.ColumnWidths["chronicles"]["Title"]==287&&saved.ColumnWidths["cabinets"]["Title"]==423,"Each category persists an independent column-width layout");
        using(var reopened=new MainForm(null))
        {
            reopened.previewMode=true;reopened.timer.Stop();reopened.library=new Library(root);reopened.map=FolderMap.Load(root);reopened.BuildTree();reopened.ApplyViewState(LibraryViewState.Load(root));
            check(reopened.grid.Columns.Cast<DataGridViewColumn>().All(column=>column.Width==wanted[column.Name]),"A fresh Tracker window restores all Documents widths from the library JSON");
            reopened.ShowInTaskbar=false;reopened.StartPosition=FormStartPosition.Manual;reopened.Location=new(-20000,-20000);reopened.Show();Application.DoEvents();reopened.timer.Stop();
            reopened.tabs.SelectedIndex=2;check(reopened.grid.Columns["Title"]!.Width==423,$"A lazily created category restores its saved widths on first opening: category={reopened.Category}, width={reopened.grid.Columns["Title"]!.Width}");
            reopened.SaveViewState();check(LibraryViewState.Load(root).ColumnWidths["chronicles"]["Title"]==287,"Saving preserves widths for a category not yet opened in this window");
            reopened.library.Dispose();reopened.mapDirty=false;reopened.Hide();
        }
        ApplyViewState(new());
        check(resultGrids.Values.All(view=>view.Columns.Cast<DataGridViewColumn>().All(column=>column.Width==DefaultResultColumnWidths[column.Name])),"Older preferences or a different library without saved widths reset all grids to defaults");
        RestoreResultColumnWidths(new(){["documents"]=new(){["Title"]=-1,["Author"]=int.MaxValue,["Venue"]=231,["Unknown"]=123},["unknown category"]=new(){["Title"]=600}});
        check(grid.Columns["Title"]!.Width==380&&grid.Columns["Author"]!.Width==170&&grid.Columns["Venue"]!.Width==231,"Invalid and unknown saved widths are ignored while valid preferences are restored");
        grid.Columns["Title"]!.Width=579;SaveViewState();
        check(LibraryViewState.Load(root).ColumnWidths["documents"]["Title"]==579,"Saving on close or library switch captures the final width before the debounce fires");
        RestoreResultColumnWidths(null);mapDirty=false;Hide();
    }
}
