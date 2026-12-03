namespace Tracker;

public sealed partial class MainForm
{
    static readonly string[] DefaultResultColumnOrder=["Checked","Date","Author","Title","Year","Venue","Status","Source","Score","Issue","Extension","AddedVia","Path"];
    readonly Dictionary<string,List<string>> savedColumnOrders=new(StringComparer.Ordinal);
    bool applyingColumnOrder,columnOrderSavePending;
    static List<string> ResultColumnOrder(ResultsGrid view)=>view.Columns.Cast<DataGridViewColumn>().OrderBy(column=>column.DisplayIndex).Select(column=>column.Name).ToList();
    void ApplyResultColumnOrder(ResultsGrid view,IEnumerable<string>? saved)
    {
        var names=view.Columns.Cast<DataGridViewColumn>().Select(column=>column.Name).ToHashSet(StringComparer.Ordinal);
        var order=(saved??[]).Where(name=>name!=null&&names.Contains(name)).Concat(DefaultResultColumnOrder.Where(names.Contains)).Distinct(StringComparer.Ordinal).ToList();
        applyingColumnOrder=true;
        try{for(int i=0;i<order.Count;i++)view.Columns[order[i]]!.DisplayIndex=i;}
        finally{applyingColumnOrder=false;}
    }
    void ScheduleColumnOrderSave(ResultsGrid view)
    {
        if(applyingColumnOrder||restoringView||columnOrderSavePending||library==null||closing||!IsHandleCreated||!view.Visible)return;
        columnOrderSavePending=true;
        BeginInvoke(new Action(()=>
        {
            columnOrderSavePending=false;if(IsDisposed||closing||library==null)return;
            try{SaveViewState();}
            catch(Exception ex)when(ex is IOException or UnauthorizedAccessException){SetResultsStatus("Column order kept in this window, but preferences could not be saved: "+ex.Message);}
        }));
    }
    Dictionary<string,List<string>> CaptureResultColumnOrders()
    {
        var result=savedColumnOrders.ToDictionary(pair=>pair.Key,pair=>pair.Value.ToList(),StringComparer.Ordinal);
        foreach(var pair in resultGrids)result[pair.Key]=ResultColumnOrder(pair.Value);
        return result;
    }
    void RestoreResultColumnOrders(Dictionary<string,List<string>>? saved)
    {
        savedColumnOrders.Clear();
        if(saved!=null)foreach(var pair in saved)if(Library.Categories.Contains(pair.Key)&&pair.Value!=null)savedColumnOrders[pair.Key]=pair.Value;
        foreach(var pair in resultGrids)ApplyResultColumnOrder(pair.Value,savedColumnOrders.GetValueOrDefault(pair.Key));
    }

    internal void VerifyResultColumnOrders(string scratch,Action<bool,string> check)
    {
        string root=LibraryLocation.CreateNew(scratch,"Column personalization library");
        previewMode=true;timer.Stop();library=new Library(root);library.Add(new Record{Title="Columns fixture",Author="Test author"},null,"fixture");
        map=FolderMap.Load(root);mapHash=JsonIO.Hash(FolderMap.FilePath(root));BuildTree();RunSearch();
        ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;Location=new(-20000,-20000);Show();Application.DoEvents();timer.Stop();
        check(grid.AllowUserToOrderColumns&&ResultColumnOrder(grid).SequenceEqual(DefaultResultColumnOrder),"Results allow header dragging and default to Date, Author, Title, Year, Venue, Status, Source, Score after the checkbox");
        grid.Columns["Title"]!.DisplayIndex=1;var documents=ResultColumnOrder(grid);Application.DoEvents();
        check(File.Exists(LibraryViewState.FilePath(root))&&LibraryViewState.Load(root).ColumnOrders["documents"].SequenceEqual(documents),"Reordering columns automatically saves personalization without waiting for app exit");
        tabs.SelectedIndex=1;grid.Columns["Source"]!.DisplayIndex=1;var chronicles=ResultColumnOrder(grid);
        tabs.SelectedIndex=0;check(ResultColumnOrder(grid).SequenceEqual(documents),"Switching categories retains the personalized Documents column order");
        SaveViewState();var saved=LibraryViewState.Load(root);
        check(saved.ColumnOrders["documents"].SequenceEqual(documents)&&saved.ColumnOrders["chronicles"].SequenceEqual(chronicles),"Library view JSON saves separate personalized column orders by category");
        RestoreResultColumnOrders(null);check(ResultColumnOrder(grid).SequenceEqual(DefaultResultColumnOrder),"Libraries without saved column personalization use the new default order");
        ApplyViewState(saved);check(ResultColumnOrder(grid).SequenceEqual(documents),"Reloading saved view preferences restores personalized column order");
        tabs.SelectedIndex=2;check(ResultColumnOrder(grid).SequenceEqual(DefaultResultColumnOrder),"Newly opened Cabinets views use the default order until personalized");
        RestoreResultColumnOrders(new(){["cabinets"]=["Title","Title","Unknown column","Date"]});
        var normalized=ResultColumnOrder(grid);
        check(normalized[0]=="Title"&&normalized[1]=="Date"&&normalized.Count==grid.Columns.Count&&normalized.Distinct().Count()==normalized.Count,"Saved orders tolerate duplicate/unknown column names and append missing columns safely");
        ApplyViewState(saved);tabs.SelectedIndex=1;check(ResultColumnOrder(grid).SequenceEqual(chronicles),"Different categories retain independent saved personalization");
        using(var reopened=new MainForm(null))
        {
            reopened.RestoreResultColumnOrders(saved.ColumnOrders);
            check(ResultColumnOrder(reopened.grid).SequenceEqual(documents),"A fresh window restores the saved Documents column order");
        }
        mapDirty=false;Hide();
    }
}
