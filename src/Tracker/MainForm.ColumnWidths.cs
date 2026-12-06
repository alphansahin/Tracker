namespace Tracker;

public sealed partial class MainForm
{
    static readonly Dictionary<string,int> DefaultResultColumnWidths=new(StringComparer.Ordinal)
    {
        ["Checked"]=24,["Date"]=85,["Source"]=100,["Status"]=95,["Issue"]=160,["Score"]=55,
        ["Title"]=380,["Author"]=170,["Year"]=60,["Venue"]=100,["Extension"]=70,["AddedVia"]=80,["Path"]=250
    };
    readonly Dictionary<string,Dictionary<string,int>> savedColumnWidths=new(StringComparer.Ordinal);
    bool applyingColumnWidths;
    System.Windows.Forms.Timer? columnWidthSaveTimer;

    void ApplyResultColumnWidths(ResultsGrid view,Dictionary<string,int>? saved)
    {
        applyingColumnWidths=true;
        try
        {
            foreach(DataGridViewColumn column in view.Columns)
            {
                int width=DefaultResultColumnWidths.GetValueOrDefault(column.Name,column.Width);
                if(saved!=null&&saved.TryGetValue(column.Name,out int preferred)&&preferred>=column.MinimumWidth&&preferred<=65536)width=preferred;
                column.Width=Math.Max(column.MinimumWidth,width);
            }
        }
        finally{applyingColumnWidths=false;}
    }
    void ScheduleColumnWidthSave(ResultsGrid view)
    {
        if(applyingColumnWidths||restoringView||library==null||closing||!IsHandleCreated||!view.Visible)return;
        if(columnWidthSaveTimer==null)
        {
            columnWidthSaveTimer=new(){Interval=400};
            columnWidthSaveTimer.Tick+=(_,_)=>
            {
                columnWidthSaveTimer.Stop();if(IsDisposed||closing||library==null)return;
                try{SaveViewState();}
                catch(Exception ex)when(ex is IOException or UnauthorizedAccessException){SetResultsStatus("Column widths kept in this window, but preferences could not be saved: "+ex.Message);}
            };
            Disposed+=(_,_)=>columnWidthSaveTimer.Dispose();
        }
        // Native header resizing raises an event for each pixel. Save after the
        // drag settles, rather than repeatedly writing into a synced library.
        columnWidthSaveTimer.Stop();columnWidthSaveTimer.Start();
    }
    Dictionary<string,Dictionary<string,int>> CaptureResultColumnWidths()
    {
        var result=savedColumnWidths.ToDictionary(pair=>pair.Key,pair=>new Dictionary<string,int>(pair.Value,StringComparer.Ordinal),StringComparer.Ordinal);
        foreach(var pair in resultGrids)result[pair.Key]=pair.Value.Columns.Cast<DataGridViewColumn>().ToDictionary(column=>column.Name,column=>column.Width,StringComparer.Ordinal);
        return result;
    }
    void RestoreResultColumnWidths(Dictionary<string,Dictionary<string,int>>? saved)
    {
        columnWidthSaveTimer?.Stop();savedColumnWidths.Clear();
        if(saved!=null)foreach(var pair in saved)if(Library.Categories.Contains(pair.Key)&&pair.Value!=null)savedColumnWidths[pair.Key]=new(pair.Value,StringComparer.Ordinal);
        foreach(var pair in resultGrids)ApplyResultColumnWidths(pair.Value,savedColumnWidths.GetValueOrDefault(pair.Key));
    }
}
