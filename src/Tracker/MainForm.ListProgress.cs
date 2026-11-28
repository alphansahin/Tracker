using System.Diagnostics;

namespace Tracker;

public sealed partial class MainForm
{
    readonly ToolStripProgressBar listProgress=new(){Width=110,Minimum=0,Maximum=100,Visible=false,AccessibleName="List update progress"};
    readonly Stopwatch listProgressWatch=new();
    string listStage="";long lastListPaint;
    bool lastListUpdateSucceeded;
    event Action<SearchProgress>? ListProgressChanged;
    void ReportListProgress(SearchProgress progress)
    {
        bool stageChanged=listStage!=progress.Stage;
        if(!stageChanged&&progress.Completed!=progress.Total&&listProgressWatch.ElapsedMilliseconds-lastListPaint<75)return;
        listStage=progress.Stage;lastListPaint=listProgressWatch.ElapsedMilliseconds;
        // Cached tab changes are usually shorter than a frame or two. Avoid
        // creating/reconfiguring the native progress control for those updates.
        if(listProgressWatch.ElapsedMilliseconds>=100)
        {
            listProgress.Visible=true;
            var style=progress.Total>0?ProgressBarStyle.Continuous:ProgressBarStyle.Marquee;
            if(listProgress.Style!=style)listProgress.Style=style;
            if(progress.Total>0)listProgress.Value=progress.Percent;
        }
        status.Text=progress.Total>0?$"Updating {Category} • {progress.Stage}: {progress.Percent}% ({progress.Completed:N0} / {progress.Total:N0})":$"Updating {Category} • {progress.Stage}…";
        status.ToolTipText=status.Text;
        ListProgressChanged?.Invoke(progress);
        // Paint progress while the synchronous index/grid operation is working; do not
        // pump user-input events or allow another query to mutate the active view.
        status.Owner?.Refresh();
    }
    string ListUpdatedStatus(string extra="")=>$"List updated — 100% • {rows.Count:N0} results"+extra;
    void VerifyListProgress(Action<bool,string> check)
    {
        var saved=CaptureViewState();var updates=new List<(SearchProgress Progress,string Text)>();
        void Observe(SearchProgress progress)=>updates.Add((progress,status.Text??""));
        ListProgressChanged+=Observe;
        try
        {
            ShowAllContents();
            check(updates.Any(update=>update.Progress.Stage=="Preparing list")&&updates.Any(update=>update.Progress.Stage=="Sorting and displaying results")&&updates.Any(update=>update.Progress.Stage=="Updating category counts"),"Show all contents reports list preparation, display and count-update stages");
            check(status.Text!.Contains("List updated — 100%")&&status.Text.Contains($"{rows.Count:N0} results")&&status.Text.Contains(viewMode.Text)&&!listProgress.Visible&&listProgress.Style==ProgressBarStyle.Continuous,"Completed list updates show 100 percent, result count and current view, with no running progress left behind");
            int payloads=library!.SearchPayloadReads;updates.Clear();RunSearch();
            check(updates.Any(update=>update.Progress.Stage=="Using cached results")&&library.SearchPayloadReads==payloads,"Cached list updates still report status without reloading record payloads");
            tree.SelectedNode=tree.Nodes[0];updates.Clear();SetActiveFolder(true);
            check(updates.Count>0&&status.Text!.Contains("100%")&&status.Text.Contains("Active Folder:"),"Active-folder keyword selection reports completion and retains its path and keyword conditions");
            search.Text="No matching progress fixture 1487ef76";updates.Clear();RunSearch();
            check(rows.Count==0&&status.Text!.Contains("List updated — 100% • 0 results")&&!listProgress.Visible,"A filter with no matches finishes at 100 percent with zero results");
        }
        finally{ListProgressChanged-=Observe;ApplyViewState(saved);}
    }
}
