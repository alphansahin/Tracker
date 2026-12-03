namespace Tracker;

public sealed partial class MainForm
{
    internal void VerifyResultCheckHeader(string scratch,string report,Action<bool,string> check)
    {
        string root=LibraryLocation.CreateNew(scratch,"Header checkbox library");previewMode=true;timer.Stop();library=new Library(root);
        for(int i=0;i<80;i++)library.Add(new Record{Title=$"{(i<60?"GroupA":"GroupB")} item {i:000}"},null,"fixture");
        library.Add(new Record{Title="Chronicle fixture",Category="chronicles"},null,"fixture");
        library.Add(new Record{Title="Cabinet fixture",Category="cabinets"},null,"fixture");
        map=FolderMap.Load(root);mapHash=JsonIO.Hash(FolderMap.FilePath(root));BuildTree();RunSearch();
        ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;Location=new(-20000,-20000);Show();Application.DoEvents();timer.Stop();
        check(rows.Count==80&&ResultCheckHeaderState(grid)==CheckState.Unchecked,"Header starts unchecked for an unchecked result list");
        int executions=library.SearchExecutions,reads=library.SearchPayloadReads,resizes=resultGridResizes;
        grid.TestHeaderClick(0);check(checks.Count==80&&ResultCheckHeaderState(grid)==CheckState.Checked,"Header checks every result, including rows below the scroll area");
        grid.TestMouseClick(0,0);check(checks.Count==79&&ResultCheckHeaderState(grid)==CheckState.Indeterminate,"Individual row changes update the header to mixed state");
        grid.TestHeaderClick(0);check(checks.Count==80&&ResultCheckHeaderState(grid)==CheckState.Checked,"Clicking a mixed-state header checks the remaining results");
        grid.TestHeaderClick(0);check(checks.Count==0&&ResultCheckHeaderState(grid)==CheckState.Unchecked,"Clicking the checked header clears all results");
        check(library.SearchExecutions==executions&&library.SearchPayloadReads==reads&&resultGridResizes==resizes,"Header toggling does not rerun searches, reload metadata or reconstruct grid rows");
        grid.TestHeaderClick(0);search.Text="GroupA";RunSearch();
        check(rows.Count==60&&ResultCheckHeaderState(grid)==CheckState.Checked,"Filtering recomputes the header from the current result list");
        grid.TestHeaderClick(0);check(checks.Count==20&&rows.All(record=>!checks.Contains(Key(record)))&&ResultCheckHeaderState(grid)==CheckState.Unchecked,"Clearing filtered results preserves checked records hidden by the filter");
        grid.TestHeaderClick(0);check(checks.Count==80&&ResultCheckHeaderState(grid)==CheckState.Checked,"Selecting filtered results leaves hidden checked records intact");
        var before=checks.ToHashSet();grid.TestHeaderClick(0,MouseButtons.Right);check(checks.SetEquals(before),"Right-clicking the checkbox header does not change checks");
        grid.Columns["Checked"]!.DisplayIndex=2;grid.TestHeaderClick(0);
        check(checks.Count==20&&ResultCheckHeaderState(grid)==CheckState.Unchecked,"The checkbox header still works after personalized column reordering");
        grid.TestCheckKeys(Keys.Control|Keys.A);check(checks.Count==80&&ResultCheckHeaderState(grid)==CheckState.Checked,"Ctrl+A and the header share filtered-result select-all behavior");
        grid.TestCheckKeys(Keys.Control|Keys.Shift|Keys.A);check(checks.Count==20&&ResultCheckHeaderState(grid)==CheckState.Unchecked,"Ctrl+Shift+A clears filtered results and updates the header");
        pdfDragSession=new PdfDragSession(library,grid,PdfCopySelection(),[],PdfCopyBatch.Prepare([]));
        grid.TestHeaderClick(0);check(pdfDragSession.Invalidated,"Changing checks through the header invalidates any outgoing drag selection");pdfDragSession=null;
        search.Text="Definitely no matching fixture";RunSearch();before=checks.ToHashSet();grid.TestHeaderClick(0);
        check(rows.Count==0&&checks.SetEquals(before)&&ResultCheckHeaderState(grid)==CheckState.Unchecked,"An empty result list has an unchecked inert header and preserves hidden checks");
        search.Clear();RunSearch();check(rows.Count==80&&ResultCheckHeaderState(grid)==CheckState.Checked,"Removing a filter restores the correct overall header state");
        grid.TestHeaderClick(grid.Columns["Date"]!.Index);check(checks.Count==80,"Sorting another column does not toggle result checkboxes");
        foreach(int category in new[]{1,2})
        {
            tabs.SelectedIndex=category;check(ResultCheckHeaderState(grid)==CheckState.Unchecked,"Category switching resets the checkbox header correctly: "+Category);
            grid.TestHeaderClick(0);check(CheckedRecords().Count==1&&ResultCheckHeaderState(grid)==CheckState.Checked,"The header checks all current results in "+Category);
            grid.TestHeaderClick(0);check(CheckedRecords().Count==0&&ResultCheckHeaderState(grid)==CheckState.Unchecked,"The header clears all current results in "+Category);
        }
        tabs.SelectedIndex=0;grid.Columns["Checked"]!.DisplayIndex=0;grid.TestMouseClick(0,0);
        using(var bitmap=new Bitmap(Width,Height)){DrawToBitmap(bitmap,new Rectangle(0,0,Width,Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"header-checkbox-preview.png"));}
        check(ResultCheckHeaderState(grid)==CheckState.Indeterminate&&grid.Columns["Checked"]!.ToolTipText.Contains("current filtered list"),"Mixed header renders with a tooltip explaining filtered-list scope");
        checks.Clear();mapDirty=false;Hide();
    }
}
