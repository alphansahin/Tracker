namespace Tracker;

public sealed partial class MainForm
{
    bool CanAcceptDocuments(ResultsGrid view,IDataObject? data)=>!outgoingPdfDrag&&ReferenceEquals(view,grid)&&(Category is "documents" or "cabinets")&&library!=null&&!busy&&!refreshing&&data?.GetDataPresent(DataFormats.FileDrop)==true;
    DragDropEffects DocumentDropEffect(ResultsGrid view,IDataObject? data,DragDropEffects allowed)=>CanAcceptDocuments(view,data)&&(allowed&DragDropEffects.Copy)!=0?DragDropEffects.Copy:DragDropEffects.None;
    void ConfigureDocumentDrop(ResultsGrid view)
    {
        view.AllowDrop=true;
        void Over(object? sender,DragEventArgs e)=>e.Effect=DocumentDropEffect(view,e.Data,e.AllowedEffect);
        view.DragEnter+=Over;view.DragOver+=Over;
        view.DragDrop+=(_,e)=>
        {
            if(DocumentDropEffect(view,e.Data,e.AllowedEffect)!=DragDropEffects.Copy)return;
            // Copy OLE data before returning; never keep Explorer's drop operation
            // alive while a modal review window is open or source files are inspected.
            var dropped=(e.Data!.GetData(DataFormats.FileDrop) as string[]??[]).ToArray();
            string category=Category;var target=library!;
            BeginInvoke(new Action(()=>Attempt(()=>
            {
                if(IsDisposed||!ReferenceEquals(library,target))return;
                var sources=DroppedDocumentsPanel.AcceptedFiles(dropped);
                if(sources.Length==0){SetResultsStatus("Drop files; folders and Tracker metadata companions are not imported.");return;}
                using var dialog=new NewDocumentDialog(library!.Root,library.CachePath,category,initialFolder:ImportLocations.Find(library!.Root,category),droppedFiles:sources);dialog.ShowDialog(this);
                if(dialog.LibraryChanged){library.Refresh();RunSearch();}
            })));
        };
    }
    void VerifyDocumentDrop(Action<bool,string> check)
    {
        var data=new DataObject();data.SetData(DataFormats.FileDrop,new[]{"fixture.pdf"});var original=grid;
        check(grid.AllowDrop&&DocumentDropEffect(grid,data,DragDropEffects.Copy|DragDropEffects.Move)==DragDropEffects.Copy,"Documents list accepts file drops as copy operations");
        check(DocumentDropEffect(grid,new DataObject("text"),DragDropEffects.Copy)==DragDropEffects.None&&DocumentDropEffect(grid,data,DragDropEffects.Move)==DragDropEffects.None,"Document drops reject text and move-only operations");
        tabs.SelectedIndex=1;check(DocumentDropEffect(grid,data,DragDropEffects.Copy)==DragDropEffects.None&&DocumentDropEffect(original,data,DragDropEffects.Copy)==DragDropEffects.None,"Chronicles and inactive grids reject document drops");
        tabs.SelectedIndex=2;check(grid.AllowDrop&&DocumentDropEffect(grid,data,DragDropEffects.Copy)==DragDropEffects.Copy,"Cabinets list accepts file drops for cabinet addition");tabs.SelectedIndex=0;
        busy=true;try{check(DocumentDropEffect(grid,data,DragDropEffects.Copy)==DragDropEffects.None,"Busy libraries reject document drops");}finally{busy=false;}
        if(grid.Items.Count>0)
        {
            string key=Key(grid.Items[0]);bool before=checks.Contains(key);
            grid.TestMouseClick(0,0);check(checks.Contains(key)!=before,"One mouse click toggles the painted results checkbox");
            grid.TestMouseClick(0,0);check(checks.Contains(key)==before,"A second mouse click clears the results checkbox without editing metadata");
            grid.TestMouseClick(1,0);check(checks.Contains(key)==before,"Clicking a metadata cell does not toggle the checkbox");
        }
        string previous=status.Text??"";var emptyDrop=new DataObject();emptyDrop.SetData(DataFormats.FileDrop,Array.Empty<string>());
        grid.TestDrop(emptyDrop);
        check(status.Text==previous,"Drop handler returns before inspecting files or opening review, releasing File Explorer");
        Application.DoEvents();check(status.Text?.StartsWith("Drop files;")==true,"Dropped-file review is dispatched after the OLE drop completes");
    }
}

