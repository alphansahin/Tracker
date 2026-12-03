namespace Tracker;

public sealed partial class MainForm
{
    internal void VerifyPdfCopyUi(string scratch,Action<bool,string> check)
    {
        string root=LibraryLocation.CreateNew(scratch,"PDF copy UI library");previewMode=true;timer.Stop();library=new Library(root);
        Record Add(string title,string extension)
        {
            string input=Path.Combine(scratch,title+extension);File.WriteAllText(input,"%PDF-1.4\n"+title+"\n%%EOF");
            return library.Add(new Record{Title=title},input);
        }
        var first=Add("Checked first",".pdf");var second=Add("Checked second",".PDF");var other=Add("Unchecked PDF",".pdf");var note=Add("Checked text",".txt");
        map=FolderMap.Load(root);mapHash=JsonIO.Hash(FolderMap.FilePath(root));BuildTree();RunSearch();
        ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;Location=new(-20000,-20000);Show();Application.DoEvents();timer.Stop();
        void CheckOnly(params Record[] records){checks.Clear();foreach(var record in records)checks.Add(Key(record));InvalidatePdfCopySelection();}
        int confirmations=0,drags=0;bool approve=false;string[] delivered=[];
        Point pointer=new(100,200),yesPointer=new(300,400);
        readPdfDropPointer=()=>pointer;
        confirmPdfCopy=(_,batch)=>{confirmations++;check(batch.ConfirmationText==$"Copy {batch.Files.Length} files ({PdfCopyBatch.FormatSize(batch.TotalBytes)})?"||batch.Files.Length==1&&batch.ConfirmationText==$"Copy 1 file ({PdfCopyBatch.FormatSize(batch.TotalBytes)})?","Drop confirmation contains only the file count and total size");return approve;};
        Action<ResultsGrid,IDataObject> behavior=(view,data)=>
        {
            int before=confirmations;
            check(outgoingPdfDrag&&interactionDepth>0,"One-gesture PDF drag pauses refresh until OLE finishes");
            check(DocumentDropEffect(view,data,DragDropEffects.Copy)==DragDropEffects.None,"An outgoing batch cannot import back into its own Tracker list");
            view.TestCopyFeedback(DragDropEffects.Copy);
            check(view.TestCopyQuery(1)==DragAction.Continue&&confirmations==before,"Holding the drag never asks for confirmation");
            if(view.TestCopyQuery()==DragAction.Drop)delivered=(string[])data.GetData(DataFormats.FileDrop)!;
        };
        runPdfCopyDrag=(view,data,effects)=>{drags++;check(effects==DragDropEffects.Copy,"Native outgoing drag offers Copy only");behavior((ResultsGrid)view,data);return pdfDragSession!.Approved?DragDropEffects.Copy:DragDropEffects.None;};
        CheckOnly(first,second,note);StartPdfCopyDrag(grid);
        check(drags==1&&confirmations==1&&delivered.Length==0,"Declining at release cancels the drop before any test target copies files");
        approve=true;StartPdfCopyDrag(grid);
        check(confirmations==2&&delivered.Length==3&&delivered.Contains(first.AttachmentPath)&&delivered.Contains(second.AttachmentPath)&&delivered.Contains(note.AttachmentPath)&&!delivered.Contains(other.AttachmentPath),"Accepting the release-time prompt hands off all checked attachment types in the same drag");
        check(pdfDragSession==null&&!outgoingPdfDrag&&interactionDepth==0,"Approved drop clears its state without repositioning the pointer");
        check(File.Exists(first.AttachmentPath)&&File.Exists(first.MetadataPath)&&library.Counts().GetValueOrDefault("documents")==4,"Drop-time confirmation never deletes or moves library files/records");
        int confirmed=confirmations;
        behavior=(view,data)=>{view.TestCopyFeedback(DragDropEffects.None);check(view.TestCopyQuery()==DragAction.Cancel,"Release over an invalid destination cancels");};StartPdfCopyDrag(grid);
        check(confirmations==confirmed,"Invalid destinations do not show copy confirmation");
        behavior=(view,data)=>{view.TestCopyFeedback(DragDropEffects.Move);check(view.TestCopyQuery()==DragAction.Cancel,"Move-only targets cannot accept library PDFs");};StartPdfCopyDrag(grid);
        behavior=(view,data)=>{view.TestCopyFeedback(DragDropEffects.Copy);check(view.TestCopyQuery(1,true)==DragAction.Cancel,"Escape during drag cancels without a drop");};StartPdfCopyDrag(grid);
        check(confirmations==confirmed,"Escape and move-only targets never prompt or copy");
        behavior=(view,data)=>{view.TestCopyFeedback(DragDropEffects.Copy);checks.Remove(Key(second));check(view.TestCopyQuery()==DragAction.Cancel,"Changing checked records during a drag invalidates its drop");};StartPdfCopyDrag(grid);
        check(confirmations==confirmed,"Changed selection is refused before confirmation");

        CheckOnly(first,second);search.Text="Checked first";RunSearch();
        behavior=(view,data)=>{view.TestCopyFeedback(DragDropEffects.Copy);if(view.TestCopyQuery()==DragAction.Drop)delivered=(string[])data.GetData(DataFormats.FileDrop)!;};StartPdfCopyDrag(grid);
        check(delivered.SequenceEqual(new[]{first.AttachmentPath}),"Hidden checked PDFs are excluded from the release-time payload and size");
        search.Clear();RunSearch();CheckOnly(first,second);
        behavior=(view,data)=>{view.TestCopyFeedback(DragDropEffects.Copy);int before=confirmations;view.TestCopyQuery();view.TestCopyQuery();check(confirmations==before+1,"Repeated release queries ask only once per drag");};StartPdfCopyDrag(grid);
        var originalConfirmation=confirmPdfCopy;
        confirmPdfCopy=(owner,batch)=>{File.AppendAllText(first.AttachmentPath,"changed during confirmation");return true;};
        behavior=(view,data)=>{view.TestCopyFeedback(DragDropEffects.Copy);check(view.TestCopyQuery()==DragAction.Cancel,"Sources changed while the confirmation is open cannot be dropped");};StartPdfCopyDrag(grid);confirmPdfCopy=originalConfirmation;
        runPdfCopyDrag=(_,_,_)=>throw new IOException("test target failure");StartPdfCopyDrag(grid);
        check(!outgoingPdfDrag&&pdfDragSession==null&&interactionDepth==0&&status.Text?.StartsWith("File drag could not complete")==true,"A failing target restores UI state and preserves originals");
        runPdfCopyDrag=(_,_,_)=>{drags++;return DragDropEffects.None;};CheckOnly(note);int previous=drags;StartPdfCopyDrag(grid);
        check(drags==previous+1,"Non-PDF-only checked Documents lists can start a drag");
        CheckOnly(first,second);runPdfCopyDrag=(view,data,effects)=>{drags++;var current=(ResultsGrid)view;current.TestCopyFeedback(DragDropEffects.Copy);return current.TestCopyQuery()==DragAction.Drop?DragDropEffects.Copy:DragDropEffects.None;};
        int row=rows.FindIndex(record=>record.Id==first.Id);previous=drags;confirmed=confirmations;
        grid.TestPdfDrag(grid.Columns["Title"]!.Index,row);
        check(drags==previous+1&&confirmations==confirmed+1&&pdfDragSession==null,"A single checked-row drag gesture asks at release and completes without a second drag");
        check(IsCheckedPdfDragRow(grid,grid.Columns["Title"]!.Index,row)&&!IsCheckedPdfDragRow(grid,0,row)&&!IsCheckedPdfDragRow(grid,1,-1),"Only checked attachment body cells start a drag, not checkboxes or headers");
        check(!ExceededPdfDragThreshold(new(10,10),new(10,10))&&ExceededPdfDragThreshold(new(10,10),new(100,100)),"Ordinary clicks stay below the drag threshold");
        busy=true;try{check(!CanStartPdfCopy(grid),"Busy libraries cannot start a file drag");}finally{busy=false;}
        CheckOnly(first,second);Point dropPointer=new(120,220);pointer=dropPointer;
        confirmPdfCopy=(_,_)=>{pointer=yesPointer;return true;};
        runPdfCopyDrag=(view,_,_)=>
        {
            var current=(ResultsGrid)view;current.TestCopyFeedback(DragDropEffects.Copy);
            check(current.TestCopyQuery()==DragAction.Drop&&pointer==yesPointer,"Yes leaves the pointer at the confirmation click while OLE delivers Drop");
            check(pointer==yesPointer,"No destination cursor warp occurs inside the active OLE drop");
            return DragDropEffects.Copy;
        };
        StartPdfCopyDrag(grid);check(pointer==yesPointer,"After the target returns, no completion-time pointer repositioning occurs");
        pointer=dropPointer;Point userMoved=new(800,900);
        runPdfCopyDrag=(view,_,_)=>{var current=(ResultsGrid)view;current.TestCopyFeedback(DragDropEffects.Copy);current.TestCopyQuery();pointer=userMoved;return DragDropEffects.Copy;};
        StartPdfCopyDrag(grid);check(pointer==userMoved,"A user moving the pointer during a slow drop is not pulled back afterward");
        pointer=dropPointer;
        runPdfCopyDrag=(view,_,_)=>{var current=(ResultsGrid)view;current.TestCopyFeedback(DragDropEffects.Copy);current.TestCopyQuery();throw new IOException("failure after approval");};
        StartPdfCopyDrag(grid);check(pointer==yesPointer&&pdfDragSession==null&&!outgoingPdfDrag,"A target failure after approval cleans up without a late pointer jump");
        pointer=dropPointer;confirmPdfCopy=(_,_)=>{pointer=yesPointer;return false;};
        runPdfCopyDrag=(view,_,_)=>{var current=(ResultsGrid)view;current.TestCopyFeedback(DragDropEffects.Copy);current.TestCopyQuery();return DragDropEffects.None;};
        StartPdfCopyDrag(grid);check(pointer==yesPointer&&pointer==yesPointer,"Declining confirmation never warps the pointer");
        var cabinet=library.Add(new Record{Title="Cabinet attachment",Category="cabinets"},note.AttachmentPath);
        tabs.SelectedIndex=2;RunSearch();CheckOnly(cabinet);pointer=dropPointer;int cabinetPrompts=0;
        confirmPdfCopy=(_,batch)=>{cabinetPrompts++;pointer=yesPointer;return batch.Files.Length==1&&batch.Files[0].Path==cabinet.AttachmentPath;};
        runPdfCopyDrag=(view,data,effects)=>
        {
            var current=(ResultsGrid)view;current.TestCopyFeedback(DragDropEffects.Copy);
            check(current.TestCopyQuery(1)==DragAction.Continue&&cabinetPrompts==0,"Cabinet attachment dragging does not ask until release over a feasible target");
            return current.TestCopyQuery()==DragAction.Drop?DragDropEffects.Copy:DragDropEffects.None;
        };
        int cabinetRow=rows.FindIndex(item=>item.Id==cabinet.Id);grid.TestPdfDrag(grid.Columns["Title"]!.Index,cabinetRow);
        check(cabinetPrompts==1&&File.Exists(cabinet.AttachmentPath)&&File.Exists(cabinet.MetadataPath),"Cabinet attachment rows use the same confirmed copy-only gesture and have no completion-time pointer jump");
        pointer=dropPointer;confirmPdfCopy=(_,_)=>{pointer=yesPointer;return false;};
        runPdfCopyDrag=(view,_,_)=>{var current=(ResultsGrid)view;current.TestCopyFeedback(DragDropEffects.Copy);check(current.TestCopyQuery()==DragAction.Cancel,"No cancels a Cabinet attachment drop");return DragDropEffects.None;};
        StartPdfCopyDrag(grid);check(pointer==yesPointer&&File.Exists(cabinet.AttachmentPath),"Declining a Cabinet attachment drop preserves the source and leaves the pointer alone");
        checks.Clear();mapDirty=false;Hide();
    }
}
