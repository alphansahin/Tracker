namespace Tracker;

public sealed partial class MainForm
{
    const string PdfCopyHint="Check attachments of any file type, drag a checked row (not its checkbox), then release over a folder or supported Chrome upload area. Confirm the number of files and total size at drop time. Originals stay in the library; Tracker metadata is not included. The destination controls accepted file types.";
    readonly ContextMenuStrip pdfCopyMenu=new();
    bool outgoingPdfDrag;
    sealed class PdfDragSession(Library owner,ResultsGrid view,string selection,Record[] records,PdfCopyBatch candidates)
    {
        internal readonly Library Owner=owner;
        internal readonly ResultsGrid View=view;
        internal readonly string Selection=selection;
        internal readonly Record[] Records=records;
        internal readonly PdfCopyBatch Candidates=candidates;
        internal DragDropEffects TargetEffect;
        internal bool Invalidated,Deciding,Decided,Approved;
    }
    PdfDragSession? pdfDragSession;
    Func<IWin32Window,PdfCopyBatch,bool>? confirmPdfCopy;
    Func<Control,IDataObject,DragDropEffects,DragDropEffects> runPdfCopyDrag=(view,data,effects)=>view.DoDragDrop(data,effects);
    Func<Point> readPdfDropPointer=()=>Cursor.Position;
    Func<Record[],CancellationToken,PdfCopyBatch> validatePdfDropFiles=(records,cancellation)=>PdfCopyBatch.Prepare(records,cancellation);

    void SetupPdfCopyCommands()
    {
        var item=new ToolStripMenuItem();pdfCopyMenu.Items.Add(item);
        void Help()=>MessageBox.Show(this,PdfCopyHint,"Attachment drag-and-drop",MessageBoxButtons.OK,MessageBoxIcon.Information);
        shortcuts.Register(item,"Attachment drag-and-drop help",Keys.Control|Keys.Shift|Keys.P,PdfCopyHint,Help);
        item.Click+=(_,_)=>Help();
    }
    bool CanStartPdfCopy(ResultsGrid view)=>ReferenceEquals(view,grid)&&library!=null&&!busy&&!refreshing&&!closing&&!outgoingPdfDrag;
    string PdfCopySelection()=>string.Join("\n",CheckedRecords().Select(record=>Key(record)+"|"+record.Attachment).Order(StringComparer.Ordinal));
    void InvalidatePdfCopySelection(){if(pdfDragSession!=null)pdfDragSession.Invalidated=true;InvalidateResultCheckHeader(grid);}

    void ConfigurePdfCopyDrag(ResultsGrid view)
    {
        view.ContextMenuStrip=pdfCopyMenu;Point? origin=null;
        view.MouseDown+=(_,e)=>
        {
            origin=null;if(e.Button!=MouseButtons.Left||e.Clicks!=1||!CanStartPdfCopy(view))return;
            var hit=view.HitTest(e.X,e.Y);if(IsCheckedPdfDragRow(view,hit.ColumnIndex,hit.RowIndex))origin=e.Location;
        };
        view.MouseUp+=(_,_)=>origin=null;
        view.MouseMove+=(_,e)=>
        {
            if(origin is not Point start)return;
            if((e.Button&MouseButtons.Left)==0){origin=null;return;}
            if(!ExceededPdfDragThreshold(start,e.Location))return;
            origin=null;view.Capture=false;StartPdfCopyDrag(view);
        };
        view.GiveFeedback+=(_,e)=>{if(pdfDragSession?.View==view)pdfDragSession.TargetEffect=e.Effect;e.UseDefaultCursors=true;};
        view.QueryContinueDrag+=(_,e)=>DecidePdfDrop(view,e);
    }
    static bool ExceededPdfDragThreshold(Point start,Point current)=>
        !new Rectangle(start.X-SystemInformation.DragSize.Width/2,start.Y-SystemInformation.DragSize.Height/2,SystemInformation.DragSize.Width,SystemInformation.DragSize.Height).Contains(current);
    bool IsCheckedPdfDragRow(ResultsGrid view,int column,int row)=>ReferenceEquals(view,grid)&&column>0&&row>=0&&row<view.Items.Count&&
        checks.Contains(Key(view.Items[row]))&&!string.IsNullOrWhiteSpace(view.Items[row].Attachment);

    void StartPdfCopyDrag(ResultsGrid view)
    {
        if(!CanStartPdfCopy(view))return;
        var selected=CheckedRecords().Select(record=>record.Snapshot()).ToArray();
        // No source IO before OLE starts, so the original held-mouse gesture remains intact.
        var candidates=PdfCopyBatch.Prepare(selected,probeFiles:false);
        if(candidates.Files.Length==0){SetResultsStatus("No checked attachments in the visible list to copy.");return;}
        var session=new PdfDragSession(library!,view,PdfCopySelection(),selected,candidates);
        pdfDragSession=session;outgoingPdfDrag=true;interactionDepth++;
        SetResultsStatus($"Dragging {candidates.Files.Length:N0} file(s). Release over a destination to confirm."+
            (candidates.SkippedDescription.Length>0?" Skipped: "+candidates.SkippedDescription+".":""));
        try
        {
            var effect=runPdfCopyDrag(view,candidates.CreateData(),PdfCopyBatch.AllowedEffect);
            SetResultsStatus(effect==DragDropEffects.None||!session.Approved?"File copy cancelled or destination did not accept files. Library files are unchanged.":
                $"Handed {candidates.Files.Length:N0} file(s) to the drop destination for copying. Library files are unchanged; browser uploads may still be processing.");
        }
        catch(Exception ex){SetResultsStatus("File drag could not complete: "+ex.Message+" Library files are unchanged.");}
        finally
        {
            pdfDragSession=null;outgoingPdfDrag=false;interactionDepth--;
            // Never reposition the pointer on completion: an external copy may
            // take a long time and the user may already be doing other work.
        }
    }

    PdfCopyBatch? ValidatePdfDrop(PdfDragSession session)
    {
        using var cancellation=CancellationTokenSource.CreateLinkedTokenSource(lifetime.Token);
        var task=Task.Run(()=>validatePdfDropFiles(session.Records,cancellation.Token),cancellation.Token);
        if(!task.Wait(75)&&!PdfDropConfirmation.WaitForValidation(task,cancellation))return null;
        var batch=task.GetAwaiter().GetResult();
        // A target can cache filenames during DragEnter. Do not silently change that payload.
        if(!batch.Files.Select(file=>file.Path).SequenceEqual(session.Candidates.Files.Select(file=>file.Path),StringComparer.OrdinalIgnoreCase))
        {SetResultsStatus("An attachment is unavailable. No files were copied; check the files and try again.");return null;}
        return batch;
    }

    void DecidePdfDrop(ResultsGrid view,QueryContinueDragEventArgs e)
    {
        var session=pdfDragSession;if(session==null||session.View!=view)return;
        if(e.EscapePressed||(e.KeyState&18)!=0){e.Action=DragAction.Cancel;return;}
        if(session.Deciding){e.Action=DragAction.Continue;return;}
        if((e.KeyState&1)!=0){e.Action=DragAction.Continue;return;}
        e.Action=DragAction.Cancel;
        if(session.Decided){e.Action=session.Approved?DragAction.Drop:DragAction.Cancel;return;}
        session.Decided=true;
        if((session.TargetEffect&DragDropEffects.Copy)==0||session.Invalidated||!ReferenceEquals(session.Owner,library)||session.Selection!=PdfCopySelection())return;
        Point releasePoint=readPdfDropPointer();session.Deciding=true;
        try
        {
            var batch=ValidatePdfDrop(session);
            if(batch==null||session.Invalidated||closing||session.Selection!=PdfCopySelection())return;
            if(!(confirmPdfCopy?.Invoke(this,batch)??PdfDropConfirmation.Ask(batch,releasePoint)))return;
            if(session.Invalidated||!ReferenceEquals(session.Owner,library)||session.Selection!=PdfCopySelection()||!batch.SourcesUnchanged())return;
            // OLE retains the destination/coordinates from release; do not move the cursor.
            session.Approved=true;e.Action=DragAction.Drop;
        }
        catch(Exception ex){SetResultsStatus("Could not confirm file copy: "+ex.Message);}
        finally{session.Deciding=false;}
    }
}
