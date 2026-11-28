namespace Tracker;

public sealed class RecordEditor : TrackerForm
{
    readonly RecordFields fields;
    readonly ShortcutHints additionKeys=new();
    Library? additionLibrary;
    AdditionUndoHistory? additions;
    Button? undo,close;
    Label? additionStatus;
    bool adding,saved,textAddition;
    internal bool LibraryChanged {get;private set;}
    internal Task AdditionTask {get;private set;}=Task.CompletedTask;
    public Record Value=>fields.Value;
    public string? SelectedFile=>fields.SelectedFile;
    internal Task AutofillTask=>fields.AutofillTask;
    public RecordEditor(Record original,bool creating=false,string? selectedFile=null,bool textOnly=false)
    {
        Text=creating?"New record":"Update details";Width=720;Height=810;MinimumSize=new(520,650);StartPosition=FormStartPosition.CenterParent;
        fields=new(original,creating,selectedFile,textOnly);Controls.Add(fields);
        fields.Accepted+=()=>{if(additionLibrary==null)DialogResult=DialogResult.OK;else AdditionTask=SaveAddition();};fields.Cancelled+=()=>DialogResult=DialogResult.Cancel;
    }
    internal void EnableAdditionUndo(Library library,bool note)
    {
        additionLibrary=library;additions=new(library.Root);textAddition=note;
        var footer=new TableLayoutPanel{Dock=DockStyle.Bottom,Height=70,ColumnCount=2,RowCount=2,Padding=new(4)};
        footer.ColumnStyles.Add(new(SizeType.Percent,50));footer.ColumnStyles.Add(new(SizeType.Percent,50));footer.RowStyles.Add(new(SizeType.Absolute,26));footer.RowStyles.Add(new(SizeType.Percent,100));
        additionStatus=new(){Dock=DockStyle.Fill,Text="Enter details, then Create. Undo is available until you close this window.",AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft};
        footer.Controls.Add(additionStatus,0,0);footer.SetColumnSpan(additionStatus,2);
        undo=new(){Dock=DockStyle.Fill,Enabled=false};close=new(){Dock=DockStyle.Fill};footer.Controls.Add(undo,0,1);footer.Controls.Add(close,1,1);Controls.Add(footer);
        additionKeys.Register(undo,"Undo addition",Keys.Control|Keys.Alt|Keys.Z,AdditionUndoPrompt.Hint);undo.Click+=(_,_)=>AdditionTask=UndoAddition();
        additionKeys.Register(close,"Close",Keys.Escape,AdditionUndoPrompt.CloseHint);close.Click+=(_,_)=>Close();
    }
    async Task SaveAddition()
    {
        if(adding||saved||additionLibrary==null)return;
        var value=Value.Copy();value.Date=DateTime.Today.ToString("yyyyMMdd");string? source=SelectedFile;
        if(!AdditionConfirmation.Confirm(this,additionLibrary.Root,[value])){additionStatus!.Text="Addition cancelled. Your entries are kept.";return;}
        adding=true;fields.CancelPending();fields.Enabled=close!.Enabled=false;additionStatus!.Text="Saving into the library…";
        try
        {
            string? indexError=await Task.Run(()=>
            {
                using var worker=new Library(additionLibrary.Root,additionLibrary.CachePath,additions!);
                worker.Add(value,source,textAddition?value.Details:null,refresh:false);
                try{worker.Refresh();return null;}catch(Exception ex){return ex.Message;}
            });
            saved=LibraryChanged=true;additionStatus.Text=indexError==null?"Added. Undo to correct details, or Close when finished.":"Saved; indexing needs Refresh: "+indexError;
        }
        catch(Exception ex){additionStatus.Text="Addition failed: "+ex.Message;}
        finally{adding=false;fields.Enabled=!saved;close.Enabled=true;undo!.Enabled=additions!.Latest!=null;}
    }
    internal async Task UndoAddition(bool confirm=true)
    {
        if(adding||additionLibrary==null||additions?.Latest is not {} batch||(confirm&&!AdditionUndoPrompt.Confirm(this,batch)))return;
        adding=true;undo!.Enabled=close!.Enabled=false;additionStatus!.Text="Undoing addition…";
        try
        {
            await Task.Run(()=>{using var worker=new Library(additionLibrary.Root,additionLibrary.CachePath,additions);additions.Undo(worker,batch);});
            saved=false;LibraryChanged=true;additionStatus.Text="Undone. Correct your entries and Create again.";
        }
        catch(Exception ex){additionStatus.Text="Undo stopped: "+ex.Message;}
        finally{adding=false;fields.Enabled=!saved;close.Enabled=true;undo.Enabled=additions.Latest!=null;}
    }
    internal bool ExecuteShortcut(Keys keys)=>additionKeys.Process(keys)||(fields.Enabled&&fields.ExecuteShortcut(keys));
    internal void SelectAttachment(string path)=>fields.SelectAttachment(path);
    protected override bool ProcessCmdKey(ref Message msg,Keys keyData)=>ExecuteShortcut(keyData)||base.ProcessCmdKey(ref msg,keyData);
    protected override void OnFormClosing(FormClosingEventArgs e){if(adding){e.Cancel=true;return;}base.OnFormClosing(e);if(!e.Cancel)fields.CancelPending();}
    protected override void Dispose(bool disposing){if(disposing)additionKeys.Dispose();base.Dispose(disposing);}
}
