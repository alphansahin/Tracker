namespace Tracker;

internal sealed class NewDocumentDialog : TrackerForm
{
    readonly TabControl tabs=new(){Dock=DockStyle.Fill,ShowToolTips=true};
    readonly FolderFileBrowser singleBrowser,bulkBrowser;
    readonly Panel singleHost=new(){Dock=DockStyle.Fill},bulkHost=new(){Dock=DockStyle.Fill};
    readonly DocumentImportSession singles,bulk;
    readonly DroppedDocumentsPanel dropped;
    readonly Label status=new(){Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,AutoEllipsis=true};
    readonly ShortcutHints shortcuts=new();
    readonly string root,cache,category;
    readonly Button close=new(){Dock=DockStyle.Fill};
    readonly Button undo=new(){Dock=DockStyle.Fill,Enabled=false};
    readonly AdditionUndoHistory additions;
    bool undone;
    public bool LibraryChanged=>AnyImported||SingleAdded||undone;
    RecordFields? singleFields,bulkFields;
    ImportDraft? currentSingle,currentBulk;
    CancellationTokenSource? operation;
    bool running,autofillSingle;
    string lastFolder;
    public bool AnyImported=>bulk.Entries.Any(entry=>entry.Imported)||dropped.AnyImported;
    public bool SingleAdded {get;private set;}
    public Record? SelectedRecord {get;private set;}
    public string? SelectedFile {get;private set;}
    internal string SourceFolder=>lastFolder;
    internal Task BatchTask {get;private set;}=Task.CompletedTask;
    internal FolderFileBrowser SingleBrowser=>singleBrowser;
    internal FolderFileBrowser BulkBrowser=>bulkBrowser;
    internal DocumentImportSession BulkSession=>bulk;
    internal DroppedDocumentsPanel DropQueue=>dropped;
    internal int SelectedTab=>tabs.SelectedIndex;
    FolderFileBrowser? ActiveBrowser=>tabs.SelectedIndex switch{0=>singleBrowser,1=>bulkBrowser,_=>null};
    string Caption(string text)=>category=="cabinets"?text.Replace("Documents","Cabinets").Replace("Document","Cabinet").Replace("documents","cabinets").Replace("document","cabinet"):text;
    public NewDocumentDialog(string libraryRoot,string indexPath,string defaultCategory="documents",string? initialFolder=null,IEnumerable<string>? droppedFiles=null,AdditionUndoHistory? additions=null)
    {
        root=libraryRoot;cache=indexPath;category=defaultCategory;singles=new(category,"Single");bulk=new(category,"Bulk");
        this.additions=additions??new(libraryRoot);this.additions.RequireRoot(libraryRoot);
        singleBrowser=new(false);bulkBrowser=new(true,defaultPdfOnly:category!="cabinets");
        dropped=new(libraryRoot,indexPath,[],category,this.additions);
        lastFolder=initialFolder!=null&&Directory.Exists(initialFolder)?initialFolder:ImportLocations.Find(libraryRoot,category);
        Text=category=="cabinets"?"New cabinet":"New document";Width=1320;Height=860;MinimumSize=new(1050,720);StartPosition=FormStartPosition.CenterParent;
        var footer=new TableLayoutPanel{Dock=DockStyle.Bottom,Height=36,ColumnCount=3,Padding=new(4)};footer.ColumnStyles.Add(new(SizeType.Percent,100));footer.ColumnStyles.Add(new(SizeType.Absolute,220));footer.ColumnStyles.Add(new(SizeType.Absolute,145));footer.Controls.Add(status);footer.Controls.Add(undo);footer.Controls.Add(close);
        Controls.Add(tabs);Controls.Add(footer);
        shortcuts.Register(undo,"Undo addition",Keys.Control|Keys.Alt|Keys.Z,AdditionUndoPrompt.Hint);undo.Click+=(_,_)=>BatchTask=UndoAddition();UpdateUndo();
        shortcuts.Register(close,"Close",Keys.Escape,AdditionUndoPrompt.CloseHint);close.Click+=(_,_)=>{if(running)Stop();else if(dropped.IsRunning)dropped.Stop();else Close();};
        void AddPage(string name,FolderFileBrowser browser,Panel host,bool batch)
        {
            var page=new TabPage(name){ToolTipText=batch?$"Queue and edit several {category} (Alt+2)":$"Add one {(category=="cabinets"?"cabinet":"document")} using the folder and file browser (Alt+1)"};tabs.TabPages.Add(page);
            var split=new SplitContainer{Dock=DockStyle.Fill,Size=new(1250,700),SplitterDistance=565,Panel1MinSize=350,Panel2MinSize=480};split.Panel1.Controls.Add(browser);split.Panel2.Controls.Add(host);page.Controls.Add(split);
            browser.FolderChanged+=folder=>{if(ReferenceEquals(browser,ActiveBrowser)){lastFolder=folder;try{ImportLocations.Remember(root,category,folder);}catch(Exception ex){status.Text="Could not remember source folder: "+ex.Message;}}UpdateStatus();};
            if(batch)
            {
                var bar=new TableLayoutPanel{Dock=DockStyle.Bottom,Height=42,ColumnCount=5};
                for(int i=0;i<5;i++)bar.ColumnStyles.Add(new(SizeType.Percent,20));page.Controls.Add(bar);
                void Action(string name,Keys keys,string hint,Action action){var button=new Button{Dock=DockStyle.Fill,Margin=new(3)};shortcuts.Register(button,name,keys,Caption(hint));button.Click+=(_,_)=>action();bar.Controls.Add(button);}
                Action("Check all",Keys.Control|Keys.Shift|Keys.A,"Check all files in the displayed folder",()=>bulkBrowser.SetAllChecked(true));
                Action("Uncheck all",Keys.Control|Keys.Shift|Keys.U,"Uncheck all queued files across folders",()=>{foreach(var draft in bulk.Entries)draft.Checked=false;bulkBrowser.UpdateStatuses();UpdateStatus();});
                Action("Autofill checked",Keys.Control|Keys.Shift|Keys.F,"Read up to 10 initial PDF pages, leaving the last 2 (at least 1 page) and suggest metadata for checked files; keep manual edits",()=>BatchTask=RunBatch(false));
                Action("Apply fields…",Keys.Control|Keys.Shift|Keys.E,"Copy chosen metadata fields from the displayed file to checked files",ApplyCommonFields);
                Action("Create checked",Keys.Control|Keys.Shift|Keys.S,"Copy checked files and metadata into the current library",()=>BatchTask=RunBatch(true));
            }
        }
        AddPage(category=="cabinets"?"Single cabinet":"Single document",singleBrowser,singleHost,false);AddPage("Bulk import",bulkBrowser,bulkHost,true);
        var dropPage=new TabPage("Drag and drop"){ToolTipText=$"Queue {category} from different folders by dragging files onto the list (Alt+3)"};dropPage.Controls.Add(dropped);tabs.TabPages.Add(dropPage);
        dropped.StateChanged+=()=>{UpdateUndo();if(tabs.SelectedIndex==2){status.Text=dropped.StatusText;close.Text=dropped.IsRunning?"Stop (Esc)":"Close (Esc)";}};
        tabs.Selecting+=(_,e)=>{if(running||dropped.IsRunning)e.Cancel=true;};
        singleBrowser.FileSelected+=SelectSingle;bulkBrowser.FileSelected+=SelectBulk;
        bulkBrowser.IsChecked=file=>bulk.Get(file).Checked;bulkBrowser.FileStatus=file=>bulk.Get(file).Status;
        bulkBrowser.FileChecked+=(file,isChecked)=>{var draft=bulk.Get(file);draft.Checked=isChecked&&!draft.Imported;if(draft.Imported)bulkBrowser.UpdateStatuses();UpdateStatus();};
        tabs.SelectedIndexChanged+=(_,_)=>
        {
            if(running)return;
            FlushSingle();FlushBulk();var browser=ActiveBrowser;
            if(browser!=null&&browser.CurrentFolder!=lastFolder)browser.Navigate(lastFolder);UpdateStatus();
        };
        shortcuts.Add(Keys.Alt|Keys.D1,()=>tabs.SelectedIndex=0);shortcuts.Add(Keys.Alt|Keys.D2,()=>tabs.SelectedIndex=1);
        shortcuts.Add(Keys.Alt|Keys.D3,()=>tabs.SelectedIndex=2);
        foreach(Keys keys in new[]{Keys.Control|Keys.L,Keys.Alt|Keys.G,Keys.Alt|Keys.Up,Keys.Alt|Keys.O,Keys.Alt|Keys.R,Keys.F5})shortcuts.Add(keys,()=>ActiveBrowser?.ExecuteShortcut(keys));
        singleFields=MakeFields(new Record{Category=category,Author="",Source="Internet",Year=DateTime.Today.Year.ToString(),AddedVia="Single"},null,true,[]);singleHost.Controls.Add(singleFields);
        bulkHost.Controls.Add(new Label{Dock=DockStyle.Fill,Text="Select a file to edit its details. Check files to queue them for import.",TextAlign=ContentAlignment.MiddleCenter,Padding=new(20)});
        if(droppedFiles!=null){dropped.QueueFiles(droppedFiles);tabs.SelectedIndex=2;}
        Shown+=(_,_)=>{if(tabs.SelectedIndex!=2)singleBrowser.Navigate(lastFolder);};
    }
    RecordFields MakeFields(Record value,string? file,bool single,IEnumerable<string> edited)
    {
        var fields=new RecordFields(value,true,file,showBrowse:false,showActions:single,protectedFields:edited,lockCategory:category=="cabinets");
        if(single)
        {
            fields.Accepted+=()=>BatchTask=AddSingle(fields);
            fields.Cancelled+=()=>Close();
        }
        return fields;
    }
    void FlushSingle()
    {
        if(singleFields==null)return;autofillSingle=singleFields.AutofillEnabled;
        if(currentSingle!=null){currentSingle.Value=singleFields.ReadDraft().Copy();currentSingle.EditedFields=singleFields.EditedFields.ToHashSet();}
    }
    void FlushBulk()
    {
        if(bulkFields==null||currentBulk==null)return;currentBulk.Value=bulkFields.ReadDraft().Copy();currentBulk.EditedFields=bulkFields.EditedFields.ToHashSet();
    }
    void SelectSingle(string file)
    {
        if(running||currentSingle?.SourceFile==file)return;
        Record? initial=currentSingle==null?singleFields?.ReadDraft():null;
        string[] initiallyEdited=currentSingle==null?singleFields?.EditedFields.ToArray()??[]:[];
        FlushSingle();singleFields?.Dispose();singleHost.Controls.Clear();currentSingle=singles.Get(file);
        if(initial!=null)DocumentImportSession.ApplyShared([currentSingle],initial,initiallyEdited);
        singleFields=MakeFields(currentSingle.Value,file,true,currentSingle.EditedFields);singleHost.Controls.Add(singleFields);singleFields.AutofillEnabled=autofillSingle;singleFields.Enabled=!currentSingle.Imported;UpdateStatus();
    }
    void SelectBulk(string file)
    {
        if(running||currentBulk?.SourceFile==file)return;
        FlushBulk();ShowBulk(bulk.Get(file));
    }
    void ShowBulk(ImportDraft draft)
    {
        bulkFields?.Dispose();bulkHost.Controls.Clear();currentBulk=draft;
        bulkFields=MakeFields(draft.Value,draft.SourceFile,false,draft.EditedFields);bulkFields.Enabled=!draft.Imported;bulkHost.Controls.Add(bulkFields);UpdateStatus();
    }
    void UpdateStatus()
    {
        UpdateUndo();
        if(running)return;
        if(tabs.SelectedIndex==2){status.Text=dropped.StatusText;return;}
        status.Text=tabs.SelectedIndex==0?(currentSingle?.SourceFile??$"Select a file from the folder tree and file list. Alt+1: Single {(category=="cabinets"?"cabinet":"document")}; Alt+2: Bulk import; Alt+3: Drag and drop."):
            $"{bulk.Entries.Count(d=>d.Checked&&!d.Imported):N0} checked across folders • {bulk.Entries.Count(d=>d.Imported):N0} added • "+(currentBulk?.Status??"Select files and review their details before Create checked.");
    }
    void ApplyCommonFields()
    {
        if(running||currentBulk==null)return;FlushBulk();
        using var dialog=new TrackerForm{Text="Apply fields to checked files",Width=470,Height=450,StartPosition=FormStartPosition.CenterParent,KeyPreview=true};
        var list=new CheckedListBox{Dock=DockStyle.Fill,CheckOnClick=true};list.Items.AddRange(DocumentImportSession.SharedFields.Where(field=>category!="cabinets"||field!="Category").ToArray());
        var intro=new Label{Dock=DockStyle.Top,Height=55,Text=Caption("Choose which values from the displayed document to copy to checked files. Unchecked fields are kept."),Padding=new(8)};
        var apply=new Button{Dock=DockStyle.Bottom,Height=36};var cancel=new Button{Dock=DockStyle.Bottom,Height=36,DialogResult=DialogResult.Cancel};
        using var keys=new ShortcutHints();keys.Register(apply,"Apply",Keys.Control|Keys.Enter,"Copy only the selected fields to checked files",dispatch:false);keys.Register(cancel,"Cancel",Keys.Escape,"Close without copying fields",dispatch:false);
        apply.Click+=(_,_)=>{DocumentImportSession.ApplyShared(bulk.Entries.Where(d=>d.Checked),currentBulk.Value,list.CheckedItems.Cast<string>().ToArray());dialog.DialogResult=DialogResult.OK;};dialog.AcceptButton=apply;dialog.CancelButton=cancel;dialog.Controls.Add(list);dialog.Controls.Add(intro);dialog.Controls.Add(apply);dialog.Controls.Add(cancel);
        dialog.KeyDown+=(_,e)=>{if(e.Control&&e.KeyCode==Keys.Enter){e.SuppressKeyPress=true;apply.PerformClick();}};
        if(dialog.ShowDialog(this)==DialogResult.OK){ShowBulk(currentBulk);bulkBrowser.UpdateStatuses();}
    }
    async Task RunBatch(bool import)
    {
        if(running)return;FlushBulk();var selected=bulk.Entries.Where(d=>d.Checked&&!d.Imported).ToArray();
        if(selected.Length==0){status.Text="Check the files you want to process first.";return;}
        if(import&&!AdditionConfirmation.Confirm(this,root,selected.Select(d=>d.Value))){status.Text="Addition cancelled. Your entries are kept.";return;}
        bulkFields?.CancelPending();bulkFields?.Dispose();bulkFields=null;bulkHost.Controls.Clear();
        running=true;UpdateUndo();tabs.Enabled=false;close.Text="Stop (Esc)";operation=new();var token=operation.Token;
        var currentOperation=operation;
        var progress=new Progress<string>(message=>UiThread.Run(this,()=>{if(running&&operation==currentOperation)status.Text=message;}));
        try
        {
            await Task.Run(()=>{if(import)DocumentImportSession.Import(selected,root,cache,token,progress,additions);else DocumentImportSession.Autofill(selected,token,progress);});
            UiThread.Run(this,()=>status.Text=import?$"Batch finished: {selected.Count(d=>d.Imported)} added; {selected.Count(d=>!d.Imported)} not added. Hover a file's status for details.":"Autofill complete. Select each checked file to review/edit suggestions before Create checked.");
        }
        catch(OperationCanceledException){UiThread.Run(this,()=>status.Text="Stopped. Completed imports were kept; remaining files can be resumed.");}
        catch(Exception ex){UiThread.Run(this,()=>status.Text="Batch stopped: "+ex.Message);}
        finally
        {
            UiThread.Run(this,()=>
            {
                running=false;UpdateUndo();tabs.Enabled=true;close.Text="Close (Esc)";operation=null;bulkBrowser.UpdateStatuses();
                string outcome=status.Text;if(currentBulk!=null)ShowBulk(currentBulk);status.Text=outcome;
            });
            currentOperation.Dispose();
        }
    }
    void UpdateUndo()=>undo.Enabled=!running&&!dropped.IsRunning&&additions.Latest!=null;
    internal async Task UndoAddition(bool confirm=true)
    {
        if(running||dropped.IsRunning||additions.Latest is not {} batch||(confirm&&!AdditionUndoPrompt.Confirm(this,batch)))return;
        FlushSingle();FlushBulk();running=true;UpdateUndo();tabs.Enabled=close.Enabled=false;status.Text="Undoing addition…";
        try
        {
            var records=await Task.Run(()=>{using var worker=new Library(root,cache,additions);return additions.Undo(worker,batch);});
            ApplyUndone(records);status.Text="Addition undone. Your entries are kept: complete the details and create again.";
        }
        catch(Exception ex){status.Text="Undo stopped: "+ex.Message;}
        finally{running=false;tabs.Enabled=close.Enabled=true;UpdateUndo();}
    }
    internal void ApplyUndone(IReadOnlyList<Record> records)
    {
        undone=true;var ids=records.Select(r=>r.Id).ToHashSet(StringComparer.Ordinal);
        foreach(var draft in singles.Entries.Concat(bulk.Entries).Where(d=>ids.Contains(d.Value.Id)))
        {draft.Imported=false;draft.Checked=true;draft.Status="Undone — review details before adding again";}
        if(SelectedRecord!=null&&ids.Contains(SelectedRecord.Id)){SingleAdded=false;SelectedRecord=null;}
        if(currentSingle!=null)singleFields!.Enabled=!currentSingle.Imported;
        if(currentBulk!=null)bulkFields!.Enabled=!currentBulk.Imported;
        bulkBrowser.UpdateStatuses();dropped.ApplyUndone(records);UpdateUndo();
    }
    void Stop(){operation?.Cancel();status.Text="Stopping after the current file…";}
    async Task AddSingle(RecordFields fields)
    {
        if(running||fields.SelectedFile==null||currentSingle?.Imported==true)return;
        string source=fields.SelectedFile;var value=fields.ReadDraft().Copy();value.Date=DateTime.Today.ToString("yyyyMMdd");fields.CancelPending();
        if(!AdditionConfirmation.Confirm(this,root,[value])){status.Text="Addition cancelled. Your entries are kept.";return;}
        running=true;UpdateUndo();tabs.Enabled=false;close.Text="Stop (Esc)";operation=new();var currentOperation=operation;bool complete=false;
        IProgress<string> progress=new Progress<string>(message=>UiThread.Run(this,()=>{if(operation==currentOperation&&running)status.Text=message;}));
        status.Text=Caption("Copying document into the library…");
        try
        {
            var result=await Task.Run(()=>
            {
                currentOperation.Token.ThrowIfCancellationRequested();using var worker=new Library(root,cache,additions);
                var saved=worker.Add(value,source,refresh:false,addedVia:"Single");string? indexError=null;
                try{worker.Refresh(progress.Report);}catch(Exception ex){indexError=ex.Message;}
                return (Saved:saved,IndexError:indexError);
            });
            UiThread.Run(this,()=>
            {
                SingleAdded=true;SelectedRecord=result.Saved;SelectedFile=source;
                if(currentSingle!=null){currentSingle.Imported=true;currentSingle.Status="Added to library";}
                complete=result.IndexError==null;
                if(!complete)status.Text=Caption("Document saved, but indexing failed. Use Refresh (F5) in the main window: ")+result.IndexError;
            });
        }
        catch(OperationCanceledException){UiThread.Run(this,()=>status.Text=Caption("Stopped before adding the document. Your entries are kept."));}
        catch(Exception ex){UiThread.Run(this,()=>status.Text=Caption("Document was not added. Your entries are kept; correct the problem and retry. ")+ex.Message);}
        finally
        {
            UiThread.Run(this,()=>{operation=null;running=false;UpdateUndo();tabs.Enabled=true;close.Text="Close (Esc)";if(currentSingle?.Imported==true)fields.Enabled=false;});
            currentOperation.Dispose();
        }
        if(complete)UiThread.Run(this,()=>status.Text="Added to the library. Use Undo addition to correct your entries, or Close when finished.");
    }
    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        if(running){Stop();e.Cancel=true;return;}if(dropped.IsRunning){dropped.Stop();e.Cancel=true;return;}singleFields?.CancelPending();bulkFields?.CancelPending();dropped.CancelPending();base.OnFormClosing(e);
    }
    protected override bool ProcessCmdKey(ref Message msg,Keys keyData)
    {
        if(running||dropped.IsRunning){if(keyData==Keys.Escape){if(running)Stop();else dropped.Stop();return true;}return base.ProcessCmdKey(ref msg,keyData);}
        if(tabs.SelectedIndex==2&&dropped.ExecuteShortcut(keyData))return true;
        return shortcuts.Process(keyData)||base.ProcessCmdKey(ref msg,keyData);
    }
    protected override void Dispose(bool disposing){if(disposing){operation?.Cancel();shortcuts.Dispose();}base.Dispose(disposing);}
    internal void SelectTab(int index)=>tabs.SelectedIndex=index;
    internal void CheckVisible()=>bulkBrowser.SetAllChecked(true);
    internal Task StartAutofill()=>BatchTask=tabs.SelectedIndex==2?dropped.StartAutofill():RunBatch(false);
    internal Task StartImport()=>BatchTask=tabs.SelectedIndex==2?dropped.StartImport():RunBatch(true);
    internal bool ExecuteShortcut(Keys keys)=>tabs.SelectedIndex==2&&dropped.ExecuteShortcut(keys)||shortcuts.Process(keys);
}



