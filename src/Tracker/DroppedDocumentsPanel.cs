namespace Tracker;

// An explicit file queue rather than a directory browser: sources may span drives/folders.
internal sealed class DroppedDocumentsPanel : UserControl
{
    readonly DocumentImportSession session;
    readonly string category;
    readonly SourceFileListView files=new(){Dock=DockStyle.Fill,View=View.Details,CheckBoxes=true,FullRowSelect=true,MultiSelect=false,HideSelection=false,ShowItemToolTips=true,AllowDrop=true};
    readonly Panel editorHost=new(){Dock=DockStyle.Fill};
    readonly Label status=new(){Dock=DockStyle.Fill,AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft};
    readonly TableLayoutPanel actions=new(){Dock=DockStyle.Bottom,Height=52,Padding=new(3),ColumnCount=5,RowCount=1};
    readonly ShortcutHints shortcuts=new();
    readonly string root,cache;
    readonly AdditionUndoHistory additions;
    RecordFields? fields;ImportDraft? current;
    bool updating,running;
    CancellationTokenSource? operation;
    internal Task BatchTask {get;private set;}=Task.CompletedTask;
    internal DocumentImportSession Session=>session;
    internal string[] DisplayedSources=>files.Items.Cast<ListViewItem>().Select(item=>(string)item.Tag!).ToArray();
    public bool AnyImported=>session.Entries.Any(d=>d.Imported);
    internal bool IsRunning=>running;
    internal string StatusText=>status.Text;
    internal event Action? StateChanged;
    internal static string[] AcceptedFiles(IEnumerable<string> paths)
    {
        var result=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach(string path in paths)
        {
            try
            {
                if(!File.Exists(path)||DocumentFiles.IsMetadataPath(path))continue;
                result.Add(Path.GetFullPath(path));
            }
            catch(ArgumentException){}catch(NotSupportedException){}catch(PathTooLongException){}
        }
        return result.ToArray();
    }
    string Caption(string text)=>category=="cabinets"?text.Replace("documents","cabinets").Replace("document","cabinet"):text;
    public DroppedDocumentsPanel(string libraryRoot,string indexPath,IEnumerable<string> sourceFiles,string defaultCategory="documents",AdditionUndoHistory? additions=null)
    {
        if(defaultCategory is not ("documents" or "cabinets"))throw new ArgumentException("Choose Documents or Cabinets.",nameof(defaultCategory));
        root=libraryRoot;cache=indexPath;category=defaultCategory;session=new(category,"Bulk");
        this.additions=additions??new(libraryRoot);this.additions.RequireRoot(libraryRoot);
        Dock=DockStyle.Fill;
        status.TextChanged+=(_,_)=>StateChanged?.Invoke();
        var split=new SplitContainer{Dock=DockStyle.Fill,Size=new(1250,700),SplitterDistance=565,Panel1MinSize=350,Panel2MinSize=480};split.Panel1.Controls.Add(files);split.Panel2.Controls.Add(editorHost);
        var intro=new Label{Dock=DockStyle.Top,Height=38,Padding=new(6),Text="Drop more files onto this queue, review metadata or autofill, then Create checked. Source files remain unchanged."};
        Controls.Add(split);Controls.Add(intro);Controls.Add(actions);
        editorHost.Controls.Add(new Label{Dock=DockStyle.Fill,Text=Caption("Drop document files onto the list on the left. Files may come from different folders. Select a queued file to edit its metadata."),TextAlign=ContentAlignment.MiddleCenter,Padding=new(20)});
        files.Columns.Add("File",180);files.Columns.Add("Status",160);files.Columns.Add("Source path",450);
        QueueFiles(sourceFiles);
        void Over(object? sender,DragEventArgs e)=>e.Effect=!running&&e.Data?.GetDataPresent(DataFormats.FileDrop)==true&&(e.AllowedEffect&DragDropEffects.Copy)!=0?DragDropEffects.Copy:DragDropEffects.None;
        files.DragEnter+=Over;files.DragOver+=Over;
        files.DragDrop+=(_,e)=>{if(!running&&(e.AllowedEffect&DragDropEffects.Copy)!=0&&e.Data?.GetData(DataFormats.FileDrop) is string[] sources){var copied=sources.ToArray();BeginInvoke(new Action(()=>{if(!IsDisposed)QueueFiles(copied);}));}};
        files.SelectedIndexChanged+=(_,_)=>{if(!running&&files.SelectedItems.Count==1)SelectSource((string)files.SelectedItems[0].Tag!);};
        files.ItemChecked+=(_,e)=>{if(updating)return;var draft=session.Get((string)e.Item.Tag!);draft.Checked=e.Item.Checked&&!draft.Imported;if(draft.Imported)RefreshFiles();else UpdateStatus();};
        files.ItemActivate+=(_,_)=>OpenSelected();
        for(int i=0;i<5;i++)actions.ColumnStyles.Add(new(SizeType.Percent,20));
        void Action(string name,Keys key,string hint,Action action){var button=new Button{Dock=DockStyle.Fill,Margin=new(3)};shortcuts.Register(button,name,key,Caption(hint),newline:true);button.Click+=(_,_)=>action();actions.Controls.Add(button);}
        Action("Check all",Keys.Control|Keys.Shift|Keys.A,"Check all remaining dropped files",()=>SetChecked(true));
        Action("Uncheck all",Keys.Control|Keys.Shift|Keys.U,"Uncheck the dropped files",()=>SetChecked(false));
        Action("Autofill checked",Keys.Control|Keys.Shift|Keys.F,"Suggest metadata and copy text from up to 10 initial PDF pages, leaving the last 2 (at least 1 page); keep manual edits",()=>BatchTask=RunBatch(false));
        Action("Apply fields…",Keys.Control|Keys.Shift|Keys.E,"Copy chosen metadata fields from this document to checked documents",ApplyFields);
        Action("Create checked",Keys.Control|Keys.Shift|Keys.S,"Copy checked documents to the library using today's date folder",()=>BatchTask=RunBatch(true));
        UpdateStatus();
    }
    internal void QueueFiles(IEnumerable<string> sourceFiles)
    {
        if(running)return;
        var existing=DisplayedSources.ToHashSet(StringComparer.OrdinalIgnoreCase);updating=true;files.BeginUpdate();
        try
        {
            foreach(string source in AcceptedFiles(sourceFiles))
            {
                if(!existing.Add(source))continue;session.Get(source).Checked=true;
                var item=new ListViewItem(Path.GetFileName(source)){Tag=source,Checked=true,ToolTipText=source+"\nDouble-click or press Enter to open the source file."};item.SubItems.Add("Not added");item.SubItems.Add(source);files.Items.Add(item);
            }
        }
        finally{files.EndUpdate();updating=false;}
        if(current==null&&files.Items.Count>0){files.Items[0].Selected=true;SelectSource((string)files.Items[0].Tag!);}
        UpdateStatus();
    }
    void Flush(){if(fields!=null&&current!=null){current.Value=fields.ReadDraft().Copy();current.Value.Category=category;current.EditedFields=fields.EditedFields.ToHashSet();}}
    internal void SelectSource(string source)
    {
        if(running||current?.SourceFile==source)return;
        Flush();fields?.CancelPending();fields?.Dispose();editorHost.Controls.Clear();current=session.Get(source);
        fields=new(current.Value,true,current.SourceFile,showBrowse:false,showActions:false,protectedFields:current.EditedFields,lockCategory:true){Enabled=!current.Imported};editorHost.Controls.Add(fields);UpdateStatus();
    }
    void UpdateStatus(){if(!running)status.Text=$"{session.Entries.Count(d=>d.Checked&&!d.Imported):N0} checked • {session.Entries.Count(d=>d.Imported):N0} added • "+(current?.Status??Caption("Review files before creating documents."));}
    void RefreshFiles()
    {
        updating=true;
        try{foreach(ListViewItem item in files.Items){var draft=session.Get((string)item.Tag!);item.Checked=draft.Checked&&!draft.Imported;item.SubItems[1].Text=draft.Status;item.ToolTipText=draft.SourceFile+"\n"+draft.Status+"\nDouble-click or press Enter to open the source file.";}}
        finally{updating=false;}
        UpdateStatus();
    }
    internal void SetChecked(bool value){if(running)return;foreach(var draft in session.Entries)draft.Checked=value&&!draft.Imported;RefreshFiles();}
    void OpenSelected()
    {
        if(files.SelectedItems.Count!=1)return;string source=(string)files.SelectedItems[0].Tag!;
        try{if(!File.Exists(source))throw new FileNotFoundException("Source file is unavailable.",source);System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(source){UseShellExecute=true,Verb="open"});}
        catch(Exception ex){status.Text="Cannot open source: "+ex.Message;}
    }
    void ApplyFields()
    {
        if(running||current==null)return;Flush();
        using var dialog=new TrackerForm{Text=Caption("Apply fields to checked documents"),Width=470,Height=450,StartPosition=FormStartPosition.CenterParent,KeyPreview=true};
        var list=new CheckedListBox{Dock=DockStyle.Fill,CheckOnClick=true};list.Items.AddRange(DocumentImportSession.SharedFields.Where(field=>field!="Category").ToArray());
        var apply=new Button{Dock=DockStyle.Bottom,Height=36};var cancel=new Button{Dock=DockStyle.Bottom,Height=36,DialogResult=DialogResult.Cancel};
        using var keys=new ShortcutHints();keys.Register(apply,"Apply",Keys.Control|Keys.Enter,Caption("Copy only chosen fields to checked documents"),dispatch:false);keys.Register(cancel,"Cancel",Keys.Escape,"Keep existing metadata",dispatch:false);
        apply.Click+=(_,_)=>{DocumentImportSession.ApplyShared(session.Entries.Where(d=>d.Checked),current.Value,list.CheckedItems.Cast<string>().ToArray());dialog.DialogResult=DialogResult.OK;};dialog.AcceptButton=apply;dialog.CancelButton=cancel;
        dialog.KeyDown+=(_,e)=>{if(e.Control&&e.KeyCode==Keys.Enter){e.SuppressKeyPress=true;apply.PerformClick();}};
        dialog.Controls.Add(list);dialog.Controls.Add(new Label{Dock=DockStyle.Top,Height=50,Padding=new(8),Text=Caption("Choose fields to copy from the selected document. Unchecked fields are retained.")});dialog.Controls.Add(apply);dialog.Controls.Add(cancel);
        if(dialog.ShowDialog(this)==DialogResult.OK){var source=current.SourceFile;current=null;SelectSource(source);}
    }
    internal Task StartImport()=>BatchTask=RunBatch(true);
    internal Task StartAutofill()=>BatchTask=RunBatch(false);
    async Task RunBatch(bool import)
    {
        if(running)return;Flush();var selected=session.Entries.Where(d=>d.Checked&&!d.Imported).ToArray();if(selected.Length==0){UpdateStatus();return;}
        if(import&&!AdditionConfirmation.Confirm(FindForm()!,root,selected.Select(d=>d.Value))){status.Text="Addition cancelled. Your entries are kept.";StateChanged?.Invoke();return;}
        fields?.CancelPending();fields?.Dispose();fields=null;editorHost.Controls.Clear();
        running=true;files.Enabled=actions.Enabled=false;operation=new();var active=operation;
        status.Text=import?Caption("Adding checked documents…"):"Reading checked files…";StateChanged?.Invoke();
        IProgress<string> progress=new Progress<string>(message=>UiThread.Run(this,()=>{if(running&&operation==active)status.Text=message;}));
        string outcome="";
        try
        {
            await Task.Run(()=>{if(import)DocumentImportSession.Import(selected,root,cache,active.Token,progress,additions);else DocumentImportSession.Autofill(selected,active.Token,progress);});
            outcome=import?$"Batch finished: {selected.Count(d=>d.Imported):N0} added; {selected.Count(d=>!d.Imported):N0} not added. Hover Status for details.":"Autofill complete. Review metadata before Create checked.";
        }
        catch(OperationCanceledException){outcome="Stopped. Completed imports were retained; remaining files can be resumed.";}
        catch(Exception ex){outcome="Batch stopped: "+ex.Message;}
        finally
        {
            UiThread.Run(this,()=>{running=false;operation=null;files.Enabled=actions.Enabled=true;var source=current?.SourceFile;current=null;if(source!=null)SelectSource(source);RefreshFiles();status.Text=outcome;StateChanged?.Invoke();});active.Dispose();
        }
    }
    internal void Stop(){operation?.Cancel();status.Text="Stopping after the current file…";}
    internal void ApplyUndone(IReadOnlyList<Record> records)
    {
        var ids=records.Select(r=>r.Id).ToHashSet(StringComparer.Ordinal);
        foreach(var draft in session.Entries.Where(d=>ids.Contains(d.Value.Id)))
        {draft.Imported=false;draft.Checked=true;draft.Status="Undone — review details before adding again";}
        if(current!=null&&fields!=null)fields.Enabled=!current.Imported;
        RefreshFiles();UpdateStatus();StateChanged?.Invoke();
    }
    internal void CancelPending()=>fields?.CancelPending();
    internal bool ExecuteShortcut(Keys keys)=>!running&&shortcuts.Process(keys);
    protected override bool ProcessCmdKey(ref Message msg,Keys keyData)
    {
        if(running){if(keyData==Keys.Escape){Stop();return true;}return base.ProcessCmdKey(ref msg,keyData);}
        return shortcuts.Process(keyData)||base.ProcessCmdKey(ref msg,keyData);
    }
    protected override void Dispose(bool disposing){if(disposing){operation?.Cancel();shortcuts.Dispose();status.Dispose();}base.Dispose(disposing);}
}

