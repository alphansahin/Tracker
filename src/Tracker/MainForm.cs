using System.Diagnostics;
namespace Tracker;

public sealed partial class MainForm : TrackerForm
{
    Library? library;
    int interactionDepth;
    bool refreshing;
    FileSystemWatcher? watcher;
    RefreshSchedule schedule=new(Environment.TickCount64);
    readonly CancellationTokenSource lifetime=new();
    FolderMap map=new(); string mapHash=""; bool mapDirty,loadingTree,busy,closing,closeReady,previewMode;
    readonly TreeView tree=new(){Dock=DockStyle.Fill,HideSelection=false,LabelEdit=true,AllowDrop=true};
    sealed class ResultsGrid:DataGridView
    {
        internal string CategoryName="documents";
        internal bool CheckHeaderDirty=true;
        internal CheckState CachedCheckHeaderState;
        internal List<Record> Items=[];public ResultsGrid(){DoubleBuffered=true;}
        internal void TestMouseClick(int column,int row)=>OnCellMouseClick(new DataGridViewCellMouseEventArgs(column,row,4,4,new MouseEventArgs(MouseButtons.Left,1,4,4,0)));
        internal void TestHeaderClick(int column,MouseButtons button=MouseButtons.Left)=>OnColumnHeaderMouseClick(new DataGridViewCellMouseEventArgs(column,-1,4,4,new MouseEventArgs(button,1,4,4,0)));
        internal void TestCheckKeys(Keys keys)=>OnKeyDown(new KeyEventArgs(keys));
        internal void TestDrop(IDataObject data)=>OnDragDrop(new DragEventArgs(data,0,0,0,DragDropEffects.Copy,DragDropEffects.Copy));
        internal void TestPdfDrag(int column,int row)
        {
            var cell=GetCellDisplayRectangle(column,row,false);int x=cell.Left+8,y=cell.Top+cell.Height/2;
            OnMouseDown(new MouseEventArgs(MouseButtons.Left,1,x,y,0));
            OnMouseMove(new MouseEventArgs(MouseButtons.Left,0,x+SystemInformation.DragSize.Width+8,y,0));
            OnMouseUp(new MouseEventArgs(MouseButtons.Left,1,x,y,0));
        }
        internal void TestCopyFeedback(DragDropEffects effect)=>OnGiveFeedback(new GiveFeedbackEventArgs(effect,true));
        internal DragAction TestCopyQuery(int keys=0,bool escape=false)
        {var args=new QueryContinueDragEventArgs(keys,escape,(keys&1)!=0?DragAction.Continue:DragAction.Drop);OnQueryContinueDrag(args);return args.Action;}
    }
    ResultsGrid grid=new ResultsGrid(){Dock=DockStyle.Fill,ReadOnly=false,VirtualMode=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,AutoGenerateColumns=false,SelectionMode=DataGridViewSelectionMode.FullRowSelect,MultiSelect=true,RowHeadersVisible=false};
    bool replacingRows;
    FormWindowState lastVisibleWindowState=FormWindowState.Normal;
    readonly TabControl tabs=new(){Dock=DockStyle.Top,Height=30};
    readonly TextBox search=new SingleLineMetadataBox(){Anchor=AnchorStyles.Left|AnchorStyles.Right,Margin=Padding.Empty,PlaceholderText="Filter metadata (Enter)"};
    readonly TextBox details=new(){Dock=DockStyle.Fill,Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Vertical};
    readonly ToolStripStatusLabel status=new(){Spring=true,TextAlign=ContentAlignment.MiddleLeft};
    bool activeFolder;
    bool restoringView;
    string previousCategory="documents";
    readonly Dictionary<string,string> categorySearches=[];
    readonly ToolTip hints=new(){AutoPopDelay=30000,InitialDelay=350,ReshowDelay=100,ShowAlways=true};
    readonly ShortcutHints shortcuts=new();
    bool UseActiveFolder=>Category=="documents"&&activeFolder;
    readonly Button showAll=new(){Text="Show all contents",Dock=DockStyle.Fill,Margin=new(3,0,3,4)};
    readonly Button expandTree=new(){Dock=DockStyle.Fill,Margin=new(3,0,3,3)},collapseTree=new(){Dock=DockStyle.Fill,Margin=new(3,0,3,3)};
    readonly Label viewMode=new(){Dock=DockStyle.Top,Height=26,AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft,Padding=new(6,0,0,0)};
    readonly ToolStrip tools=new(){GripStyle=ToolStripGripStyle.Hidden};
    readonly ToolStripDropDownButton libraryMenu=new("Library"){AccessibleName="Library",ToolTipText="Create a library, open an existing library, or show its folder (Alt+L)"};
    readonly Panel work=new(){Dock=DockStyle.Fill};
    readonly ToolStripStatusLabel libraryLocation=new(){AutoSize=false,Text="Library: (none selected)",TextAlign=ContentAlignment.MiddleRight,Width=180};
    readonly System.Windows.Forms.Timer timer=new(){Interval=1000};
    readonly HashSet<string> checks=new(StringComparer.Ordinal);
    List<Record> rows=[]; string sortField="Date"; bool sortAscending=false;
    sealed record TreeTag(FolderNode Folder,string Kind="branch",int Index=-1);
    static string Key(Record r)=>r.MetadataPath+"|"+r.Id;
    string Category=>Library.Categories[Math.Max(0,tabs.SelectedIndex)];
    Record? Selected=>grid.CurrentCell!=null && grid.CurrentCell.RowIndex<rows.Count ? rows[grid.CurrentCell.RowIndex] : null;
    TreeTag? SelectedTag=>EffectiveTreeSelection?.Tag as TreeTag;

    public MainForm(string? initial)
    {
        Text=BuildInfo.DisplayName; Width=1440; Height=900; MinimumSize=new(900,600); KeyPreview=true;
        var bar=new StatusStrip{ShowItemToolTips=true};bar.Items.Add(status);bar.Items.Add(listProgress);bar.Items.Add(libraryLocation);Controls.Add(work);Controls.Add(bar);Controls.Add(tools);
        bar.SizeChanged+=(_,_)=>FitLibraryStatus();libraryLocation.TextChanged+=(_,_)=>FitLibraryStatus();
        void Tool(string title,Action action,Keys shortcut,string description,bool right=false)
        {var b=new ToolStripButton{Alignment=right?ToolStripItemAlignment.Right:ToolStripItemAlignment.Left};b.Click+=(_,_)=>Attempt(action);shortcuts.Register(b,title,shortcut,description,()=>Attempt(action));tools.Items.Add(b);}
        tools.Items.Add(libraryMenu);
        libraryMenu.DropDown.ShowItemToolTips=true;
        void LibraryCommand(string title,Keys key,string description,Action action)
        {var item=new ToolStripMenuItem();item.Click+=(_,_)=>Attempt(action);shortcuts.Register(item,title,key,description,()=>Attempt(action));libraryMenu.DropDownItems.Add(item);}
        LibraryCommand("New library…",Keys.Control|Keys.Shift|Keys.L,"Create a new named library in a location you choose",CreateLibrary);
        LibraryCommand("Open existing library…",Keys.Control|Keys.O,"Open an existing Tracker library, with JSON document metadata",ChooseLibrary);
        libraryMenu.DropDownItems.Add(new ToolStripSeparator());
        LibraryCommand("Show library folder",Keys.Control|Keys.Shift|Keys.O,"Open the current library folder in File Explorer",ShowLibraryFolder);
        libraryMenu.DropDownOpening+=(_,_)=>{foreach(var item in libraryMenu.DropDownItems.OfType<ToolStripMenuItem>())if(item.AccessibleName=="Show library folder")item.Enabled=library!=null;};
        shortcuts.Add(Keys.Alt|Keys.L,()=>libraryMenu.ShowDropDown());
        tools.Items.Add(new ToolStripSeparator());
        Tool("New document",()=>NewRecord("documents",false),Keys.Control|Keys.N,"Copy a document into the current library and enter its details");Tool("New recording",NewRecording,Keys.Control|Keys.Shift|Keys.R,"Record audio and save it in the current library");
        Tool("New cabinet",()=>NewRecord("cabinets",false),Keys.Control|Keys.Shift|Keys.C,"Add a cabinet attachment");
        var textRecords=new ToolStripSplitButton{ Name="NewTextRecord",DisplayStyle=ToolStripItemDisplayStyle.Text };
        void NewNote()=>Attempt(()=>NewRecord("documents",true));
        textRecords.ButtonClick+=(_,_)=>NewNote();
        shortcuts.Register(textRecords,"New note",Keys.Control|Keys.Shift|Keys.N,"Create a text note; use the arrow menu for New chronicle",NewNote);
        textRecords.DropDown.ShowItemToolTips=true;
        var noteItem=new ToolStripMenuItem("New note")
        {
            AccessibleName="New note",ShortcutKeyDisplayString=ShortcutHints.Text(Keys.Control|Keys.Shift|Keys.N),
            ToolTipText="Create a text note (Ctrl+Shift+N)",AccessibleDescription="Create a text note (Ctrl+Shift+N)"
        };
        noteItem.Click+=(_,_)=>NewNote();textRecords.DropDownItems.Add(noteItem);
        var chronicleItem=new ToolStripMenuItem();
        void NewChronicle()=>Attempt(()=>NewRecord("chronicles",true));
        chronicleItem.Click+=(_,_)=>NewChronicle();
        shortcuts.Register(chronicleItem,"New chronicle",Keys.Control|Keys.Shift|Keys.J,"Create a chronicle entry",NewChronicle);
        textRecords.DropDownItems.Add(chronicleItem);tools.Items.Add(textRecords);
        Tool("Help",ShowHelp,Keys.F1,"Show instructions and keyboard shortcuts",true);Tool("Issues",ShowIssues,Keys.Control|Keys.I,"Review import problems and restore recoverable trash",true);Tool("Refresh",()=>_ = RefreshLibrary(),Keys.F5,"Check library files and update the search index",true);
        Tool("Settings",ShowSettings,Keys.Control|Keys.Oemcomma,"Set your default name, manage libraries, view file locations and About",true);
        var split=new SplitContainer{Size=new(1400,750),Dock=DockStyle.Fill,SplitterDistance=320,FixedPanel=FixedPanel.Panel1}; work.Controls.Add(split);
        var left=new TableLayoutPanel{Dock=DockStyle.Fill,RowCount=3,ColumnCount=1}; left.RowStyles.Add(new(SizeType.Absolute,78)); left.RowStyles.Add(new(SizeType.Percent,100)); left.RowStyles.Add(new(SizeType.Absolute,140)); split.Panel1.Controls.Add(left);
        var treeHeader=new TableLayoutPanel{Name="TreeVisibility",Dock=DockStyle.Fill,RowCount=2,ColumnCount=2,Margin=Padding.Empty};treeHeader.ColumnStyles.Add(new(SizeType.Percent,50));treeHeader.ColumnStyles.Add(new(SizeType.Percent,50));treeHeader.RowStyles.Add(new(SizeType.Absolute,34));treeHeader.RowStyles.Add(new(SizeType.Percent,100));
        left.Controls.Add(treeHeader,0,0);treeHeader.Controls.Add(showAll,0,0);treeHeader.SetColumnSpan(showAll,2);showAll.Dock=DockStyle.Fill;showAll.Click+=(_,_)=>ShowAllContents();var treeHost=new Panel{Dock=DockStyle.Fill};left.Controls.Add(treeHost,0,1);SetupTreeFilter(treeHost);
        var expandAll=expandTree;var collapseAll=collapseTree;
        treeHeader.Controls.Add(expandAll,0,1);treeHeader.Controls.Add(collapseAll,1,1);
        shortcuts.Register(expandAll,"Expand all",Keys.Control|Keys.Shift|Keys.X,"Expand every Active Folders branch and keyword group",true);shortcuts.Register(collapseAll,"Collapse all",Keys.Control|Keys.Shift|Keys.B,"Collapse the Active Folders tree while retaining the selected keyword filter",true);
        expandAll.Click+=(_,_)=>SetTreeExpansion(true);collapseAll.Click+=(_,_)=>SetTreeExpansion(false);
        shortcuts.Register(showAll,"Show all contents",Keys.Control|Keys.Shift|Keys.F,"Clear the current category's filter; in Documents, also leave the Active Folder view");
        var buttons=new TableLayoutPanel{Name="TreeActions",Dock=DockStyle.Fill,ColumnCount=3,RowCount=3,Margin=Padding.Empty};
        for(int i=0;i<3;i++){buttons.ColumnStyles.Add(new(SizeType.Percent,100f/3));buttons.RowStyles.Add(new(SizeType.Percent,100f/3));}left.Controls.Add(buttons,0,2);
        void TreeButton(string name,Action action,Keys key,string description,bool global=false)
        {var b=new Button{Dock=DockStyle.Fill,Margin=new(3)};b.Click+=(_,_)=>Attempt(action);shortcuts.Register(b,name,key,description+(global?"":"; shortcut applies while the tree has focus"),true,global);buttons.Controls.Add(b);}
        TreeButton("Branch",()=>AddBranch(false),Keys.Control|Keys.Insert,"Insert a root branch");TreeButton("Subbranch",()=>AddBranch(true),Keys.Insert,"Insert a child under the selected branch");TreeButton("Keyword",AddKeyword,Keys.Control|Keys.K,"Add a keyword entry: commas mean AND; separate entries mean OR");
        TreeButton("Rename",()=>tree.SelectedNode?.BeginEdit(),Keys.F2,"Rename the selected branch or keyword entry");TreeButton("Delete",DeleteNode,Keys.Delete,"Delete the selected tree item without deleting documents");TreeButton("Save",SaveMap,Keys.Control|Keys.S,"Save the Active Folders tree and keyword rules",true);
        TreeButton("Up",()=>MoveNode(-1),Keys.Control|Keys.Up,"Move the selected tree item up among its siblings");TreeButton("Down",()=>MoveNode(1),Keys.Control|Keys.Down,"Move the selected tree item down among its siblings");TreeButton("Reload map",ReloadMap,Keys.Control|Keys.R,"Reload the saved Active Folders map",true);
        var right=new SplitContainer{Size=new(1000,750),Dock=DockStyle.Fill,Orientation=Orientation.Horizontal,SplitterDistance=500}; split.Panel2.Controls.Add(right);
        var results=new Panel{Dock=DockStyle.Fill};resultsHost=results;resultGrids["documents"]=grid;right.Panel1.Controls.Add(results); results.Controls.Add(grid);
        var searchRow=new TableLayoutPanel{Name="SearchBar",Dock=DockStyle.Bottom,ColumnCount=3,RowCount=1,Height=search.PreferredHeight+4,Padding=new(3,0,3,0),Margin=Padding.Empty};searchRow.RowStyles.Add(new(SizeType.Percent,100));searchRow.ColumnStyles.Add(new(SizeType.Absolute,52));searchRow.ColumnStyles.Add(new(SizeType.Percent,100));searchRow.ColumnStyles.Add(new(SizeType.Absolute,82));
        searchRow.ColumnStyles[2].Width=110;
        searchRow.Controls.Add(new Label{Text="Filter:",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,Margin=Padding.Empty},0,0);searchRow.Controls.Add(search,1,0);var go=new Button{Anchor=AnchorStyles.Left|AnchorStyles.Right,Height=search.PreferredHeight,Margin=new(6,0,0,0)};go.Click+=(_,_)=>RunSearch();shortcuts.Register(go,"Filter",Keys.Enter,"Apply this Filter expression; Ctrl+Enter also applies it from anywhere",dispatch:false);shortcuts.Add(Keys.Control|Keys.Enter,()=>go.PerformClick());searchRow.Controls.Add(go,2,0);
        results.Controls.Add(searchRow);results.Controls.Add(viewMode); results.Controls.Add(tabs);
        foreach(string c in Library.Categories) tabs.TabPages.Add(char.ToUpper(c[0])+c[1..]);
        tabs.SelectedIndexChanged+=(_,_)=>
        {
            if(restoringView)return;
            categorySearches[previousCategory]=search.Text;previousCategory=Category;search.Text=categorySearches.GetValueOrDefault(Category,"");checks.Clear();RunSearch();
        };
        right.Panel2.Controls.Add(details);
        var recordActions=new TableLayoutPanel{Name="RecordActions",Dock=DockStyle.Bottom,Height=36,ColumnCount=3,RowCount=1,Margin=Padding.Empty};
        void RecordAction(string text,Action action,Keys key,string description)
        {
            recordActions.ColumnStyles.Add(new(SizeType.Percent,100f/3));var button=new Button{Dock=DockStyle.Fill,Margin=new(2)};button.Click+=(_,_)=>Attempt(action);shortcuts.Register(button,text,key,description);recordActions.Controls.Add(button);
        }
        RecordAction("Update details",EditSelected,Keys.Control|Keys.E,"Edit the selected document's metadata and review notes");RecordAction("Export checked",Export,Keys.Control|Keys.Shift|Keys.E,"Copy checked attachments to a chosen folder");RecordAction("Delete checked",Delete,Keys.Control|Keys.Shift|Keys.D,"Delete checked records after reviewing the deletion options");right.Panel2.Controls.Add(recordActions);
        shortcuts.Add(Keys.Control|Keys.F,()=>{search.Focus();search.SelectAll();});shortcuts.Add(Keys.F6,()=>SetActiveFolder(!activeFolder));
        SetupPdfCopyCommands();ConfigureResultGrid(grid,"documents");
        search.KeyDown+=(_,e)=>{if(e.KeyCode==Keys.Enter){e.SuppressKeyPress=true;RunSearch();}};
        hints.SetToolTip(search,KeywordRules.SearchHint);
        LoadIcons(); SetupTree();
        timer.Tick+=async(_,_)=>{ if(!refreshing && interactionDepth==0 && !OwnedForms.Any()&&schedule.Due(Environment.TickCount64)) await RefreshLibrary(false); }; timer.Start();
        Resize+=(_,_)=>{if(WindowState!=FormWindowState.Minimized)lastVisibleWindowState=WindowState;};
        Load+=(_,_)=>{if(!previewMode)MainWindowPlacement.Restore(this,AppContext.BaseDirectory);};
        Shown+=async(_,_)=>
        {
            if(previewMode)return;
            string? path=initial??LibraryLocation.Find(AppContext.BaseDirectory);
            if(path==null&&initial==null&&!File.Exists(LibraryLocation.SettingsPath(AppContext.BaseDirectory)))
            {try{path=LibraryLocation.CreateDefault(AppContext.BaseDirectory);}catch(IOException){}catch(UnauthorizedAccessException){}}
            if(path!=null&&Directory.Exists(path)) await OpenLibrary(path); else ChooseLibrary();
        };
        FormClosing+=async(_,e)=>
        {
            if(outgoingPdfDrag){e.Cancel=true;status.Text="Finish or cancel the file drag before closing Tracker.";return;}
            if(closing){e.Cancel=!closeReady;return;}
            if(busy){e.Cancel=true;status.Text="Please wait for the current library operation to finish.";return;}
            timer.Stop();if(!ConfirmMapSave()){e.Cancel=true;timer.Start();return;}
            Attempt(SaveViewState);if(!previewMode)Attempt(()=>MainWindowPlacement.Save(this,AppContext.BaseDirectory,lastVisibleWindowState==FormWindowState.Maximized));
            e.Cancel=true;closing=true;lifetime.Cancel();watcher?.Dispose();work.Enabled=tools.Enabled=false;status.Text="Finishing the library index…";
            // Let the background connection close before closing the final connection. SQLite can
            // then checkpoint the WAL into the portable database before the library is copied.
            while(refreshing)await Task.Delay(25);
            // All background activity has stopped; retry this library's pending
            // committed cleanup before releasing its final connection.
            try{await Task.Run(()=>library?.CleanupTemporaryDeletions());}catch(IOException){}catch(UnauthorizedAccessException){}
            library?.Dispose();closeReady=true;BeginInvoke(new Action(Close));
        };
    }
    void Attempt(Action action) { interactionDepth++;try {action();} catch(Exception ex) {MessageBox.Show(this,ex.Message,"Tracker",MessageBoxButtons.OK,MessageBoxIcon.Error);} finally{interactionDepth--;} }
    void LoadIcons()
    {
        int maxLevel=0;var pending=new Stack<(FolderNode Node,int Depth)>();foreach(var root in map.Roots)pending.Push((root,0));
        while(pending.TryPop(out var item)){maxLevel=Math.Max(maxLevel,item.Depth);foreach(var child in item.Node.Children)pending.Push((child,item.Depth+1));}
        var previous=tree.ImageList;tree.ImageList=TreeIcons.Create(maxLevel);previous?.Dispose();
    }
    void ChooseLibrary()
    {
        if(busy||refreshing)return;
        using var dialog=new FolderBrowserDialog{Description="Open existing library: choose its root containing documents, chronicles, cabinets or Tracker files",UseDescriptionForTitle=true,ShowNewFolderButton=false,SelectedPath=library?.Root??""};
        if(dialog.ShowDialog(this)==DialogResult.OK) _=OpenLibrary(dialog.SelectedPath);
    }
    async Task OpenLibrary(string path)
    {
        try{LibraryLocation.RequireExisting(path);}catch(Exception ex){MessageBox.Show(this,ex.Message,"Open existing library",MessageBoxButtons.OK,MessageBoxIcon.Information);return;}
        if(!ConfirmMapSave())return;
        try
        {
            SaveViewState();
            // A bad map must not cause the existing map to be replaced with an empty one.
            var loaded=FolderMap.Load(path); var next=new Library(path); library?.Dispose(); library=next;map=loaded;mapHash=JsonIO.Hash(FolderMap.FilePath(path));mapDirty=false;libraryLocation.Text="Library: "+next.Root;ConfigureWatcher(next.Root);BuildTree();
            try{ApplyViewState(LibraryViewState.Load(next.Root));}catch(Exception){ApplyViewState(new());}
            try{LibraryLocation.Remember(AppContext.BaseDirectory,next.Root);}catch(IOException){ /* Folder selection remains available when optional application settings are not writable. */ }catch(UnauthorizedAccessException){}
            Text=BuildInfo.DisplayName+" — "+path;bool reused=ShowCachedLibraryIndex();await RefreshLibrary(!reused,reused);
        }
        catch(Exception ex){MessageBox.Show(this,ex.Message,"Open library failed");}
    }
    void CreateLibrary()
    {
        if(busy||refreshing)return;
        string parent=library==null?AppContext.BaseDirectory:Path.GetDirectoryName(library.Root)??library.Root;
        using var dialog=new NewLibraryDialog(parent);if(dialog.ShowDialog(this)==DialogResult.OK&&dialog.LibraryRoot is {} root)_=OpenLibrary(root);
    }
    void ShowLibraryFolder()
    {
        if(library==null)return;if(!Directory.Exists(library.Root))throw new DirectoryNotFoundException("The library folder is no longer available.");
        Process.Start(new ProcessStartInfo(library.Root){UseShellExecute=true});
    }
    bool ShowCachedLibraryIndex()
    {
        if(library?.HasCachedIndex!=true)return false;
        RunSearch();SetResultsStatus("Using saved library index — checking for changes in the background…");return true;
    }
    async Task RefreshLibrary(bool announce=true,bool showProgress=false)
    {
        if(library==null||refreshing||busy||closing)return;
        var current=library;var currentSchedule=schedule;int revision=currentSchedule.Begin();
        refreshing=true;busy=announce;
        bool acceptProgress=announce||showProgress;
        IProgress<string> progress=new Progress<string>(message=>UiThread.Run(this,()=>
        {
            if(acceptProgress&&!closing&&ReferenceEquals(library,current))ShowIndexProgress(message);
        }));
        if(announce){tools.Enabled=false;work.Enabled=false;}
        if(announce||showProgress)ShowIndexProgress("Checking library changes — reusing saved search entries…");
        try
        {
            var result=await Task.Run(()=>
            {
                using var worker=new Library(current.Root,current.CachePath);
                bool changed=worker.Refresh(acceptProgress?progress.Report:null,cancellation:lifetime.Token);return (Changed:changed,Issues:worker.Issues.ToArray(),RecordIssues:worker.RecordIssues,Summary:worker.LastRefresh);
            });
            acceptProgress=false;
            UiThread.Run(this,()=>
            {
            if(closing||!ReferenceEquals(library,current))return;
            bool issuesChanged=!RecordIssue.Same(current.RecordIssues,result.RecordIssues);
            current.RecordIssues=result.RecordIssues;current.Issues.Clear();current.Issues.AddRange(result.Issues);currentSchedule.Complete(revision,Environment.TickCount64);
            if(announce||result.Changed||issuesChanged)RunSearch();
            string mapPath=FolderMap.FilePath(current.Root);
            if(!mapDirty&&File.Exists(mapPath)&&JsonIO.Hash(mapPath)!=mapHash)
            {map=FolderMap.Load(library.Root);mapHash=JsonIO.Hash(mapPath);BuildTree();}
            if((announce||showProgress||result.Changed||issuesChanged)&&lastListUpdateSucceeded)SetResultsStatus(ListUpdatedStatus($" • Index: {result.Summary.Description} • {current.Issues.Count} issues")+(announce&&current.Issues.Count>0?" — use Issues to review":""));
            });
        }
        catch(OperationCanceledException) when(closing){}
        catch(Exception ex){UiThread.Run(this,()=>{if(!closing){ShowIndexProgress("Refresh failed: "+ex.Message);if(announce)MessageBox.Show(this,ex.Message,"Index update failed");}});currentSchedule.Complete(revision,Environment.TickCount64);}
        finally{acceptProgress=false;UiThread.Run(this,()=>{refreshing=false;busy=false;if(!closing){tools.Enabled=true;work.Enabled=true;}});}
    }
    void ShowIndexProgress(string message){status.Text=message;status.ToolTipText=message;}
    void ConfigureWatcher(string root)
    {
        watcher?.Dispose();schedule=new(Environment.TickCount64);var currentSchedule=schedule;
        try
        {
            watcher=new FileSystemWatcher(root){IncludeSubdirectories=true,NotifyFilter=NotifyFilters.FileName|NotifyFilters.DirectoryName|NotifyFilters.LastWrite|NotifyFilters.Size,InternalBufferSize=32768};
            bool IsLibraryIndex(string path)=>Library.IsIndexFile(path)&&string.Equals(Path.GetDirectoryName(path)?.TrimEnd('\\','/'),root.TrimEnd('\\','/'),StringComparison.OrdinalIgnoreCase);
            void Notify(object? sender,FileSystemEventArgs e)
            {
                string path=e.FullPath;
                if(IsLibraryIndex(path))return;
                bool attachmentCreated=e.ChangeType==WatcherChangeTypes.Created&&Library.Categories.Any(category=>path.StartsWith(Path.Combine(root,category)+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase));
                if(e.ChangeType==WatcherChangeTypes.Deleted||attachmentCreated||path.EndsWith(".tracker.json",StringComparison.OrdinalIgnoreCase)||path.EndsWith(".tracker-map.json",StringComparison.OrdinalIgnoreCase)||Directory.Exists(path))currentSchedule.Notify(Environment.TickCount64);
            }
            watcher.Changed+=Notify;watcher.Created+=Notify;watcher.Deleted+=Notify;watcher.Renamed+=(_,e)=>{if(!IsLibraryIndex(e.FullPath)&&!IsLibraryIndex(e.OldFullPath))currentSchedule.Notify(Environment.TickCount64);};watcher.Error+=(_,_)=>currentSchedule.Notify(Environment.TickCount64);watcher.EnableRaisingEvents=true;
        }
        catch(Exception ex){watcher?.Dispose();watcher=null;library?.Issues.Add("Automatic file notifications unavailable; F5 and periodic checks remain available: "+ex.Message);}
    }
    void RunSearch()
    {
        InvalidatePdfCopySelection();
        if(library==null)return;
        lastListUpdateSucceeded=false;
        try
        {
            var watch=Stopwatch.StartNew();
            listProgressWatch.Restart();listStage="";lastListPaint=0;ReportListProgress(new("Preparing list",0,0));
            ActivateResultGrid();rows=QueryView(Category,search.Text,ReportListProgress);
            ReportListProgress(new("Sorting and displaying results",0,0));SortRows();
            ReportListProgress(new("Updating category counts",0,0));UpdateViewState();SetResultsStatus(ListUpdatedStatus($" • {watch.ElapsedMilliseconds:N0} ms"));lastListUpdateSucceeded=true;
        }
        catch(Exception ex){status.Text="List update failed: "+ex.Message;status.ToolTipText=status.Text;}
        finally{listProgress.Visible=false;if(listProgress.Style!=ProgressBarStyle.Continuous)listProgress.Style=ProgressBarStyle.Continuous;listProgress.Value=0;listProgressWatch.Stop();}
    }
    List<Record> QueryView(string category,string filter,Action<SearchProgress>? progress=null)
    {
        if(library==null)return [];
        return CachedView(category,filter,progress);
    }
    void SetActiveFolder(bool enabled)
    {
        if(enabled)RememberFilteredSelection();
        activeFolder=enabled;if(enabled&&tabs.SelectedIndex!=0){tabs.SelectedIndex=0;return;}RunSearch();
    }
    void SetResultsStatus(string message)
    {
        status.Text=message+(viewMode.Text.Length>0?" • "+viewMode.Text:"");status.ToolTipText=status.Text;
    }
    void ShowAllContents()
    {
        search.Clear();checks.Clear();
        if(Category=="documents"){activeFolder=false;loadingTree=true;try{tree.SelectedNode=null;filteredSelection=null;}finally{loadingTree=false;}}
        RunSearch();
    }
    void UpdateViewState()
    {
        if(library==null)return;
        var totals=library.Counts();bool filtered=UseActiveFolder||search.Text.Length>0;
        for(int i=0;i<Library.Categories.Length;i++)
        {
            string category=Library.Categories[i];int total=totals.GetValueOrDefault(category);string title=char.ToUpper(category[0])+category[1..];
            string query=i==tabs.SelectedIndex?search.Text:categorySearches.GetValueOrDefault(category,"");
            bool categoryFiltered=(category=="documents"&&activeFolder)||query.Length>0;
            int shown=i==tabs.SelectedIndex?rows.Count:categoryFiltered?QueryView(category,query).Count:total;
            tabs.TabPages[i].Text=categoryFiltered?$"{title} ({shown:N0} / {total:N0})":$"{title} ({total:N0})";
        }
        string condition=KeywordRules.Describe(Rules());
        if(condition.Length==0)condition="(no keyword rows)";
        string filter=KeywordRules.Describe(KeywordRules.SearchRows(search.Text));
        string constraints=filter.Length>0?$"Keywords: ({condition}) AND Filter: ({filter})":$"Keywords: {condition} • Filter: (none)";
        viewMode.Text=UseActiveFolder?$"Active Folder: {FolderPath()} • {constraints}" : $"All {Category} - Filter: {(filter.Length>0?filter:"(none)")}";
        hints.SetToolTip(viewMode,viewMode.Text+"\n\n"+(UseActiveFolder?KeywordRules.Hint+"\n\n"+KeywordRules.SearchHint:KeywordRules.SearchHint));
        string filterHint=KeywordRules.SearchHint+"\n\n"+(UseActiveFolder?"Keywords: "+condition+"\n":"")+"Filter: "+(filter.Length>0?filter:"(none)");
        if(UseActiveFolder)filterHint+="\nResults must satisfy the complete keyword expression AND the filter.";
        hints.SetToolTip(search,filterHint);
        if(search.Parent is {} filterBar){foreach(var label in filterBar.Controls.OfType<Label>())hints.SetToolTip(label,filterHint);foreach(var button in filterBar.Controls.OfType<Button>())shortcuts.SetContext(button,filterHint);}
        viewMode.BackColor=UseActiveFolder?Color.FromArgb(255,239,196):SystemColors.Control;
        viewMode.ForeColor=UseActiveFolder?Color.FromArgb(100,60,0):SystemColors.ControlText;
        showAll.BackColor=filtered?SystemColors.Control:Color.FromArgb(218,235,250);
    }
    IEnumerable<string> Rules()
    {
        var tag=SelectedTag; if(tag==null)return [];
        return tag.Kind=="keyword"?[tag.Folder.Keywords[tag.Index]]:tag.Folder.Keywords;
    }
    void FitLibraryStatus()
    {
        libraryLocation.ToolTipText=libraryLocation.Text;
        libraryLocation.Width=Math.Min(Math.Max(180,ClientSize.Width*2/3),TextRenderer.MeasureText(libraryLocation.Text,libraryLocation.Font).Width+12);
    }
    LibraryViewState CaptureViewState()
    {
        categorySearches[Category]=search.Text;var tag=SelectedTag;
        return new LibraryViewState{Category=Category,DocumentsUseActiveFolder=activeFolder,TreeFilterIncludeKeywords=treeFilterKeywords.Checked,FolderId=tag?.Folder.Id??"",NodeKind=tag?.Kind??"branch",KeywordIndex=tag?.Index??-1,KeywordText=tag?.Kind=="keyword"?tag.Folder.Keywords.ElementAtOrDefault(tag.Index)??"":"",Searches=new(categorySearches),ColumnOrders=CaptureResultColumnOrders(),ColumnWidths=CaptureResultColumnWidths()};
    }
    void SaveViewState()
    {
        if(library!=null)JsonIO.Write(LibraryViewState.FilePath(library.Root),CaptureViewState());
    }
    void ApplyViewState(LibraryViewState state)
    {
        RestoreResultColumnOrders(state.ColumnOrders);
        RestoreResultColumnWidths(state.ColumnWidths);
        ClearTreeFilter();
        restoringView=loadingTree=true;
        try
        {
            treeFilterKeywords.Checked=state.TreeFilterIncludeKeywords;
            categorySearches.Clear();foreach(var item in state.Searches??[])if(Library.Categories.Contains(item.Key))categorySearches[item.Key]=item.Value??"";
            tree.SelectedNode=FindSelection(state.FolderId,state.NodeKind,state.KeywordText,state.KeywordIndex);
            activeFolder=state.DocumentsUseActiveFolder&&tree.SelectedNode!=null;
            tabs.SelectedIndex=Math.Max(0,Array.IndexOf(Library.Categories,state.Category));previousCategory=Category;search.Text=categorySearches.GetValueOrDefault(Category,"");checks.Clear();
        }
        finally{restoringView=loadingTree=false;}
        RunSearch();
    }
    void SortRows()
    {
        string Field(Record r)=>sortField switch{"Status"=>r.Status,"Issue"=>library?.IssueFor(r)?.Summary??"No issue","Path"=>r.AttachmentPath,_=>typeof(Record).GetProperty(sortField)?.GetValue(r)?.ToString()??""};
        IComparer<string> comparer=sortField=="Score"?Comparer<string>.Create((a,b)=>{double.TryParse(a,out double x);double.TryParse(b,out double y);return x.CompareTo(y);}):StringComparer.OrdinalIgnoreCase;
        rows=CachedSort(Category,rows,Field,comparer);
        grid.Items=rows;replacingRows=true;grid.SuspendLayout();try{if(grid.RowCount!=rows.Count){grid.RowCount=rows.Count;resultGridResizes++;}}finally{grid.ResumeLayout();replacingRows=false;}
        InvalidateResultCheckHeader(grid);grid.Invalidate();UpdateDetails();
    }
    void UpdateDetails()
    {
        var r=Selected; details.Text=r==null?"Select a record to view details.":$"{r.Title}\r\n{r.Author} • {r.Year} • {r.Venue}\r\nSource: {r.Source} | Review: {r.Status} | Score: {r.Score} | Added via: {r.AddedVia}\r\nAttachment: {r.AttachmentPath}\r\n\r\n{r.Details}";
    }
    void OpenSelected(){if(Selected is { } r) {if(!File.Exists(r.AttachmentPath))throw new FileNotFoundException("Attachment is missing",r.AttachmentPath); Process.Start(new ProcessStartInfo(r.AttachmentPath){UseShellExecute=true});}}
    void EditSelected()
    {
        if(library==null||busy||Selected is not {} r)return;
        string hash=JsonIO.Hash(r.MetadataPath); using var dialog=new RecordEditor(r);
        if(dialog.ShowDialog(this)==DialogResult.OK){library.Save(dialog.Value,hash);RunSearch();}
    }
    void NewRecord(string category,bool note,string? suppliedFile=null,string? title=null)
    {
        if(library==null||busy)return;
        if((category is "documents" or "cabinets")&&!note&&suppliedFile==null)
        {
            using var dialog=new NewDocumentDialog(library.Root,library.CachePath,category,initialFolder:ImportLocations.Find(library.Root,category));
            dialog.ShowDialog(this);
            if(dialog.LibraryChanged){library.Refresh();RunSearch();}return;
        }
        string? source=suppliedFile;
        var r=NewPersonalDraft(category,note,source,title,LibraryLocation.UserName(AppContext.BaseDirectory));
        using var editor=new RecordEditor(r,true,source,textOnly:note);editor.EnableAdditionUndo(library,note);
        editor.ShowDialog(this);if(editor.LibraryChanged){library.Refresh();RunSearch();}
    }
    internal static Record NewPersonalDraft(string category,bool note,string? source,string? title,string userName)=>new(){Category=category,Title=title??(source!=null?Path.GetFileNameWithoutExtension(source):note?(category=="chronicles"?"Chronicle":"Note"):""),Author=note||source!=null?userName:"",Source="Internet",Year=DateTime.Today.Year.ToString()};
    void ShowSettings()
    {
        using var dialog=new SettingsDialog(AppContext.BaseDirectory,library?.Root);
        if(dialog.ShowDialog(this)!=DialogResult.OK)return;
        if(dialog.LibraryAction=="open")ChooseLibrary();else if(dialog.LibraryAction=="new")CreateLibrary();
    }
    void NewRecording()
    {
        if(library==null||busy)return;
        using var dialog=new Recorder(); try{if(dialog.ShowDialog(this)==DialogResult.OK)NewRecord("documents",false,dialog.Output,"Recording");}finally{if(File.Exists(dialog.Output))File.Delete(dialog.Output);}
    }
    List<Record> CheckedRecords()=>rows.Where(x=>checks.Contains(Key(x))).ToList();
    void Export()
    {
        if(library==null||busy)return; var selected=CheckedRecords(); if(selected.Count==0){MessageBox.Show(this,"Check records to export.");return;}
        using var picker=new FolderBrowserDialog(); if(picker.ShowDialog(this)!=DialogResult.OK)return;
        library.Export(selected,picker.SelectedPath);SetResultsStatus($"Exported {selected.Count} attachments.");
    }
    void Delete()
    {
        if(library==null||busy||refreshing)return;var selected=CheckedRecords();if(selected.Count==0)return;
        using var confirm=new DeleteRecordsDialog(selected.Count);
        if(confirm.ShowDialog(this)!=DialogResult.OK)return;
        DeletionTask=DeleteSelectedAsync(selected.ToArray());
    }
    internal Task DeletionTask {get;private set;}=Task.CompletedTask;
    async Task DeleteSelectedAsync(Record[] selected)
    {
        var current=library!;busy=true;interactionDepth++;timer.Stop();work.Enabled=tools.Enabled=false;
        SetResultsStatus("Checking files before deletion...");
        bool acceptProgress=true;Exception? failure=null;
        (string[] Issues,Dictionary<string,RecordIssue> Records)? result=null;
        Action<string> progress=message=>
        {
            if(IsDisposed||!IsHandleCreated)return;
            try{BeginInvoke(()=>{if(acceptProgress&&!closing&&ReferenceEquals(library,current))ShowIndexProgress(message);});}
            catch(InvalidOperationException) when(IsDisposed||!IsHandleCreated){}
        };
        try
        {
            await Task.Run(()=>
            {
                using var worker=new Library(current.Root,current.CachePath);
                try{worker.DeleteRecords(selected,progress:progress);}
                finally{result=(worker.Issues.ToArray(),worker.RecordIssues);}
            }).ConfigureAwait(false);
        }
        catch(Exception ex){failure=ex;}
        await this.InvokeAsync(()=>
        {
            acceptProgress=false;
            if(result is {} snapshot){current.ResetSearchCache();current.Issues.Clear();current.Issues.AddRange(snapshot.Issues);current.RecordIssues=snapshot.Records;}
            busy=false;interactionDepth--;work.Enabled=tools.Enabled=true;timer.Start();
            if(failure==null)checks.Clear();RunSearch();
            if(failure!=null){SetResultsStatus("Deletion did not finish: "+failure.Message);MessageBox.Show(this,failure.Message,"Delete records",MessageBoxButtons.OK,MessageBoxIcon.Error);return;}
            if(!lastListUpdateSucceeded){status.Text="Deletion completed; Refresh is needed to update the list. "+status.Text;return;}
            SetResultsStatus($"Deleted {selected.Length:N0} records."+(current.Issues.Any(issue=>issue.StartsWith("Deletion cleanup pending:"))?" Windows or syncing still has some files open; cleanup will retry. See Issues.":""));
        });
    }
    void ShowIssues()
    {
        if(library==null)return;
        using var dialog=new TrackerForm{Text="Library issues",Width=950,Height=550,StartPosition=FormStartPosition.CenterParent};
        dialog.Controls.Add(new TextBox{Dock=DockStyle.Fill,Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Both,WordWrap=false,Text=library.Issues.Count==0?"No issues in the last index update.":string.Join("\r\n\r\n",library.Issues)});
        var restore=new Button{Text="Restore previously hidden records",Dock=DockStyle.Bottom,Height=35}; dialog.Controls.Add(restore);
        using var dialogKeys=new ShortcutHints();dialogKeys.Register(restore,"Restore previously hidden records",Keys.Control|Keys.Shift|Keys.R,TrashHelp.Explanation);dialog.KeyPreview=true;dialog.KeyDown+=(_,e)=>{if(dialogKeys.Process(e.KeyData))e.SuppressKeyPress=true;};
        restore.Click+=(_,_)=>Attempt(()=>
        {
            if(MessageBox.Show(dialog,"Restore records hidden by older Tracker versions?","Restore",MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
            foreach(string c in Library.Categories){string folder=Path.Combine(library.Root,c);if(!Directory.Exists(folder))continue;foreach(string p in Directory.EnumerateFiles(folder,"*.tracker.json",SearchOption.AllDirectories)){var m=Library.ReadMetadata(p);if(m.Records.Any(r=>r.Deleted&&!r.PermanentlyDeleted)){foreach(var r in m.Records.Where(r=>!r.PermanentlyDeleted))r.Deleted=false;JsonIO.Write(p,m);}}}
            library.Refresh();RunSearch();dialog.Close();
        });dialog.ShowDialog(this);
    }
    void ShowHelp()
    {
        using var dialog=new TrackerForm{Text="Tracker help",Width=900,Height=700,StartPosition=FormStartPosition.CenterParent};
        string intro="Use the Library menu to create a new library, open an existing library or show its folder. The index and view preferences travel with the selected library.\r\n\r\nNew attachments use category/YYYYMMDD folders and Title_Author_Year filenames. Exports contain attachments only.\r\n\r\nKeyword entry: commas mean AND; separate entries mean OR. The Filter narrows an Active Folder using AND. Hover over keywords for examples. Folder paths organize the tree; branches use their own keyword rows.\r\n\r\nDocuments remembers its Active Folder or all-contents mode across tab switches and restarts. Each category remembers its Filter text.\r\n\r\nResults: Enter opens, Space checks, Ctrl+A checks visible results, Ctrl+Shift+A unchecks them. Ctrl+F focuses Filter, Ctrl+Enter applies it, and F6 toggles the remembered Documents folder filter.\r\n\r\nAttachment copying: check files of any type, drag a checked row (not its checkbox), and release over the destination. Confirm the generic file count and total size prompt at drop time. No confirmation is shown merely for starting a drag. Only checked visible attachments are included; originals and Tracker metadata stay in the library. Destination file-type limits still apply. Esc cancels the drag. Column headers can be dragged to reorder; personalization is saved for each category.\r\n\r\nIssue row colors: red = unreadable metadata (last indexed details), pink = attachment unavailable. Hover any cell for all problems and recovery hints. Refresh (F5) after repairing files.\r\n\r\nClose Tracker and let Dropbox finish syncing before switching computers.\r\n\r\nBUTTON SHORTCUTS\r\n\r\n";
        dialog.Controls.Add(new TextBox{Dock=DockStyle.Fill,Multiline=true,ReadOnly=true,ScrollBars=ScrollBars.Vertical,Text=intro+shortcuts.Guide()});
        var close=new Button{Dock=DockStyle.Bottom,Height=34,DialogResult=DialogResult.Cancel};dialog.Controls.Add(close);using var keys=new ShortcutHints();keys.Register(close,"Close",Keys.Escape,"Close the help window");dialog.CancelButton=close;dialog.ShowDialog(this);
    }
    protected override bool ProcessCmdKey(ref Message msg,Keys keyData)
    {
        if(busy)return base.ProcessCmdKey(ref msg,keyData);
        if(shortcuts.Process(keyData))return true;
        return base.ProcessCmdKey(ref msg,keyData);
    }
    protected override void Dispose(bool disposing)
    {
        if(disposing){lifetime.Cancel();watcher?.Dispose();timer.Stop();timer.Dispose();pdfCopyMenu.Dispose();hints.Dispose();shortcuts.Dispose();library?.Dispose();tree.ImageList?.Dispose();}
        base.Dispose(disposing);
    }
    internal void RenderTestPreview(string root,string cache,string output,Action<bool,string> check)
    {
        library=new Library(root,cache);library.Refresh();libraryLocation.Text="Library: "+library.Root;map=FolderMap.Load(root);mapHash=JsonIO.Hash(FolderMap.FilePath(root));BuildTree();
        tree.ExpandAll();activeFolder=false;RunSearch();
        check(ShowCachedLibraryIndex()&&work.Enabled&&tools.Enabled&&status.Text?.StartsWith("Using saved library index")==true,"Startup shows saved results before verification without disabling the interface");
        previewMode=true;ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;Location=new(-20000,-20000);Show();Application.DoEvents();PerformLayout();
        VerifyTreeKeys(check);tree.ExpandAll();activeFolder=false;RunSearch();Application.DoEvents();
        VerifyViewControls(check);Application.DoEvents();
        VerifyListProgress(check);
        VerifyTreeOpeningRestore(check);
        VerifyTreeFilter(check,Path.Combine(Path.GetDirectoryName(output)!,"tree-filter-preview.png"));
        VerifyKeywordViews(check);
        VerifyBackgroundRefresh(check);
        VerifyIssueHighlights(check,Path.Combine(Path.GetDirectoryName(output)!,"issue-highlights-preview.png"));
        if(!grid.IsHandleCreated||grid.Width<300||tree.Width<150)throw new InvalidOperationException("Main window controls did not lay out correctly.");
        using var bitmap=new Bitmap(Width,Height);DrawToBitmap(bitmap,new Rectangle(0,0,Width,Height));bitmap.Save(output,System.Drawing.Imaging.ImageFormat.Png);Hide();
        mapDirty=false;
    }
    void VerifyViewControls(Action<bool,string> check)
    {
        search.Text="  The Development of\r\nwireless\nnetworks; radio,\tMIMO  ";
        check(search.Text=="The Development of wireless networks; radio, MIMO","Filter joins pasted lines into one line while preserving AND/OR separators");
        search.Text="before [replace] after";search.Select(7,9);search.SelectedText="first\r\nsecond";
        check(search.Text=="before first second after","Multiline text pasted into a Filter selection preserves surrounding text");
        ShowAllContents();var counts=library!.Counts();
        VerifyDocumentDrop(check);
        check(Library.Categories.Select((category,i)=>tabs.TabPages[i].Text.EndsWith($"({counts.GetValueOrDefault(category):N0})")).All(x=>x),"All category tabs display indexed record counts");
        int total=rows.Count;tree.SelectedNode=tree.Nodes[0];SetActiveFolder(true);
        check(activeFolder&&viewMode.Text.StartsWith("Active Folder:")&&tabs.TabPages[0].Text.Contains($"/ {total:N0}"),"Folder filtering visibly identifies the selected folder and shown/total counts");
        search.Text="No matching document for view test";RunSearch();showAll.PerformClick();
        check(!activeFolder&&search.Text.Length==0&&tree.SelectedNode==null&&rows.Count==total&&viewMode.Text.StartsWith("All documents"),"Show all contents clears tree and text filters and restores all documents");
        check(viewMode.Text=="All documents - Filter: (none)","All-contents header explicitly labels an empty Filter");
        var visibility=tree.Parent!.Parent!.Controls.Find("TreeVisibility",false).Single();var expand=visibility.Controls.OfType<Button>().Single(button=>button.AccessibleName=="Expand all");var collapse=visibility.Controls.OfType<Button>().Single(button=>button.AccessibleName=="Collapse all");
        var sameRows=rows;collapse.PerformClick();check(tree.Nodes.Cast<TreeNode>().All(node=>!node.IsExpanded),"Collapse all collapses every root when no branch is selected");
        expand.PerformClick();check(tree.Nodes.Cast<TreeNode>().Where(node=>node.Nodes.Count>0).All(node=>node.IsExpanded)&&ReferenceEquals(rows,sameRows),"Expand all opens branches without rerunning document searches");
        tree.SelectedNode=tree.Nodes[0];SetActiveFolder(true);var selectedNode=tree.SelectedNode;string[] selectedRules=Rules().ToArray();sameRows=rows;
        collapse.PerformClick();check(tree.SelectedNode==selectedNode&&Rules().SequenceEqual(selectedRules)&&ReferenceEquals(rows,sameRows),"Collapse all preserves the selected Active Folder and its filtered results");
        expand.PerformClick();
        var keywordNode=tree.Nodes[0].Nodes.Cast<TreeNode>().First(node=>node.Tag is TreeTag{Kind:"group"}).Nodes[0];
        tree.SelectedNode=keywordNode;SetActiveFolder(true);selectedRules=Rules().ToArray();sameRows=rows;collapse.PerformClick();
        check(tree.SelectedNode==keywordNode&&Rules().SequenceEqual(selectedRules)&&ReferenceEquals(rows,sameRows),"Collapse all preserves a selected keyword leaf and does not reset its document filter");
        ShowAllContents();expand.PerformClick();
        check(grid.RowTemplate.Height==17&&grid.Rows.Cast<DataGridViewRow>().All(row=>row.Height==17),"Result rows use compact 17-pixel spacing");
        check(rows.Count==0||(grid.GetCellDisplayRectangle(0,0,false).Height>=17&&grid.Columns[0].Width>=17&&grid.Columns[0].ReadOnly),"Compact checkbox cells retain painting space and bypass native edit interception");
        check(grid.Parent!.Controls.Find("SearchBar",false).Single().Top>=grid.Bottom,"Search bar sits directly below the content list and above details");
        var searchBar=grid.Parent.Controls.Find("SearchBar",false).Single();var searchButton=searchBar.Controls.OfType<Button>().Single();
        check(searchBar.Height<=search.Height+6&&Math.Abs(search.Top-searchButton.Top)<=1&&Math.Abs(search.Height-searchButton.Height)<=1,"Search row is compact with aligned text field and button");
        var actions=details.Parent!.Controls.Find("RecordActions",false).Single();
        check(actions.Controls.OfType<Button>().Select(button=>button.AccessibleName).SequenceEqual(["Update details","Export checked","Delete checked"]),"Update, Export and Delete appear side by side below details");
        check(!tools.Items.OfType<ToolStripButton>().Any(button=>button.Text?.Contains("Active Folders")==true),"Redundant Active Folders toolbar toggle is removed");
        var treeButtons=tree.Parent!.Parent!.Controls.Find("TreeActions",false).Single().Controls.OfType<Button>().ToArray();
        check(treeButtons.Length==9&&treeButtons.Max(button=>button.Width)-treeButtons.Min(button=>button.Width)<=2&&treeButtons.Max(button=>button.Height)-treeButtons.Min(button=>button.Height)<=2,"Tree action buttons use a uniform three-by-three grid");
        check(libraryLocation.Visible&&libraryLocation.Text=="Library: "+library.Root&&libraryLocation.Owner==status.Owner&&libraryLocation.TextAlign==ContentAlignment.MiddleRight,"Library directory stays visible on the right of the status bar");
        IEnumerable<Control> All(Control root)=>root.Controls.Cast<Control>().SelectMany(control=>new[]{control}.Concat(All(control)));
        check(All(this).OfType<Button>().All(button=>shortcuts.Hint(button).Length>0&&(button.Text.Contains('(')||button.Parent?.Name=="TreeFilterBar"&&button.AccessibleDescription?.Contains('(')==true)),"Main-window buttons have action hints and shortcuts; compact tree-filter controls show shortcuts on hover");
        check(tools.Items.Cast<ToolStripItem>().Where(item=>item is ToolStripButton or ToolStripSplitButton).All(button=>button.Text==button.AccessibleName&&button.ToolTipText?.Contains('(')==true),"Toolbar names stay plain while descriptive hover hints show shortcuts");
        check(libraryMenu.DropDownItems.OfType<ToolStripMenuItem>().Select(item=>item.AccessibleName).SequenceEqual(["New library","Open existing library","Show library folder"]),"Library dropdown separates creation, opening and showing the library folder");
        check(tools.Items.Cast<ToolStripItem>().Where(item=>item is ToolStripButton or ToolStripSplitButton&&item.Alignment==ToolStripItemAlignment.Left).Select(item=>item.AccessibleName).SequenceEqual(["New document","New recording","New cabinet","New note"]),"Creation toolbar combines note and chronicle under a direct New note action");
        var textRecords=tools.Items.OfType<ToolStripSplitButton>().Single();
        check(textRecords.Text=="New note"&&textRecords.DropDownItems.OfType<ToolStripMenuItem>().Select(item=>item.AccessibleName).SequenceEqual(["New note","New chronicle"])&&textRecords.ToolTipText?.Contains("Ctrl+Shift+N")==true&&textRecords.DropDownItems.OfType<ToolStripMenuItem>().Last().ShortcutKeyDisplayString=="Ctrl+Shift+J","Combined creation button defaults to New note and exposes New chronicle with its existing shortcut");
        var utilityButtons=tools.Items.OfType<ToolStripButton>().Where(button=>button.Alignment==ToolStripItemAlignment.Right).OrderBy(button=>button.Bounds.Left).Select(button=>button.AccessibleName).ToArray();
        check(utilityButtons.SequenceEqual(["Settings","Refresh","Issues","Help"]),"Settings, Refresh, Issues and Help appear at the top right in the expected order");
    }
    void VerifyBackgroundRefresh(Action<bool,string> check)
    {
        timer.Stop();
        void WaitForScan()
        {
            var timeout=Stopwatch.StartNew();while(refreshing&&timeout.ElapsedMilliseconds<15000){Application.DoEvents();Thread.Sleep(1);}
            if(refreshing)throw new TimeoutException("Previous fixture index scan did not finish.");
        }
        WaitForScan();var previousRows=rows;string previousStatus=status.Text??"";
        void Finish(Task task)
        {
            var timeout=Stopwatch.StartNew();while(!task.IsCompleted&&timeout.ElapsedMilliseconds<15000){Application.DoEvents();Thread.Sleep(1);}task.GetAwaiter().GetResult();
        }
        var unchanged=RefreshLibrary(false);check(work.Enabled&&tools.Enabled&&!busy,"Background scans leave the interface enabled");Finish(unchanged);
        check(ReferenceEquals(previousRows,rows)&&status.Text==previousStatus,"Unchanged background scans preserve results and avoid idle table refreshes");
        string? location=libraryLocation.Text;ShowIndexProgress("Indexing metadata: 25/100 (25%) — example.pdf");
        check(status.Text?.Contains("25/100")==true&&status.ToolTipText==status.Text&&libraryLocation.Text==location,"Index progress appears in the status bar and hover text while the library location stays visible");
        status.Text=previousStatus;status.ToolTipText=previousStatus;
        WaitForScan();Finish(RefreshLibrary());Application.DoEvents();check(!status.Text.StartsWith("Indexing")&&status.ToolTipText==status.Text,"Finished refreshes restore the normal results status without late progress overwrites");
        ConfigureWatcher(library!.Root);int revision=schedule.Begin();
        string indexEvent=Path.Combine(library.Root,Library.IndexFilename+"-notification-test");File.WriteAllText(indexEvent,"index event fixture");File.Delete(indexEvent);
        var ignoreWait=Stopwatch.StartNew();while(ignoreWait.ElapsedMilliseconds<250){Application.DoEvents();Thread.Sleep(5);}
        check(schedule.Begin()==revision,"Portable index file activity does not trigger recursive library scans");
        string attachment=Path.Combine(library.Root,"documents","watcher-test.txt");string metadata=attachment+".tracker.json";
        File.WriteAllText(attachment,"watcher fixture");JsonIO.Write(metadata,new Metadata{Records=[new Record{Title="Watcher regression",Attachment="watcher-test.txt"}]},true);
        var wait=Stopwatch.StartNew();while(schedule.Begin()==revision&&wait.ElapsedMilliseconds<3000){Application.DoEvents();Thread.Sleep(5);}
        check(schedule.Begin()!=revision,"External metadata changes trigger file-system notifications");
        WaitForScan();Finish(RefreshLibrary(false));
        bool found=rows.Any(record=>record.Title=="Watcher regression");
        check(found,"Background scan detects external additions through an independent SQLite connection"+(found?"":$" [category={Category}; active={activeFolder}; filter={search.Text}; indexed={library.Search("documents","Watcher regression").Count}; status={status.Text}]"));
        File.Delete(metadata);File.Delete(attachment);WaitForScan();Finish(RefreshLibrary(false));
        check(!rows.Any(record=>record.Title=="Watcher regression"),"Background scan detects externally removed metadata");
        watcher?.Dispose();watcher=null;schedule=new(Environment.TickCount64);timer.Start();
    }
    void VerifyKeywordViews(Action<bool,string> check)
    {
        var originalView=CaptureViewState();var folder=map.Roots[0];var originalKeywords=folder.Keywords.ToList();
        string fixture=Path.Combine(library!.Root,"documents","filter-logic-test.txt"),metadata=fixture+".tracker.json";
        File.WriteAllText(fixture,"filter regression fixture");var examples=new[]{new Record{Title="radio network",Author="Guven",Attachment="filter-logic-test.txt"},new Record{Title="MIMO",Author="Guven",Attachment="filter-logic-test.txt"},new Record{Title="MIMO",Author="Other",Attachment="filter-logic-test.txt"},new Record{Title="Unrelated",Author="Guven",Attachment="filter-logic-test.txt"}};
        string[] metadataPaths=examples.Select((record,index)=>metadata+index+".tracker.json").ToArray();for(int index=0;index<examples.Length;index++)JsonIO.Write(metadataPaths[index],new Metadata{Records=[examples[index]]},true);library.Refresh();
        folder.Keywords=["radio, network","MIMO"];BuildTree(folder.Id);SetActiveFolder(true);
        check(viewMode.Text.Contains("(\"radio\" AND \"network\") OR \"MIMO\""),"Folder header spells out its actual AND/OR keyword expression");
        check(tree.ShowNodeToolTips&&tree.SelectedNode!.ToolTipText.Contains("commas for AND")&&tree.SelectedNode.ToolTipText.Contains("rows mean OR"),"Hover hints explain multiple terms and AND/OR rules");
        search.Text="guven";shortcuts.Process(Keys.Control|Keys.Enter);var matched=rows.Select(record=>record.Id).ToHashSet();
        check(matched.Contains(examples[0].Id)&&matched.Contains(examples[1].Id)&&!matched.Contains(examples[2].Id)&&!matched.Contains(examples[3].Id),"Filter is ANDed with the complete OR-of-keyword-entries expression");search.Clear();RunSearch();
        search.Text="guven; Other";RunSearch();matched=rows.Select(record=>record.Id).ToHashSet();
        check(matched.Contains(examples[0].Id)&&matched.Contains(examples[1].Id)&&matched.Contains(examples[2].Id)&&!matched.Contains(examples[3].Id),"An OR inside Filter stays grouped before AND with the Active Folder expression");search.Clear();RunSearch();
        search.Text="guven";RunSearch();
        check(viewMode.Text.Contains("Keywords:")&&viewMode.Text.Contains("AND Filter:")&&viewMode.Text.Contains("\"guven\""),"Active Folder header explicitly lists keywords and filter with AND");
        check(status.Text?.Contains(viewMode.Text)==true&&status.ToolTipText==status.Text,"Status bar repeats the complete view path, keyword conditions and filter from the header");
        string filterHover=hints.GetToolTip(search)??"";
        check(filterHover.Contains("commas mean AND")&&filterHover.Contains("semicolons mean OR")&&filterHover.Contains("Keywords:")&&filterHover.Contains("\"guven\""),"Filter hover explains its own AND/OR syntax and lists the current keywords and filter");search.Clear();RunSearch();
        var group=tree.SelectedNode!.Nodes.Cast<TreeNode>().First(node=>(node.Tag as TreeTag)?.Kind=="group");tree.SelectedNode=group.Nodes[0];SetActiveFolder(true);
        check(!FolderPath().Contains("Keywords")&&viewMode.Text.Contains("\"radio\" AND \"network\"")&&!viewMode.Text.Contains(" OR "),"Keyword-leaf header uses the folder path and only the selected row's conditions");
        search.Text="radio, network";RunSearch();var documentKeys=rows.Select(Key).ToArray();string documentCaption=tabs.TabPages[0].Text;
        tabs.SelectedIndex=1;check(!UseActiveFolder&&activeFolder&&rows.All(record=>record.Category=="chronicles"),"Chronicles stays unfiltered while retaining the Documents folder mode");
        check(tabs.TabPages[0].Text==documentCaption,"Documents retains its filtered shown/total count while Chronicles is selected");
        tabs.SelectedIndex=2;check(tabs.TabPages[0].Text==documentCaption&&activeFolder,"Documents retains its Active Folder context and count while Cabinets is selected");tabs.SelectedIndex=1;
        search.Text="Chronicle";RunSearch();SaveViewState();var remembered=LibraryViewState.Load(library!.Root);
        ShowAllContents();tabs.SelectedIndex=0;
        check(UseActiveFolder&&SelectedTag?.Kind=="keyword"&&SelectedTag.Index==0&&search.Text=="radio, network"&&rows.Select(Key).SequenceEqual(documentKeys),"Returning to Documents restores its selected keyword, filter and search text");
        ShowAllContents();ApplyViewState(remembered);check(Category=="chronicles"&&activeFolder&&search.Text=="Chronicle","Saved library view restores category, text and remembered Documents mode");
        tabs.SelectedIndex=0;check(UseActiveFolder&&SelectedTag?.Kind=="keyword"&&SelectedTag.Index==0,"Restored view resumes the same folder filter when returning to Documents");
        ShowAllContents();search.Text="OFDM";RunSearch();tabs.SelectedIndex=1;tabs.SelectedIndex=0;
        check(!UseActiveFolder&&!activeFolder&&search.Text=="OFDM","All-contents mode and its query also survive tab switches");
        search.Text="radio, network; MIMO";RunSearch();matched=rows.Select(record=>record.Id).ToHashSet();
        check(matched.Contains(examples[0].Id)&&matched.Contains(examples[1].Id)&&matched.Contains(examples[2].Id)&&!matched.Contains(examples[3].Id),"Standalone Filter evaluates AND/OR without an Active Folder");
        tabs.SelectedIndex=1;string standaloneHover=hints.GetToolTip(search)??"",standaloneHeaderHover=hints.GetToolTip(viewMode)??"";check(standaloneHover.Contains("semicolons mean OR")&&!standaloneHover.Contains("Keywords:")&&!standaloneHover.Contains("Active Folder")&&standaloneHeaderHover.Contains("semicolons mean OR")&&!standaloneHeaderHover.Contains("keyword rows"),"Chronicles Filter and header hover explain independent syntax without unrelated Active Folder guidance");
        foreach(string path in metadataPaths)File.Delete(path);File.Delete(fixture);library.Refresh();folder.Keywords=originalKeywords;BuildTree();ApplyViewState(originalView);SaveViewState();
    }
    internal void VerifyPortableClose(Action<bool,string> check)
    {
        mapDirty=false;string index=library!.CachePath;var pending=RefreshLibrary(false);Close();
        var timeout=Stopwatch.StartNew();while(!IsDisposed&&timeout.ElapsedMilliseconds<15000){Application.DoEvents();Thread.Sleep(5);}
        check(IsDisposed&&pending.IsCompleted,"Closing Tracker waits for its background index connection to finish");
        check(!File.Exists(index+"-wal"),"Application shutdown leaves a checkpointed index ready to copy");
    }
}




