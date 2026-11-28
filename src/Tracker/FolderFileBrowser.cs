namespace Tracker;

internal sealed class FolderFileBrowser : UserControl
{
    readonly TreeView folders=new(){Dock=DockStyle.Fill,HideSelection=false,ShowNodeToolTips=true};
    readonly SourceFileListView files=new(){Dock=DockStyle.Fill,View=View.Details,FullRowSelect=true,HideSelection=false,MultiSelect=false,ShowItemToolTips=true};
    readonly TextBox path=new(){Dock=DockStyle.Fill,Name="FolderPath"};
    readonly Label status=new(){Dock=DockStyle.Bottom,Height=24,AutoEllipsis=true};
    readonly CheckBox pdfOnly=new(){Text="PDFs only",AutoSize=true};
    readonly ShortcutHints shortcuts=new();
    readonly ToolTip hints=new(){ShowAlways=true,AutoPopDelay=20000};
    readonly ComboBox ordering=new(){Dock=DockStyle.Fill,DropDownStyle=ComboBoxStyle.DropDownList,AccessibleName="File ordering"};
    readonly Button direction=new(){Dock=DockStyle.Fill,Margin=new(3,0,0,0)};
    readonly Dictionary<string,SourceFileEntry> entries=new(StringComparer.OrdinalIgnoreCase);
    readonly Action<System.Diagnostics.ProcessStartInfo> launch;
    bool descending,settingOrder;readonly int statusColumn;
    bool updating,disposed;int revision;
    public string CurrentFolder {get;private set;}="";
    public Task NavigationTask {get;private set;}=Task.CompletedTask;
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    internal Func<string,bool>? IsChecked {get;set;}
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    internal Func<string,string>? FileStatus {get;set;}
    public event Action<string>? FileSelected;
    public event Action<string,bool>? FileChecked;
    public event Action<string>? FolderChanged;
    public FolderFileBrowser(bool bulk,Action<System.Diagnostics.ProcessStartInfo>? openFile=null,bool? defaultPdfOnly=null)
    {
        launch=openFile??(start=>{System.Diagnostics.Process.Start(start);});
        Dock=DockStyle.Fill;MinimumSize=new(300,200);files.CheckBoxes=bulk;pdfOnly.Checked=defaultPdfOnly??bulk;
        var header=new TableLayoutPanel{Dock=DockStyle.Top,Height=94,ColumnCount=3,RowCount=3,Padding=new(4)};
        header.ColumnStyles.Add(new(SizeType.Percent,100));header.ColumnStyles.Add(new(SizeType.Absolute,78));header.ColumnStyles.Add(new(SizeType.Absolute,86));
        header.RowStyles.Add(new(SizeType.Absolute,28));header.RowStyles.Add(new(SizeType.Absolute,28));
        header.RowStyles.Add(new(SizeType.Absolute,28));
        var go=new Button{Dock=DockStyle.Fill,Margin=new(2,0,0,0)};var up=new Button{Dock=DockStyle.Fill,Margin=new(2,0,0,0)};
        header.Controls.Add(path,0,0);header.SetColumnSpan(path,3);header.Controls.Add(pdfOnly,0,1);header.Controls.Add(up,1,1);header.Controls.Add(go,2,1);
        var sortRow=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=3,Margin=Padding.Empty};sortRow.ColumnStyles.Add(new(SizeType.Absolute,55));sortRow.ColumnStyles.Add(new(SizeType.Percent,100));sortRow.ColumnStyles.Add(new(SizeType.Absolute,145));
        sortRow.Controls.Add(new Label{Text="Order:",AutoSize=true,Anchor=AnchorStyles.Left});sortRow.Controls.Add(ordering);sortRow.Controls.Add(direction);header.Controls.Add(sortRow,0,2);header.SetColumnSpan(sortRow,3);
        ordering.Items.AddRange(bulk?["Name","Date modified","Date created","File type","Size","Status"]:["Name","Date modified","Date created","File type","Size"]);ordering.SelectedIndex=0;
        ordering.SelectedIndexChanged+=(_,_)=>{if(!settingOrder)descending=(string?)ordering.SelectedItem is "Date modified" or "Date created" or "Size";ApplyOrdering();};shortcuts.Add(Keys.Alt|Keys.O,()=>ordering.Focus());
        shortcuts.Register(direction,"Ascending",Keys.Alt|Keys.R,"Reverse the selected ordering without changing checks or edits");direction.AccessibleName="Reverse order";direction.Click+=(_,_)=>{descending=!descending;ApplyOrdering();};
        hints.SetToolTip(ordering,"Order files by name, date modified, date created, file type, size or bulk status. Alt+O focuses this list; click a column header to sort too.");
        shortcuts.Register(go,"Go",Keys.Alt|Keys.G,"Open the folder typed in the path field");go.Click+=(_,_)=>Navigate(path.Text);
        shortcuts.Register(up,"Up",Keys.Alt|Keys.Up,"Open the parent folder");up.Click+=(_,_)=>{if(CurrentFolder.Length>0&&Directory.GetParent(CurrentFolder) is {} parent)Navigate(parent.FullName);};
        shortcuts.Add(Keys.Control|Keys.L,()=>{path.Focus();path.SelectAll();});shortcuts.Add(Keys.F5,()=>Navigate(CurrentFolder));
        hints.SetToolTip(path,"Current source folder. Type or paste a folder and press Enter. Ctrl+L focuses this path; F5 reloads; Alt+Up opens its parent.");
        hints.SetToolTip(pdfOnly,"Show PDF files only. Clear to see other attachment formats.");
        var split=new SplitContainer{Dock=DockStyle.Fill,Size=new(520,600),SplitterDistance=205,Panel1MinSize=120,Panel2MinSize=160};split.Panel1.Controls.Add(folders);split.Panel2.Controls.Add(files);
        files.Columns.Add(new ColumnHeader{Text="File",Tag="Name",Width=230});statusColumn=bulk?1:-1;
        if(bulk)files.Columns.Add(new ColumnHeader{Text="Status",Tag="Status",Width=140});
        foreach(var (caption,field,width) in new[]{("Modified","Date modified",128),("Size (bytes)","Size",90),("Type","File type",60),("Created","Date created",128)})files.Columns.Add(new ColumnHeader{Text=caption,Tag=field,Width=width});
        Controls.Add(split);Controls.Add(status);Controls.Add(header);
        files.ColumnClick+=(_,e)=>{string field=(string)files.Columns[e.Column].Tag!;if((string?)ordering.SelectedItem==field){descending=!descending;ApplyOrdering();}else{descending=field is "Date modified" or "Date created";ordering.SelectedItem=field;}};
        folders.BeforeExpand+=async(_,e)=>{if(e.Node!=null)await LoadChildren(e.Node);};
        folders.AfterSelect+=(_,e)=>{if(!updating&&e.Node?.Tag is string folder)Navigate(folder);};
        files.SelectedIndexChanged+=(_,_)=>{if(!updating&&files.SelectedItems.Count==1&&files.SelectedItems[0].Tag is string file)FileSelected?.Invoke(file);};
        files.ItemChecked+=(_,e)=>{if(!updating&&e.Item.Tag is string file)FileChecked?.Invoke(file,e.Item.Checked);};
        files.ItemActivate+=(_,_)=>OpenSelectedFile();
        files.KeyDown+=(_,e)=>{if(bulk&&e.Control&&!e.Shift&&e.KeyCode==Keys.A){SetAllChecked(true);e.SuppressKeyPress=true;}};
        path.KeyDown+=(_,e)=>{if(e.KeyCode==Keys.Enter){e.SuppressKeyPress=true;Navigate(path.Text);}};
        pdfOnly.CheckedChanged+=(_,_)=>{if(CurrentFolder.Length>0)Navigate(CurrentFolder);};
        void Root(string name,string directory){if(directory.Length==0)return;var node=new TreeNode(name){Tag=directory,ToolTipText=directory};node.Nodes.Add("…");folders.Nodes.Add(node);}
        Root("Desktop",Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory));Root("Documents",Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments));
        foreach(var drive in DriveInfo.GetDrives())Root(drive.Name,drive.Name);
    }
    async Task LoadChildren(TreeNode node)
    {
        if(node.Tag is not string folder||node.Nodes.Count!=1||node.Nodes[0].Tag!=null||node.Nodes[0].Text!="…")return;
        try
        {
            var children=await Task.Run(()=>Directory.GetDirectories(folder).OrderBy(Path.GetFileName,StringComparer.OrdinalIgnoreCase).ToArray());
            UiThread.Run(this,()=>
            {
                if(disposed||node.TreeView==null)return;node.Nodes.Clear();
                foreach(var child in children){var item=new TreeNode(Path.GetFileName(child)){Tag=child,ToolTipText=child};item.Nodes.Add("…");node.Nodes.Add(item);}
            });
        }
        catch(Exception ex){UiThread.Run(this,()=>status.Text="Folder unavailable: "+ex.Message);}
    }
    public void Navigate(string directory)=>NavigationTask=NavigateAsync(directory);
    async Task NavigateAsync(string directory)
    {
        int current=++revision;bool onlyPdf=pdfOnly.Checked;
        try
        {
            string target=Path.GetFullPath(Environment.ExpandEnvironmentVariables(directory.Trim().Trim('"')));
            status.Text="Loading folder…";
            var listing=await Task.Run(()=>new DirectoryInfo(target).EnumerateFiles().Where(file=>!DocumentFiles.IsMetadataPath(file.Name)&&(!onlyPdf||file.Extension.Equals(".pdf",StringComparison.OrdinalIgnoreCase))).Select(SourceFileEntry.Read).ToArray());
            UiThread.Run(this,()=>
            {
            if(disposed||current!=revision)return;
            CurrentFolder=target;path.Text=target;updating=true;files.BeginUpdate();
            try
            {
                files.Items.Clear();entries.Clear();foreach(var file in listing)
                {
                    entries[file.Path]=file;
                    var item=new ListViewItem(file.Name){Tag=file.Path,Checked=IsChecked?.Invoke(file.Path)??false,ToolTipText=file.Path+"\nDouble-click or press Enter to open in the default application."};
                    if(statusColumn>=0)item.SubItems.Add(FileStatus?.Invoke(file.Path)??"");
                    item.SubItems.Add(file.Modified==DateTime.MinValue?"—":file.Modified.ToLocalTime().ToString("yyyy-MM-dd HH:mm"));item.SubItems.Add(file.Size<0?"—":file.Size.ToString("N0"));item.SubItems.Add(file.Type);item.SubItems.Add(file.Created==DateTime.MinValue?"—":file.Created.ToLocalTime().ToString("yyyy-MM-dd HH:mm"));
                    files.Items.Add(item);
                }
                ApplyOrdering();
            }
            finally{files.EndUpdate();updating=false;}
            status.Text=$"{listing.Length:N0} files • "+target;hints.SetToolTip(status,status.Text);FolderChanged?.Invoke(target);
            // Keep a visible tree anchor even when a typed/network path is outside the expanded drive nodes.
            updating=true;
            try
            {
                IEnumerable<TreeNode> All(TreeNodeCollection nodes)=>nodes.Cast<TreeNode>().SelectMany(n=>new[]{n}.Concat(All(n.Nodes)));
                var node=All(folders.Nodes).FirstOrDefault(n=>string.Equals(n.Tag as string,target,StringComparison.OrdinalIgnoreCase));
                if(node==null){node=new TreeNode(Path.GetFileName(target.TrimEnd('\\')) is {Length:>0} name?name:target){Tag=target,ToolTipText=target};node.Nodes.Add("…");folders.Nodes.Insert(0,node);}
                folders.SelectedNode=node;node.EnsureVisible();
            }
            finally{updating=false;}
            });
        }
        catch(Exception ex){UiThread.Run(this,()=>{if(current==revision){path.Text=CurrentFolder;status.Text="Cannot open folder: "+ex.Message;hints.SetToolTip(status,status.Text);}});}
    }
    public void UpdateStatuses()
    {
        updating=true;try{foreach(ListViewItem item in files.Items)if(item.Tag is string file){item.Checked=IsChecked?.Invoke(file)??false;string message=FileStatus?.Invoke(file)??"";if(statusColumn>=0)item.SubItems[statusColumn].Text=message;item.ToolTipText=file+"\n"+message+"\nDouble-click or press Enter to open in the default application.";}ApplyOrdering();}finally{updating=false;}
    }
    public void SetAllChecked(bool check){foreach(ListViewItem item in files.Items)item.Checked=check;}
    internal void SelectFile(string file){foreach(ListViewItem item in files.Items)if(string.Equals(item.Tag as string,file,StringComparison.OrdinalIgnoreCase)){item.Selected=true;item.EnsureVisible();return;}}
    internal int VisibleFileCount=>files.Items.Count;
    internal bool ExecuteShortcut(Keys keys)=>shortcuts.Process(keys);
    void ApplyOrdering()
    {
        bool previous=updating;updating=true;
        try{direction.Text=(descending?"Descending":"Ascending")+" (Alt+R)";files.ListViewItemSorter=new SourceFileOrdering(entries,(string?)ordering.SelectedItem??"Name",descending,FileStatus);files.Sort();}
        finally{updating=previous;}
    }
    internal void SetOrdering(string field,bool reverse){settingOrder=true;try{descending=reverse;ordering.SelectedItem=field;ApplyOrdering();}finally{settingOrder=false;}}
    internal string[] DisplayedFiles=>files.Items.Cast<ListViewItem>().Select(item=>(string)item.Tag!).ToArray();
    internal string? SelectedSourceFile=>files.SelectedItems.Count==1?files.SelectedItems[0].Tag as string:null;
    internal void ClickOrderingColumn(string field)=>files.ClickColumn(files.Columns.Cast<ColumnHeader>().Single(column=>(string?)column.Tag==field).Index);
    internal void ActivateSelectedFile()=>files.ActivateSelected();
    internal void DoubleClickSelectedFile(){if(files.SelectedItems.Count==1)files.DoubleClickItem(files.SelectedItems[0]);}
    internal string BrowserStatus=>status.Text;
    void OpenSelectedFile()
    {
        if(files.SelectedItems.Count!=1||files.SelectedItems[0].Tag is not string file)return;
        try
        {
            if(!File.Exists(file))throw new FileNotFoundException("The file is missing or unavailable locally.",file);
            launch(new System.Diagnostics.ProcessStartInfo(file){UseShellExecute=true,Verb="open"});status.Text="Opened "+Path.GetFileName(file);
        }
        catch(Exception ex){status.Text="Cannot open file: "+ex.Message;}
        hints.SetToolTip(status,status.Text);
    }
    protected override bool ProcessCmdKey(ref Message msg,Keys keyData)=>shortcuts.Process(keyData)||base.ProcessCmdKey(ref msg,keyData);
    protected override void Dispose(bool disposing){if(disposing){disposed=true;revision++;shortcuts.Dispose();hints.Dispose();}base.Dispose(disposing);}
}
