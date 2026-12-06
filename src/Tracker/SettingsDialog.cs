using System.Diagnostics;

namespace Tracker;

internal sealed class SettingsDialog : TrackerForm
{
    readonly string appFolder;
    readonly SingleLineMetadataBox userName=new(){Name="DefaultUserName",Dock=DockStyle.Top};
    readonly Label status=new(){Dock=DockStyle.Fill,AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft};
    readonly ShortcutHints shortcuts=new();
    readonly ToolTip locationHints=new(){AutoPopDelay=30000,InitialDelay=350};
    readonly Image aboutImage;
    internal string LibraryAction {get;private set;}="";
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    internal string DefaultUserName {get=>userName.Text;set=>userName.Text=value;}
    internal const string Credits="Created by Alphan Sahin\r\nDevelopment assistance: OpenAI Codex";
    internal SettingsDialog(string applicationFolder,string? libraryRoot)
    {
        appFolder=Path.GetFullPath(applicationFolder);
        Text="Settings";Width=820;Height=590;MinimumSize=new(620,440);StartPosition=FormStartPosition.CenterParent;KeyPreview=true;
        var tabs=new TabControl{Dock=DockStyle.Fill};Controls.Add(tabs);
        TabPage Page(string title){var page=new TabPage(title){Padding=new(12),AutoScroll=true};tabs.TabPages.Add(page);return page;}
        var general=Page("General");userName.Text=LibraryLocation.UserName(appFolder);
        var nameHint=new Label{Dock=DockStyle.Top,Height=80,Text="Default Author for new notes, chronicles and recordings. Initially uses your Windows user name.\r\n\r\nExternal documents and cabinets start with an empty Author; PDF autofill may suggest the publication's author."};
        general.Controls.Add(nameHint);general.Controls.Add(userName);general.Controls.Add(new Label{Dock=DockStyle.Top,Height=28,Text="Default user name",TextAlign=ContentAlignment.MiddleLeft});
        var library=Page("Library");
        var libraryLayout=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,ColumnCount=1};libraryLayout.ColumnStyles.Add(new(SizeType.Percent,100));library.Controls.Add(libraryLayout);
        libraryLayout.Controls.Add(new Label{AutoSize=true,Text="Current library",Margin=new(0,0,0,8)});
        libraryLayout.Controls.Add(new TextBox{ReadOnly=true,Text=libraryRoot??"No library selected",Dock=DockStyle.Top,Margin=new(0,0,0,12)});
        var libraryButtons=new FlowLayoutPanel{Dock=DockStyle.Top,AutoSize=true,WrapContents=true};libraryLayout.Controls.Add(libraryButtons);
        AddButton(libraryButtons,"New library…",Keys.Control|Keys.Shift|Keys.L,"Save the name setting, then create a library",()=>Save("new"));
        AddButton(libraryButtons,"Open existing library…",Keys.Control|Keys.O,"Save the name setting, then choose a library",()=>Save("open"));
        var show=AddButton(libraryButtons,"Show library folder",Keys.Control|Keys.Shift|Keys.O,"Open this library in File Explorer",()=>OpenFolder(libraryRoot!));show.Enabled=libraryRoot!=null;
        libraryLayout.Controls.Add(new Label{AutoSize=true,MaximumSize=new(700,0),Margin=new(0,16,0,0),Text="Libraries contain the documents, metadata, Active Folders map and portable search index. New/Open saves the name setting before opening the library chooser."});
        libraryLayout.Controls.Add(new TextBox{Name="LibraryHealth",Text=LibraryDiagnostics.Describe(libraryRoot),ReadOnly=true,Multiline=true,ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Top,Height=240,Margin=new(0,14,0,0)});
        var files=Page("Files and folders");BuildLocations(files,libraryRoot);
        var about=Page("About");
        using(var imageStream=typeof(SettingsDialog).Assembly.GetManifestResourceStream("Tracker.AboutIcon")!)using(var sourceImage=Image.FromStream(imageStream))aboutImage=new Bitmap(sourceImage);
        var header=new TableLayoutPanel{Dock=DockStyle.Top,Height=160,ColumnCount=2};header.ColumnStyles.Add(new(SizeType.Absolute,155));header.ColumnStyles.Add(new(SizeType.Percent,100));
        header.Controls.Add(new PictureBox{Name="TrackerAboutIcon",Image=aboutImage,Dock=DockStyle.Fill,SizeMode=PictureBoxSizeMode.Zoom,Margin=new(0,0,16,10)});
        var creditPanel=new Panel{Dock=DockStyle.Fill};creditPanel.Controls.Add(new Label{Dock=DockStyle.Fill,Text=Credits+"\r\n\r\n"+BuildInfo.CompiledText,Padding=new(0,14,0,0)});creditPanel.Controls.Add(new Label{Dock=DockStyle.Top,Height=42,Name="ProductVersion",Text=BuildInfo.DisplayName,Font=new Font(Font.FontFamily,16,FontStyle.Bold)});header.Controls.Add(creditPanel);
        var hash=new TextBox{Name="ExecutableHash",Dock=DockStyle.Bottom,Height=40,ReadOnly=true,Multiline=true,BorderStyle=BorderStyle.None,BackColor=about.BackColor,Text="Full-file SHA-256 (entire executable): calculating…"};creditPanel.Controls.Add(hash);hash.SendToBack();
        locationHints.SetToolTip(hash,"SHA-256 of every byte in Tracker.exe, including its embedded reference. For independent verification use a separate trusted tool and compare with a trusted published checksum.");
        bool hashStarted=false;about.Enter+=async(_,_)=>{if(hashStarted)return;hashStarted=true;string value=await Task.Run(()=>BuildInfo.ExecutableHash);UiThread.Run(this,()=>hash.Text="Full-file SHA-256 (entire executable):\r\n"+value);};
        var aboutText=new TextBox{Dock=DockStyle.Fill,Multiline=true,ReadOnly=true,TabStop=false,BorderStyle=BorderStyle.None,ScrollBars=ScrollBars.Vertical,Text="Full-file SHA-256 covers every byte, including the stored reference. For independent verification, calculate it with a separate trusted tool and compare it with the published checksum.\r\n\r\nExpected / Current integrity hashes exclude only the stored reference field. Expected was embedded when published; Current is calculated now. These two should match. Their value normally differs from the full-file hash because the scope is different.\r\n\r\nIndependent check in PowerShell, from the Tracker folder:\r\n(Get-FileHash .\\Tracker.exe -Algorithm SHA256).Hash\r\nCompare the result with the checksum supplied with the release.\r\n\r\nPortable document, project and knowledge tracker.\r\nC# / Windows Forms • Windows x64\r\n\r\nNo administrator rights, OCX registration or separate .NET installation required.\r\n\r\nPDF text extraction: PdfPig (Apache 2.0). License files are included with Tracker.\r\n\r\nTemporary sessions are cleaned on exit. Locked files are retried later; other applications' files and active Tracker sessions are protected. Library transaction files remain beside the data for safe updates. The .NET runtime may keep a separate extraction cache under %TEMP%\\.net."};
        var integrity=new TableLayoutPanel{Dock=DockStyle.Top,Height=100,ColumnCount=2,RowCount=3};integrity.ColumnStyles.Add(new(SizeType.Absolute,130));integrity.ColumnStyles.Add(new(SizeType.Percent,100));integrity.RowStyles.Add(new(SizeType.Absolute,32));integrity.RowStyles.Add(new(SizeType.Absolute,32));integrity.RowStyles.Add(new(SizeType.Percent,100));
        var expectedIntegrity=new TextBox{Name="ExpectedIntegrityHash",ReadOnly=true,Multiline=true,BorderStyle=BorderStyle.None,Dock=DockStyle.Fill,Text="Checking…",BackColor=about.BackColor};
        var currentIntegrity=new TextBox{Name="CurrentIntegrityHash",ReadOnly=true,Multiline=true,BorderStyle=BorderStyle.None,Dock=DockStyle.Fill,Text="Checking…",BackColor=about.BackColor};
        var integrityStatus=new Label{Name="IntegrityStatus",Dock=DockStyle.Fill,AutoEllipsis=true};
        integrity.Controls.Add(new Label{Text="Expected (embedded)",Dock=DockStyle.Fill},0,0);integrity.Controls.Add(expectedIntegrity,1,0);integrity.Controls.Add(new Label{Text="Current integrity hash",Dock=DockStyle.Fill},0,1);integrity.Controls.Add(currentIntegrity,1,1);integrity.Controls.Add(integrityStatus,0,2);integrity.SetColumnSpan(integrityStatus,2);
        string integrityHint="Build-integrity SHA-256 covers the executable except the 64-character field containing its embedded reference. Expected is the original published reference; Current is calculated now. These two should match. The full-file SHA-256 above includes that field and normally differs.";
        locationHints.SetToolTip(expectedIntegrity,integrityHint);locationHints.SetToolTip(currentIntegrity,integrityHint);
        bool checkingIntegrity=false;
        
        async Task CheckIntegrity()
        {
            if(checkingIntegrity)return;checkingIntegrity=true;integrityStatus.Text="Checking embedded build reference…";integrityStatus.ForeColor=SystemColors.ControlText;
            try
            {
                var check=await Task.Run(()=>BuildIntegrity.Inspect(BuildInfo.ExecutablePath));
                UiThread.Run(this,()=>{expectedIntegrity.Text=check.Expected;currentIntegrity.Text=check.Current;integrityStatus.Text=check.Status;integrityStatus.ForeColor=check.Matches?Color.DarkGreen:check.HasReference?Color.DarkRed:Color.DarkOrange;locationHints.SetToolTip(integrityStatus,check.Status+"\n\n"+integrityHint);});
            }
            finally{checkingIntegrity=false;}
        }
        tabs.SelectedIndexChanged+=(_,_)=>{if(tabs.SelectedTab==about)_ = CheckIntegrity();};
        about.Controls.Add(aboutText);about.Controls.Add(integrity);about.Controls.Add(header);
        var footer=new TableLayoutPanel{Name="SettingsActions",Dock=DockStyle.Bottom,Height=45,Padding=new(6),ColumnCount=3};footer.ColumnStyles.Add(new(SizeType.Percent,100));footer.ColumnStyles.Add(new(SizeType.Absolute,125));footer.ColumnStyles.Add(new(SizeType.Absolute,125));footer.Controls.Add(status);Controls.Add(footer);footer.SendToBack();
        var save=new Button{Dock=DockStyle.Fill};shortcuts.Register(save,"Save",Keys.Control|Keys.S,"Save the default user name for future notes, chronicles and recordings",dispatch:false);save.Click+=(_,_)=>Save();footer.Controls.Add(save);
        var cancel=new Button{Dock=DockStyle.Fill,DialogResult=DialogResult.Cancel};shortcuts.Register(cancel,"Cancel",Keys.Escape,"Close without saving changes",dispatch:false);footer.Controls.Add(cancel);CancelButton=cancel;AcceptButton=save;
    }
    void BuildLocations(TabPage page,string? libraryRoot)
    {
        page.AutoScroll=false;
        var layout=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=3,Margin=Padding.Empty};
        layout.ColumnStyles.Add(new(SizeType.Percent,100));layout.RowStyles.Add(new(SizeType.Absolute,34));layout.RowStyles.Add(new(SizeType.Percent,100));layout.RowStyles.Add(new(SizeType.Absolute,100));page.Controls.Add(layout);
        layout.Controls.Add(new Label{Dock=DockStyle.Fill,Text="Select a location to see its path and purpose. Locate opens File Explorer. Close Tracker before editing JSON.",Margin=new(0,0,0,4)},0,0);
        var list=new ListView{Name="LocationList",Dock=DockStyle.Fill,View=View.Details,FullRowSelect=true,MultiSelect=false,HideSelection=false,ShowItemToolTips=true,GridLines=true,Margin=Padding.Empty};
        list.Columns.Add("Location",180);list.Columns.Add("Status",130);list.Columns.Add("Path",420);layout.Controls.Add(list,0,1);
        var details=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,RowCount=2,Margin=new(0,7,0,0)};
        details.ColumnStyles.Add(new(SizeType.Percent,100));details.ColumnStyles.Add(new(SizeType.Absolute,130));details.RowStyles.Add(new(SizeType.Absolute,30));details.RowStyles.Add(new(SizeType.Percent,100));layout.Controls.Add(details,0,2);
        var path=new TextBox{Name="LocationPath",ReadOnly=true,Dock=DockStyle.Fill,Margin=new(0,3,6,3)};details.Controls.Add(path,0,0);
        var locate=new Button{Dock=DockStyle.Fill,Margin=new(0,0,0,3)};shortcuts.Register(locate,"Locate",Keys.Control|Keys.L,"Locate the selected file or folder in File Explorer");details.Controls.Add(locate,1,0);
        var purpose=new TextBox{Name="LocationPurpose",ReadOnly=true,Multiline=true,BorderStyle=BorderStyle.None,Dock=DockStyle.Fill,ScrollBars=ScrollBars.Vertical,TabStop=false,Margin=new(0,5,0,0),BackColor=page.BackColor};details.Controls.Add(purpose,0,1);details.SetColumnSpan(purpose,2);
        SettingsLocation? Selected()=>list.SelectedItems.Count==1?list.SelectedItems[0].Tag as SettingsLocation:null;
        void UpdateSelection()
        {
            var entry=Selected();path.Text=entry?.Path??"";purpose.Text=entry?.Purpose??"Select a location above.";locate.Enabled=entry?.Folder!=null;
            locationHints.SetToolTip(path,entry?.Path??"");
        }
        void LocateSelected(){if(Selected() is not {} entry||entry.Folder==null)return;try{Process.Start(LocateCommand(entry));}catch(Exception ex){status.Text=ex.Message;}}
        locate.Click+=(_,_)=>LocateSelected();list.ItemActivate+=(_,_)=>LocateSelected();list.SelectedIndexChanged+=(_,_)=>UpdateSelection();
        int index=0;
        foreach(var entry in Locations(appFolder,libraryRoot))
        {
            string availability=entry.IsFile?(File.Exists(entry.Path)?"Present":"Not present"):(entry.Folder==null?"No library":Directory.Exists(entry.Folder)?"Available":"Not present");
            var item=new ListViewItem(entry.Name){Tag=entry,ToolTipText=entry.Path+"\n\n"+entry.Purpose};item.SubItems.Add(availability);item.SubItems.Add(entry.Path);list.Items.Add(item);
            int locationIndex=index++;var key=Keys.Control|Keys.Alt|(locationIndex<10?(Keys)((int)Keys.D0+locationIndex):(Keys)((int)Keys.F1+locationIndex-10));
            shortcuts.Add(key,()=>{list.SelectedItems.Clear();item.Selected=true;item.EnsureVisible();UpdateSelection();LocateSelected();});
        }
        list.SizeChanged+=(_,_)=>list.Columns[2].Width=Math.Max(160,list.ClientSize.Width-list.Columns[0].Width-list.Columns[1].Width-SystemInformation.VerticalScrollBarWidth-4);
        if(list.Items.Count>0)list.Items[0].Selected=true;UpdateSelection();
    }
    Button AddButton(Control parent,string title,Keys key,string hint,Action action)
    {
        var button=new Button{AutoSize=true,MinimumSize=new(130,30)};shortcuts.Register(button,title,key,hint);button.Click+=(_,_)=>action();parent.Controls.Add(button);return button;
    }
    void OpenFolder(string path)
    {
        try{if(!Directory.Exists(path))throw new DirectoryNotFoundException("This folder has not been created or is unavailable.");Process.Start(new ProcessStartInfo(path){UseShellExecute=true});}
        catch(Exception ex){status.Text=ex.Message;}
    }
    internal bool Save(string libraryAction="")
    {
        try
        {
            LibraryLocation.SaveUserName(appFolder,userName.Text);
            LibraryAction=libraryAction;DialogResult=DialogResult.OK;return true;
        }
        catch(Exception ex){status.Text="Settings were not saved: "+ex.Message;return false;}
    }
    internal static ProcessStartInfo LocateCommand(SettingsLocation entry)
    {
        if(entry.IsFile&&File.Exists(entry.Path)){var info=new ProcessStartInfo("explorer.exe"){UseShellExecute=true};info.ArgumentList.Add("/select,");info.ArgumentList.Add(entry.Path);return info;}
        string? folder=entry.Folder;while(folder!=null&&!Directory.Exists(folder))folder=Path.GetDirectoryName(folder);
        return new ProcessStartInfo(folder??throw new DirectoryNotFoundException("This location is unavailable.")){UseShellExecute=true};
    }
    internal sealed record SettingsLocation(string Name,string Path,string? Folder,string Purpose,bool IsFile=false);
    internal static IEnumerable<SettingsLocation> Locations(string app,string? root)
    {
        yield return new("Application",app,app,"Portable executable and license files.");
        yield return new("Tracker settings JSON",LibraryLocation.SettingsPath(app),app,"Default user name, remembered library location and MainWindow placement (Left, Top, Width, Height, Maximized). Stored beside Tracker.exe.",true);
        yield return new("Temporary work files",TrackerTemp.Root,TrackerTemp.Root,"Disposable sessions, recordings, same-drive staging and committed-deletion cleanup. No live library data.");
        if(root==null){yield return new("Library files","Select a library to see its locations.",null,"No library is currently selected.");yield break;}
        yield return new("Library",root,root,"The complete portable library. Copy this folder to transfer the library.");
        yield return new("Active Folders tree JSON",FolderMap.FilePath(root),root,"Version and Roots; each folder has Id, Title, Expanded, KeywordsExpanded, Keywords and Children. Stores the hierarchy, keyword rules and saved normal openings.",true);
        yield return new("View settings JSON",LibraryViewState.FilePath(root),root,"Selected category, Active Folder, content filters, Include keywords preference and personalized column orders and widths by category.",true);
        yield return new("Import settings JSON",Path.Combine(root,ImportLocations.Filename),root,"Last source folder used for document and cabinet additions. Created when an import location is remembered.",true);
        foreach(string category in Library.Categories)
            yield return new(char.ToUpper(category[0])+category[1..]+" metadata",Path.Combine(root,category),Path.Combine(root,category),"Open the date folders here to find each attachment's *.tracker.json: title, author, year, details/keywords, review status and relative attachment link.");
        yield return new("Search index",Path.Combine(root,Library.IndexFilename),root,"SQLite metadata-search cache with library-relative paths. This is not a JSON file.",true);
        string pending=Path.Combine(root,Library.DeletePending);
        yield return new("Deletion recovery JSON",pending,pending,"Each operation subfolder contains operation.json with original/staged paths and commit status. Recovers interrupted deletions; removed after cleanup. Do not edit pending journals.");
        string committed=Path.Combine(TrackerTemp.Root,"committed-deletions");
        yield return new("Temporary deletion JSON",committed,committed,"operation.json in each library/operation subfolder tracks committed cleanup awaiting removal. No live records depend on these files; Tracker cleans them automatically.");
        yield return new("JSON backups",root,root,"Previous JSON content may be saved beside the original as *.json.bak. These are manual-recovery copies, not additional records. App settings backups sit beside Tracker.exe.");
    }
    protected override bool ProcessCmdKey(ref Message message,Keys keys)
    {
        if(keys==(Keys.Control|Keys.S)){Save();return true;}
        return shortcuts.Process(keys)||base.ProcessCmdKey(ref message,keys);
    }
    protected override void Dispose(bool disposing){base.Dispose(disposing);if(disposing){shortcuts.Dispose();locationHints.Dispose();aboutImage.Dispose();}}
}
