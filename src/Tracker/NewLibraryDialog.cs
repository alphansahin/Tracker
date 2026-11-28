namespace Tracker;

internal sealed class NewLibraryDialog : TrackerForm
{
    readonly ShortcutHints shortcuts=new();
    public string? LibraryRoot{get;private set;}
    public NewLibraryDialog(string parent)
    {
        Text="New library";Width=680;Height=230;MinimumSize=new(560,230);StartPosition=FormStartPosition.CenterParent;
        var layout=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new(12),ColumnCount=3,RowCount=4};layout.ColumnStyles.Add(new(SizeType.Absolute,90));layout.ColumnStyles.Add(new(SizeType.Percent,100));layout.ColumnStyles.Add(new(SizeType.Absolute,140));
        layout.RowStyles.Add(new(SizeType.Absolute,34));layout.RowStyles.Add(new(SizeType.Absolute,34));layout.RowStyles.Add(new(SizeType.Percent,100));layout.RowStyles.Add(new(SizeType.Absolute,36));Controls.Add(layout);
        var location=new TextBox{ReadOnly=true,Text=parent,Dock=DockStyle.Fill};var name=new TextBox{Text="New library",Dock=DockStyle.Fill};var browse=new Button{Dock=DockStyle.Fill};
        layout.Controls.Add(new Label{Text="Location",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft},0,0);layout.Controls.Add(location,1,0);layout.Controls.Add(browse,2,0);
        layout.Controls.Add(new Label{Text="Library name",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft},0,1);layout.Controls.Add(name,1,1);layout.SetColumnSpan(name,2);
        var preview=new Label{Dock=DockStyle.Fill,AutoEllipsis=true,TextAlign=ContentAlignment.MiddleLeft};layout.Controls.Add(preview,0,2);layout.SetColumnSpan(preview,3);
        void Preview()=>preview.Text="Create in: "+location.Text+Path.DirectorySeparatorChar+name.Text;
        location.TextChanged+=(_,_)=>Preview();name.TextChanged+=(_,_)=>Preview();Preview();
        var actions=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,Margin=Padding.Empty};actions.ColumnStyles.Add(new(SizeType.Percent,50));actions.ColumnStyles.Add(new(SizeType.Percent,50));layout.Controls.Add(actions,1,3);layout.SetColumnSpan(actions,2);
        var create=new Button{Dock=DockStyle.Fill};var cancel=new Button{Dock=DockStyle.Fill,DialogResult=DialogResult.Cancel};actions.Controls.Add(create);actions.Controls.Add(cancel);CancelButton=cancel;
        shortcuts.Register(browse,"Browse…",Keys.Alt|Keys.B,"Choose the parent directory for the new library");shortcuts.Register(create,"Create",Keys.Control|Keys.S,"Create a new named library without overwriting an existing folder");shortcuts.Register(cancel,"Cancel",Keys.Escape,"Close without creating a library");
        browse.Click+=(_,_)=>{using var picker=new FolderBrowserDialog{Description="Choose the parent folder for the new library",UseDescriptionForTitle=true,SelectedPath=location.Text};if(picker.ShowDialog(this)==DialogResult.OK)location.Text=picker.SelectedPath;};
        create.Click+=(_,_)=>{try{LibraryRoot=LibraryLocation.CreateNew(location.Text,name.Text);DialogResult=DialogResult.OK;}catch(Exception ex){MessageBox.Show(this,ex.Message,"New library",MessageBoxButtons.OK,MessageBoxIcon.Error);}};
        Shown+=(_,_)=>{name.Focus();name.SelectAll();};
    }
    protected override bool ProcessCmdKey(ref Message msg,Keys keyData)=>shortcuts.Process(keyData)||base.ProcessCmdKey(ref msg,keyData);
    protected override void Dispose(bool disposing){if(disposing)shortcuts.Dispose();base.Dispose(disposing);}
}

