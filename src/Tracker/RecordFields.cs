namespace Tracker;

internal sealed class RecordFields : UserControl
{
    readonly Dictionary<string,TextBox> inputs=[];
    readonly ShortcutHints shortcuts=new();
    readonly ComboBox review=new() { DropDownStyle=ComboBoxStyle.DropDownList, Dock=DockStyle.Fill };
    readonly ComboBox category=new() { DropDownStyle=ComboBoxStyle.DropDownList, Dock=DockStyle.Fill };
    readonly CheckBox autofill=new(){Text="Autofill from selected file (Alt+F)",AutoSize=true,Anchor=AnchorStyles.Left,Name="Autofill"};
    readonly Label autofillStatus=new(){Dock=DockStyle.Fill,AutoEllipsis=true,Text="PDF: suggest metadata and copy up to 10 pages, leaving the last 2 (at least 1 page). Review before saving."};
    readonly ToolTip autofillHints=new(){AutoPopDelay=20000,ShowAlways=true};
    readonly HashSet<string> edited=[];
    readonly Dictionary<string,string> beforeAutofill=[];
    readonly TextBox location=new(){ReadOnly=true,Dock=DockStyle.Fill};
    CancellationTokenSource? autofillCancellation;
    Button saveButton=null!;
    bool applyingAutofill;
    internal Task AutofillTask {get;private set;}=Task.CompletedTask;
    public event Action? Accepted;
    public event Action? Cancelled;
    public IReadOnlyCollection<string> EditedFields=>edited;
    [System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)]
    internal bool AutofillEnabled {get=>autofill.Checked;set=>autofill.Checked=value;}
    public Record Value { get; }
    public string? SelectedFile { get; private set; }
    public RecordFields(Record original,bool creating=false,string? selectedFile=null,bool textOnly=false,bool showBrowse=true,bool showActions=true,IEnumerable<string>? protectedFields=null,bool lockCategory=false)
    {
        Value=original.Copy(); Value.MetadataPath=original.MetadataPath;
        SelectedFile=selectedFile;
        bool chooseAttachment=creating&&!textOnly;
        Dock=DockStyle.Fill;if(protectedFields!=null)edited.UnionWith(protectedFields);
        var table=new TableLayoutPanel { Dock=DockStyle.Fill, ColumnCount=2, Padding=new(12), AutoScroll=true };
        table.ColumnStyles.Add(new(SizeType.Absolute,110)); table.ColumnStyles.Add(new(SizeType.Percent,100)); Controls.Add(table);
        void Field(string label,string value,bool multiline=false)
        {
            int row=table.RowCount++; table.RowStyles.Add(new(multiline?SizeType.Percent:SizeType.Absolute,multiline?100:34));
            table.Controls.Add(new Label { Text=label,AutoSize=true,Anchor=AnchorStyles.Left },0,row);
            // Zero removes the native edit control's default typing/paste cap.
            TextBox box=multiline?new TextBox{MaxLength=0}:new SingleLineMetadataBox();
            box.Text=value;box.Dock=DockStyle.Fill;box.Multiline=multiline;box.AcceptsReturn=multiline;box.ScrollBars=multiline?ScrollBars.Vertical:ScrollBars.None;
            box.Name=label;inputs[label]=box; table.Controls.Add(box,1,row);
            if(!creating&&!string.IsNullOrWhiteSpace(value))edited.Add(label);
            box.TextChanged+=(_,_)=>{if(!applyingAutofill)edited.Add(label);};
        }
        int attachmentRow=table.RowCount++;table.RowStyles.Add(new(SizeType.Absolute,34));table.Controls.Add(new Label{Text="File location",AutoSize=true,Anchor=AnchorStyles.Left},0,attachmentRow);
        var fileRow=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,Margin=Padding.Empty};fileRow.ColumnStyles.Add(new(SizeType.Percent,100));fileRow.ColumnStyles.Add(new(SizeType.Absolute,chooseAttachment&&showBrowse?140:0));
        location.Text=selectedFile??(Value.MetadataPath.Length>0?Value.AttachmentPath:chooseAttachment?(showBrowse?"Choose a file using Browse…":"Select a file in the file list"):"Text attachment created when saved");
        autofillHints.SetToolTip(location,location.Text);location.TextChanged+=(_,_)=>autofillHints.SetToolTip(location,location.Text);
        var browse=new Button{Text="Browse…",Dock=DockStyle.Fill,Visible=chooseAttachment&&showBrowse};fileRow.Controls.Add(location,0,0);fileRow.Controls.Add(browse,1,0);table.Controls.Add(fileRow,1,attachmentRow);
        browse.Click+=(_,_)=>{using var picker=new OpenFileDialog();if(picker.ShowDialog(this)!=DialogResult.OK)return;SelectAttachment(picker.FileName);};
        shortcuts.Register(browse,"Browse…",Keys.Alt|Keys.B,"Choose an attachment for this record");
        int autofillRow=table.RowCount++;table.RowStyles.Add(new(SizeType.Absolute,textOnly?0:60));
        var autofillPanel=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=2,Margin=Padding.Empty,Visible=!textOnly};
        autofillPanel.RowStyles.Add(new(SizeType.Absolute,26));autofillPanel.RowStyles.Add(new(SizeType.Percent,100));
        autofillPanel.Controls.Add(autofill);autofillPanel.Controls.Add(autofillStatus);table.Controls.Add(autofillPanel,1,autofillRow);
        autofill.Enabled=!textOnly&&(chooseAttachment||selectedFile!=null||Value.MetadataPath.Length>0);
        autofill.AccessibleDescription="Toggle local autofill (Alt+F). PDF title/author and text from max(1, min(10, page count - 2)) initial pages; complete TXT/MD text. Details / keywords has no application character cap. Manually edited fields are kept. Existing records fill empty fields only. Unchecking cancels pending autofill and keeps already filled text.";
        autofillHints.SetToolTip(autofill,autofill.AccessibleDescription);
        shortcuts.Add(Keys.Alt|Keys.F,()=>{if(autofill.Enabled)autofill.Checked=!autofill.Checked;});
        autofill.CheckedChanged+=(_,_)=>{if(autofill.Checked)AutofillTask=AutofillAsync();else{CancelAutofill();SetAutofillStatus("Autofill off. Any text already filled remains editable.");}};
        Field("Title",Value.Title); Field("Author",Value.Author); Field("Year",Value.Year); Field("Venue",Value.Venue); Field("Source",Value.Source); Field("Score (0–100)",Value.Score);
        int row=table.RowCount++; table.RowStyles.Add(new(SizeType.Absolute,34)); table.Controls.Add(new Label{Text="Review",AutoSize=true},0,row);
        review.Items.AddRange(["Unreviewed","Abstract","Skim","Read"]); review.SelectedIndex=int.TryParse(Value.Review,out var n)&&n>=1&&n<=4?n-1:0; table.Controls.Add(review,1,row);
        row=table.RowCount++; table.RowStyles.Add(new(SizeType.Absolute,34)); table.Controls.Add(new Label{Text="Category",AutoSize=true},0,row);
        category.Items.AddRange(Library.Categories); category.SelectedItem=Value.Category;category.Enabled=!lockCategory; table.Controls.Add(category,1,row);
        row=table.RowCount++;table.RowStyles.Add(new(SizeType.Absolute,26));table.Controls.Add(new Label{Text="Added via",AutoSize=true,Anchor=AnchorStyles.Left},0,row);
        var addedVia=new Label{Text=creating?(textOnly||showActions?"Single":"Bulk"):Value.AddedVia,Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,Name="AddedVia"};table.Controls.Add(addedVia,1,row);
        autofillHints.SetToolTip(addedVia,"How this document was added: Single, Bulk or Unknown.");
        Field("Details / keywords",Value.Details,true);
        row=table.RowCount++; table.RowStyles.Add(new(SizeType.Absolute,showActions?72:0));
        var buttons=new TableLayoutPanel {Dock=DockStyle.Fill,ColumnCount=2,RowCount=2,Margin=Padding.Empty,Visible=showActions};for(int i=0;i<2;i++){buttons.ColumnStyles.Add(new(SizeType.Percent,50));buttons.RowStyles.Add(new(SizeType.Percent,50));}
        var save=new Button { Text=creating?"Create":"Update details",AutoSize=true }; var cancel=new Button { Text="Cancel",DialogResult=DialogResult.None };
        saveButton=save;
        buttons.Controls.Add(save); buttons.Controls.Add(cancel); table.Controls.Add(buttons,1,row); cancel.Click+=(_,_)=>Cancelled?.Invoke();
        var clearKeywords=new Button{Text="Clear keywords",AutoSize=true};var clear=new Button{Text="Clear entries",AutoSize=true};buttons.Controls.Add(clearKeywords);buttons.Controls.Add(clear);
        foreach(var button in new[]{save,cancel,clearKeywords,clear}){button.AutoSize=false;button.Dock=DockStyle.Fill;}
        shortcuts.Register(save,creating?"Create":"Update details",Keys.Control|Keys.S,"Save the record's details and review information",dispatch:showActions);shortcuts.Register(cancel,"Cancel",Keys.Escape,"Close this form without saving changes",dispatch:showActions);
        shortcuts.Register(clearKeywords,"Clear keywords",Keys.Alt|Keys.K,"Clear the details and keywords text while keeping the other fields",dispatch:showActions);shortcuts.Register(clear,"Clear entries",Keys.Alt|Keys.A,"Clear the editable fields while retaining the attachment selection",dispatch:showActions);
        clearKeywords.Click+=(_,_)=>{autofill.Checked=false;inputs["Details / keywords"].Clear();};
        clear.Click+=(_,_)=>{autofill.Checked=false;foreach(var box in inputs.Values)box.Clear();review.SelectedIndex=0;inputs["Title"].Focus();};
        save.Click+=(_,_)=>
        {
            if(chooseAttachment&&(SelectedFile==null||!File.Exists(SelectedFile))){SetAutofillStatus("Select an available attachment before creating the record.");return;}
            if(string.IsNullOrWhiteSpace(inputs["Title"].Text)) { MessageBox.Show(this,"Enter a title."); return; }
            string score=inputs["Score (0–100)"].Text.Trim();
            if(score.Length>0 && score!="-" && (!int.TryParse(score,out int s)||s<0||s>100)) { MessageBox.Show(this,"Score must be blank, '-' or an integer from 0 to 100."); return; }
            Value.Title=inputs["Title"].Text; Value.Author=inputs["Author"].Text; Value.Year=inputs["Year"].Text; Value.Venue=inputs["Venue"].Text;
            Value.Source=inputs["Source"].Text; Value.Score=score; Value.Review=(review.SelectedIndex+1).ToString(); Value.Category=(string)category.SelectedItem!; Value.Details=inputs["Details / keywords"].Text;
            Accepted?.Invoke();
        };
    }
    internal Record ReadDraft()
    {
        Value.Title=inputs["Title"].Text;Value.Author=inputs["Author"].Text;Value.Year=inputs["Year"].Text;Value.Venue=inputs["Venue"].Text;
        Value.Source=inputs["Source"].Text;Value.Score=inputs["Score (0–100)"].Text.Trim();Value.Review=(review.SelectedIndex+1).ToString();Value.Category=(string)category.SelectedItem!;Value.Details=inputs["Details / keywords"].Text;
        return Value;
    }
    async Task AutofillAsync()
    {
        CancelAutofill();
        string path=SelectedFile??(Value.MetadataPath.Length>0?Value.AttachmentPath:"");
        if(path.Length==0){SetAutofillStatus("Select a file. Autofill will run after you select it.");return;}
        var cancellation=new CancellationTokenSource();autofillCancellation=cancellation;
        saveButton.Enabled=false;SetAutofillStatus("Reading selected file… You can continue editing or uncheck Autofill to cancel.");
        try
        {
            var result=await Task.Run(()=>DocumentAutofill.Read(path,cancellation.Token));
            UiThread.Run(this,()=>
            {
                if(cancellation.IsCancellationRequested||autofillCancellation!=cancellation)return;
                applyingAutofill=true;
                try{foreach(var (field,text) in result.Fields)if(!edited.Contains(field)&&!string.IsNullOrWhiteSpace(text)){beforeAutofill.TryAdd(field,inputs[field].Text);inputs[field].Text=text;}}
                finally{applyingAutofill=false;}
                SetAutofillStatus(result.Message);
            });
        }
        catch(OperationCanceledException){}
        catch(Exception ex)
        {
            UiThread.Run(this,()=>{if(!cancellation.IsCancellationRequested&&autofillCancellation==cancellation)
                SetAutofillStatus("Could not autofill this file (it may be protected or damaged). Enter details manually. "+ex.Message);});
        }
        finally
        {
            UiThread.Run(this,()=>{if(autofillCancellation==cancellation){saveButton.Enabled=true;autofillCancellation=null;}});
            cancellation.Dispose();
        }
    }
    internal void SelectAttachment(string path)
    {
        CancelAutofill();SelectedFile=path;location.Text=path;applyingAutofill=true;
        try
        {
            foreach(var (field,text) in beforeAutofill)if(!edited.Contains(field))inputs[field].Text=text;
            beforeAutofill.Clear();
            if(!edited.Contains("Title"))inputs["Title"].Text=Path.GetFileNameWithoutExtension(path);
        }
        finally{applyingAutofill=false;}
        if(autofill.Checked)AutofillTask=AutofillAsync();
    }
    void SetAutofillStatus(string message){autofillStatus.Text=message;autofillHints.SetToolTip(autofillStatus,message);}
    void CancelAutofill(){autofillCancellation?.Cancel();autofillCancellation=null;if(saveButton!=null)saveButton.Enabled=true;}
    protected override bool ProcessCmdKey(ref Message msg,Keys keyData)=>shortcuts.Process(keyData)||base.ProcessCmdKey(ref msg,keyData);
    internal bool ExecuteShortcut(Keys keys)=>shortcuts.Process(keys);
    internal void CancelPending()=>CancelAutofill();
    protected override void Dispose(bool disposing){if(disposing){CancelAutofill();autofillHints.Dispose();shortcuts.Dispose();}base.Dispose(disposing);}
}
