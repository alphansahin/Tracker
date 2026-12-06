namespace Tracker;

public sealed partial class MainForm
{
    Panel? resultsHost;
    Library? gridsOwner;
    readonly Dictionary<string,ResultsGrid> resultGrids=new(StringComparer.Ordinal);
    int resultGridResizes;
    void ActivateResultGrid()
    {
        if(!ReferenceEquals(gridsOwner,library))
        {
            replacingRows=true;
            try{foreach(var old in resultGrids.Values){old.Items=[];old.RowCount=0;}rows=[];}
            finally{replacingRows=false;}
            gridsOwner=library;
        }
        if(!resultGrids.TryGetValue(Category,out var next))
        {
            next=new ResultsGrid{Dock=DockStyle.Fill,ReadOnly=false,VirtualMode=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,AutoGenerateColumns=false,SelectionMode=DataGridViewSelectionMode.FullRowSelect,MultiSelect=true,RowHeadersVisible=false,Visible=false};
            ConfigureResultGrid(next,Category);
            resultGrids[Category]=next;resultsHost!.Controls.Add(next);resultsHost.Controls.SetChildIndex(next,0);
        }
        if(ReferenceEquals(next,grid))return;
        grid.Visible=false;grid=next;rows=next.Items;grid.Visible=true;grid.BringToFront();
    }
    void ConfigureResultGrid(ResultsGrid view,string category)
    {
        view.CategoryName=category;view.AllowUserToOrderColumns=true;
        ConfigureDocumentDrop(view);
        ConfigurePdfCopyDrag(view);
        view.Font=new Font("Microsoft Sans Serif",8.25f);view.AllowUserToResizeRows=false;view.AutoSizeRowsMode=DataGridViewAutoSizeRowsMode.None;
        view.DefaultCellStyle.Padding=Padding.Empty;view.DefaultCellStyle.WrapMode=DataGridViewTriState.False;view.RowTemplate.Height=17;
        view.ColumnHeadersHeightSizeMode=DataGridViewColumnHeadersHeightSizeMode.DisableResizing;view.ColumnHeadersHeight=20;view.BackgroundColor=SystemColors.Window;
        view.Columns.Add(new DataGridViewCheckBoxColumn{Name="Checked",HeaderText="✓",Width=24,FlatStyle=FlatStyle.Flat,ReadOnly=true});
        // The custom-painted virtual checkbox has no native editing hit target.
        // Toggle the entire cell explicitly, exactly once, including a double-click's second click.
        view.CellMouseClick+=(_,e)=>{if(e.Button==MouseButtons.Left)ToggleResultCheck(view,e.ColumnIndex,e.RowIndex);};
        view.CellMouseDoubleClick+=(_,e)=>{if(e.Button==MouseButtons.Left)ToggleResultCheck(view,e.ColumnIndex,e.RowIndex);};
        foreach(var (name,width) in new (string,int)[]{("Date",85),("Source",100),("Status",95),("Issue",160),("Score",55),("Title",380),("Author",170),("Year",60),("Venue",100),("Extension",70),("AddedVia",80),("Path",250)})
            view.Columns.Add(new DataGridViewTextBoxColumn{Name=name,HeaderText=name,Width=width,ReadOnly=true,SortMode=DataGridViewColumnSortMode.Programmatic});
        view.Columns["AddedVia"]!.HeaderText="Added via";
        view.Columns["Checked"]!.ToolTipText="Click the header checkbox to check all results in the current filtered list, including rows below the scroll area; click again to clear them. Ctrl+A checks all; Ctrl+Shift+A clears all. "+PdfCopyHint;
        view.Columns["Checked"]!.HeaderCell.AccessibilityObject.Name="Check or clear all results in the current filtered list";
        view.Columns["Title"]!.ToolTipText="Click to sort. "+PdfCopyHint;
        view.Columns["Issue"]!.ToolTipText="Known metadata and attachment-link problems, or No issue. Click to sort; hover a row for details.";
        ApplyResultColumnOrder(view,savedColumnOrders.GetValueOrDefault(category));
        ApplyResultColumnWidths(view,savedColumnWidths.GetValueOrDefault(category));
        view.ColumnDisplayIndexChanged+=(_,_)=>ScheduleColumnOrderSave(view);
        view.ColumnWidthChanged+=(_,_)=>ScheduleColumnWidthSave(view);
        view.CellValueNeeded+=(_,e)=>
        {
            if(e.RowIndex<0||e.RowIndex>=view.Items.Count) return; var r=view.Items[e.RowIndex];
            e.Value=view.Columns[e.ColumnIndex].Name switch {"Checked"=>checks.Contains(Key(r)),"Date"=>r.Date,"Source"=>r.Source,"Status"=>r.Status,"Issue"=>library?.IssueFor(r)?.Summary??"No issue","Score"=>r.Score,"Title"=>r.Title,"Author"=>r.Author,"Year"=>r.Year,"Venue"=>r.Venue,"Extension"=>r.Extension,"AddedVia"=>r.AddedVia,"Path"=>r.AttachmentPath,_=>""};
        };
        view.CellValuePushed+=(_,e)=>{ if(e.ColumnIndex==0&&e.RowIndex>=0&&e.RowIndex<view.Items.Count) { if(e.Value is true) checks.Add(Key(view.Items[e.RowIndex])); else checks.Remove(Key(view.Items[e.RowIndex]));InvalidatePdfCopySelection(); } };
        view.ShowCellToolTips=true;
        view.CellFormatting+=FormatIssueCell;
        view.CellToolTipTextNeeded+=IssueToolTip;
        view.CellPainting+=(_,e)=>
        {
            if(e.ColumnIndex==0&&e.RowIndex==-1){PaintResultCheckHeader(view,e);return;}
            if(e.ColumnIndex!=0||e.RowIndex<0||e.RowIndex>=view.Items.Count)return;
            e.Paint(e.ClipBounds,DataGridViewPaintParts.Background|DataGridViewPaintParts.SelectionBackground|DataGridViewPaintParts.Border);
            int size=Math.Min(13,e.CellBounds.Height-4);var bounds=new Rectangle(e.CellBounds.Left+(e.CellBounds.Width-size)/2,e.CellBounds.Top+(e.CellBounds.Height-size)/2,size,size);
            ControlPaint.DrawCheckBox(e.Graphics!,bounds,checks.Contains(Key(view.Items[e.RowIndex]))?ButtonState.Checked:ButtonState.Normal);e.Handled=true;
        };
        view.CurrentCellDirtyStateChanged+=(_,_)=>{if(view.IsCurrentCellDirty)view.CommitEdit(DataGridViewDataErrorContexts.Commit);};
        view.SelectionChanged+=(_,_)=>{if(ReferenceEquals(view,grid)&&!replacingRows)UpdateDetails();}; view.CellDoubleClick+=(_,e)=>{if(ReferenceEquals(view,grid)&&e.RowIndex>=0&&e.ColumnIndex!=0)Attempt(OpenSelected);};
        view.ColumnHeaderMouseClick+=(_,e)=>{if(!ReferenceEquals(view,grid))return;if(e.ColumnIndex==0){if(e.Button==MouseButtons.Left)SetVisibleResultChecks(view,ResultCheckHeaderState(view)!=CheckState.Checked);return;} string name=view.Columns[e.ColumnIndex].Name; sortAscending=name==sortField?!sortAscending:true; sortField=name; RunSearch();};
        view.KeyDown+=(_,e)=>
        {
            if(!ReferenceEquals(view,grid))return;
            if(e.KeyCode==Keys.Enter){e.SuppressKeyPress=true;Attempt(OpenSelected);}
            else if(e.KeyCode==Keys.Space && !e.Control && !e.Alt)
            {
                e.SuppressKeyPress=true;
                foreach(DataGridViewRow selected in view.SelectedRows)if(selected.Index<view.Items.Count){string key=Key(view.Items[selected.Index]);if(!checks.Remove(key))checks.Add(key);}
                InvalidatePdfCopySelection();
                view.Invalidate();
            }
            else if(e.Control&&e.KeyCode==Keys.A){e.SuppressKeyPress=true;SetVisibleResultChecks(view,!e.Shift);}
            else if(e.KeyCode==Keys.Delete){e.SuppressKeyPress=true;Attempt(Delete);}
        };
    }
    void ToggleResultCheck(ResultsGrid view,int column,int row)
    {
        if(!ReferenceEquals(view,grid)||column!=0||row<0||row>=view.Items.Count)return;
        string key=Key(view.Items[row]);if(!checks.Remove(key))checks.Add(key);InvalidatePdfCopySelection();view.InvalidateCell(0,row);
    }
    void InvalidateResultCheckHeader(ResultsGrid view)
    {
        view.CheckHeaderDirty=true;if(view.Columns.Count>0&&!view.IsDisposed)view.InvalidateCell(0,-1);
    }
    CheckState ResultCheckHeaderState(ResultsGrid view)
    {
        if(!view.CheckHeaderDirty)return view.CachedCheckHeaderState;
        bool any=false,all=view.Items.Count>0;
        if(checks.Count>0)foreach(var record in view.Items){bool selected=checks.Contains(Key(record));any|=selected;all&=selected;if(any&&!all)break;}
        else all=false;
        view.CachedCheckHeaderState=all?CheckState.Checked:any?CheckState.Indeterminate:CheckState.Unchecked;view.CheckHeaderDirty=false;
        return view.CachedCheckHeaderState;
    }
    void SetVisibleResultChecks(ResultsGrid view,bool selected)
    {
        if(!ReferenceEquals(view,grid)||view.Items.Count==0)return;
        foreach(var record in view.Items){if(selected)checks.Add(Key(record));else checks.Remove(Key(record));}
        InvalidatePdfCopySelection();view.Invalidate();
    }
    void PaintResultCheckHeader(ResultsGrid view,DataGridViewCellPaintingEventArgs e)
    {
        e.Paint(e.ClipBounds,DataGridViewPaintParts.Background|DataGridViewPaintParts.Border);
        var state=ResultCheckHeaderState(view);
        if(Application.RenderWithVisualStyles)
        {
            var glyph=view.Items.Count==0?System.Windows.Forms.VisualStyles.CheckBoxState.UncheckedDisabled:state==CheckState.Checked?System.Windows.Forms.VisualStyles.CheckBoxState.CheckedNormal:state==CheckState.Indeterminate?System.Windows.Forms.VisualStyles.CheckBoxState.MixedNormal:System.Windows.Forms.VisualStyles.CheckBoxState.UncheckedNormal;
            var size=CheckBoxRenderer.GetGlyphSize(e.Graphics!,glyph);CheckBoxRenderer.DrawCheckBox(e.Graphics!,new Point(e.CellBounds.Left+(e.CellBounds.Width-size.Width)/2,e.CellBounds.Top+(e.CellBounds.Height-size.Height)/2),glyph);
        }
        else
        {
            var bounds=new Rectangle(e.CellBounds.Left+(e.CellBounds.Width-13)/2,e.CellBounds.Top+(e.CellBounds.Height-13)/2,13,13);
            var style=view.Items.Count==0?ButtonState.Inactive:state==CheckState.Unchecked?ButtonState.Normal:ButtonState.Checked;
            if(state==CheckState.Indeterminate)ControlPaint.DrawMixedCheckBox(e.Graphics!,bounds,style);else ControlPaint.DrawCheckBox(e.Graphics!,bounds,style);
        }
        e.Handled=true;
    }
}
