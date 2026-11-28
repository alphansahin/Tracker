namespace Tracker;

internal sealed class DeleteRecordsDialog : TrackerForm
{
    readonly ShortcutHints shortcuts=new();
    public DeleteRecordsDialog(int count)
    {
        Text="Permanently delete records";Width=620;Height=230;StartPosition=FormStartPosition.CenterParent;FormBorderStyle=FormBorderStyle.FixedDialog;MaximizeBox=MinimizeBox=false;
        var description=new Label{Text=$"Permanently delete {count:N0} checked records and their attachment files?\r\n\r\nThe JSON metadata and corresponding files will be removed from the library. This cannot be undone in Tracker.",Dock=DockStyle.Fill,Padding=new(12)};
        var buttons=new FlowLayoutPanel{Dock=DockStyle.Bottom,Height=45,FlowDirection=FlowDirection.RightToLeft};var remove=new Button{DialogResult=DialogResult.OK,AutoSize=true};var cancel=new Button{DialogResult=DialogResult.Cancel,AutoSize=true};buttons.Controls.AddRange([cancel,remove]);
        shortcuts.Register(remove,"Delete permanently",Keys.Alt|Keys.D,"Permanently remove the checked records' JSON metadata and independently owned attachments");shortcuts.Register(cancel,"Cancel",Keys.Escape,"Close without deleting anything");
        KeyPreview=true;KeyDown+=(_,e)=>{if(shortcuts.Process(e.KeyData))e.SuppressKeyPress=true;};Controls.Add(description);Controls.Add(buttons);CancelButton=cancel;
    }
    protected override void Dispose(bool disposing){if(disposing)shortcuts.Dispose();base.Dispose(disposing);}
}

