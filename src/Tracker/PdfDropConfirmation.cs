using System.Runtime.InteropServices;

namespace Tracker;

// A modal window on the OLE source thread re-enters its drag loop and can deadlock
// with the target. Keep the confirmation on a separate STA, with no source owner.
internal static class PdfDropConfirmation
{
    [DllImport("user32.dll",CharSet=CharSet.Unicode,EntryPoint="MessageBoxW")]
    static extern int MessageBoxNative(nint owner,string text,string caption,uint flags);
    [DllImport("user32.dll")] static extern nint WindowFromPoint(Point point);
    [DllImport("user32.dll")] static extern nint GetAncestor(nint window,uint flags);
    [DllImport("user32.dll")] static extern bool SetForegroundWindow(nint window);

    internal static bool WaitForValidation(Task<PdfCopyBatch> task,CancellationTokenSource cancellation)
    {
        bool completed=false;Exception? failure=null;
        var thread=new Thread(()=>
        {
            try
            {
                using var progress=new Form{Text="Checking attachments",Width=350,Height=130,StartPosition=FormStartPosition.CenterScreen,FormBorderStyle=FormBorderStyle.FixedDialog,MinimizeBox=false,MaximizeBox=false,ShowInTaskbar=false,TopMost=true};
                progress.Controls.Add(new Label{Dock=DockStyle.Fill,Text="Checking files and total size…",Padding=new(12)});
                var cancel=new Button{Dock=DockStyle.Bottom,Height=30,Text="Cancel",DialogResult=DialogResult.Cancel};progress.Controls.Add(cancel);progress.CancelButton=cancel;
                progress.Shown+=async(_,_)=>
                {
                    try{await task;if(!progress.IsDisposed)progress.DialogResult=DialogResult.OK;}
                    catch{if(!progress.IsDisposed)progress.DialogResult=DialogResult.Abort;}
                };
                completed=progress.ShowDialog()==DialogResult.OK;
                if(!completed)cancellation.Cancel();
            }
            catch(Exception ex){failure=ex;cancellation.Cancel();}
        }){IsBackground=true,Name="Tracker PDF availability check"};
        thread.SetApartmentState(ApartmentState.STA);thread.Start();thread.Join();
        if(failure!=null)throw new InvalidOperationException("File availability check could not open.",failure);
        return completed;
    }

    internal static bool Ask(PdfCopyBatch batch,Point release)
    {
        nint target=GetAncestor(WindowFromPoint(release),2);
        bool approved=false;Exception? failure=null;
        var thread=new Thread(()=>
        {
            try
            {
                // YES/NO, question, default No, foreground and topmost. No disabling
                // of the source or target and no nested message loop on either STA.
                approved=MessageBoxNative(0,batch.ConfirmationText,"Confirm copy",0x4|0x20|0x100|0x10000|0x40000)==6;
                if(approved&&target!=0)SetForegroundWindow(target);
            }
            catch(Exception ex){failure=ex;}
        }){IsBackground=true,Name="Tracker PDF copy confirmation"};
        thread.SetApartmentState(ApartmentState.STA);thread.Start();thread.Join();
        if(failure!=null)throw new InvalidOperationException("Copy confirmation could not open.",failure);
        return approved;
    }
}
