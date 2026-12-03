using System.Runtime.InteropServices;
using System.Diagnostics;

namespace Tracker;

public sealed partial class MainForm
{
    static class NativePdfTestInput
    {
        [DllImport("user32.dll")] internal static extern bool SetCursorPos(int x,int y);
        [DllImport("user32.dll")] internal static extern void mouse_event(uint flags,uint x,uint y,uint data,nuint extra);
        [DllImport("user32.dll")] internal static extern bool SetWindowPos(nint window,nint after,int x,int y,int width,int height,uint flags);
        [DllImport("user32.dll")] internal static extern bool PostMessage(nint window,uint message,nuint wparam,nint lparam);
        internal delegate bool WindowCallback(nint window,nint parameter);
        [DllImport("user32.dll")] internal static extern bool EnumWindows(WindowCallback callback,nint parameter);
        [DllImport("user32.dll")] internal static extern uint GetWindowThreadProcessId(nint window,out uint process);
        [DllImport("user32.dll",CharSet=CharSet.Unicode)] internal static extern int GetClassName(nint window,System.Text.StringBuilder name,int length);
        [DllImport("user32.dll")] internal static extern nint GetDlgItem(nint window,int id);
        [DllImport("user32.dll")] internal static extern bool GetWindowRect(nint window,out Rect rect);
        [StructLayout(LayoutKind.Sequential)] internal struct Rect{internal int Left,Top,Right,Bottom;}
    }
    internal void VerifyNativePdfCopy(string scratch,Action<bool,string> check,bool explorer=false,bool cabinet=false,bool large=false)
    {
        var trace=new System.Collections.Concurrent.ConcurrentQueue<string>();
        string root=LibraryLocation.CreateNew(scratch,"Native PDF copy library"),destination=Path.Combine(scratch,"Native PDF destination");Directory.CreateDirectory(destination);
        string input=Path.Combine(scratch,"native-source.txt");File.WriteAllText(input,"Native non-PDF drop fixture");
        string category=cabinet?"cabinets":"documents";
        previewMode=true;timer.Stop();library=new Library(root);var record=library.Add(new Record{Title="Native text",Category=category},input);
        var selected=new List<Record>{record};
        foreach(string extension in new[]{".pdf",".zip"})
        {
            string path=Path.Combine(scratch,"native-source"+extension);File.WriteAllText(path,"Native mixed attachment "+extension);
            selected.Add(library.Add(new Record{Title="Native "+extension,Category=category},path));
        }
        if(large)
        {
            string big=Path.Combine(scratch,"large-copy.bin");var buffer=new byte[1024*1024];new Random(7).NextBytes(buffer);
            using(var output=new FileStream(big,FileMode.CreateNew,FileAccess.Write,FileShare.None))for(int i=0;i<128;i++)output.Write(buffer);
            selected.Add(library.Add(new Record{Title="Native large binary",Category=category},big));
        }
        map=FolderMap.Load(root);mapHash=JsonIO.Hash(FolderMap.FilePath(root));BuildTree();tabs.SelectedIndex=cabinet?2:0;RunSearch();foreach(var item in selected)checks.Add(Key(item));
        check(Category==category&&rows.Any(item=>item.Id==record.Id),"Native drag exercises the active "+category+" list");
        ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;MinimumSize=new(500,400);Bounds=new(20,20,800,600);TopMost=true;Show();Application.DoEvents();timer.Stop();
        Point originalPointer=Cursor.Position;
        using var copyStarted=new ManualResetEventSlim();using var copyFinished=new ManualResetEventSlim();long copyMilliseconds=0;int pointerJumps=0,movementsWhileCopying=0;
        using var ready=new ManualResetEventSlim();Form? target=null;Point targetPoint=default;int drops=0;bool accepts=true;
        var targetThread=new Thread(()=>
        {
            using var form=new Form{Text="Tracker isolated native drop target",StartPosition=FormStartPosition.Manual,Bounds=new(850,60,380,350),AllowDrop=true,ShowInTaskbar=false,TopMost=true};target=form;
            form.DragEnter+=(_,e)=>{trace.Enqueue("Target DragEnter");e.Effect=Volatile.Read(ref accepts)&&e.Data?.GetDataPresent(DataFormats.FileDrop)==true?DragDropEffects.Copy:DragDropEffects.None;};
            form.DragOver+=(_,e)=>e.Effect=Volatile.Read(ref accepts)?DragDropEffects.Copy:DragDropEffects.None;
            form.DragLeave+=(_,_)=>trace.Enqueue("Target DragLeave");
            form.DragDrop+=(_,e)=>
            {
                trace.Enqueue("Target Drop");var watch=Stopwatch.StartNew();
                foreach(string path in (string[])e.Data!.GetData(DataFormats.FileDrop)!)
                {
                    string output=Path.Combine(destination,Path.GetFileName(path));
                    if(!large){File.Copy(path,output,true);continue;}
                    using var inputStream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
                    using var outputStream=new FileStream(output,FileMode.Create,FileAccess.Write,FileShare.Read);
                    var block=new byte[256*1024];int length;
                    while((length=inputStream.Read(block))>0){outputStream.Write(block,0,length);if(inputStream.Length>1024*1024){copyStarted.Set();Thread.Sleep(10);}}
                }
                Interlocked.Exchange(ref copyMilliseconds,watch.ElapsedMilliseconds);Interlocked.Increment(ref drops);e.Effect=DragDropEffects.Copy;copyFinished.Set();
            };
            form.Shown+=(_,_)=>{targetPoint=form.PointToScreen(new(160,160));ready.Set();};Application.Run(form);
        });targetThread.SetApartmentState(ApartmentState.STA);targetThread.Start();
        try
        {
            check(ready.Wait(5000),"Isolated native drop target starts on its own Windows UI thread");
            Activate();Application.DoEvents();
            int row=rows.FindIndex(item=>item.Id==record.Id);var cell=grid.GetCellDisplayRectangle(grid.Columns["Title"]!.Index,row,false);Point start=grid.PointToScreen(new(cell.Left+35,cell.Top+cell.Height/2));
            grid.MouseDown+=(_,e)=>trace.Enqueue($"Mouse down {e.Location}");grid.MouseMove+=(_,e)=>{if(e.Button!=MouseButtons.None)trace.Enqueue($"Mouse move {e.Location}");};
            grid.QueryContinueDrag+=(_,e)=>trace.Enqueue($"Source query keys={e.KeyState} action={e.Action}");
            var header=grid.GetCellDisplayRectangle(0,-1,false);Point headerPoint=grid.PointToScreen(new(header.Left+header.Width/2,header.Top+header.Height/2));bool exerciseHeader=true;
            int Gesture(Point end,bool yes,bool expectPrompt=true)
            {
            trace.Clear();int prompts=0,driverFinished=0;Point? clicked=null;Point? movedDuringCopy=null;bool headerThisTime=exerciseHeader;exerciseHeader=false;
            var driver=Task.Run(()=>
            {
                if(headerThisTime)
                {
                    Thread.Sleep(250);NativePdfTestInput.SetCursorPos(headerPoint.X,headerPoint.Y);NativePdfTestInput.mouse_event(2,0,0,0,0);Thread.Sleep(80);NativePdfTestInput.mouse_event(4,0,0,0,0);Thread.Sleep(150);
                    grid.Invoke(new Action(()=>check(checks.Count==0,"Actual mouse click on the header clears every current result in "+Category)));
                    Thread.Sleep(SystemInformation.DoubleClickTime+100);NativePdfTestInput.mouse_event(2,0,0,0,0);Thread.Sleep(80);NativePdfTestInput.mouse_event(4,0,0,0,0);Thread.Sleep(150);
                    grid.Invoke(new Action(()=>check(checks.Count==selected.Count,"Second actual header click checks every current result before dragging in "+Category)));
                }
                Thread.Sleep(400);NativePdfTestInput.SetCursorPos(start.X,start.Y);NativePdfTestInput.mouse_event(2,0,0,0,0);Thread.Sleep(150);
                for(int step=1;step<=15;step++){NativePdfTestInput.SetCursorPos(start.X+(end.X-start.X)*step/15,start.Y+(end.Y-start.Y)*step/15);Thread.Sleep(40);}
                Thread.Sleep(300);NativePdfTestInput.mouse_event(4,0,0,0,0);
                var clock=Stopwatch.StartNew();
                while(clock.ElapsedMilliseconds<(expectPrompt?6000:1000))
                {
                    nint button=0;NativePdfTestInput.EnumWindows((window,_)=>
                    {
                        NativePdfTestInput.GetWindowThreadProcessId(window,out uint process);if(process!=Environment.ProcessId)return true;
                        var name=new System.Text.StringBuilder(64);NativePdfTestInput.GetClassName(window,name,64);if(name.ToString()!="#32770")return true;
                        button=NativePdfTestInput.GetDlgItem(window,yes?6:7);return button==0;
                    },0);
                    if(button!=0&&NativePdfTestInput.GetWindowRect(button,out var rect))
                    {
                        Interlocked.Increment(ref prompts);clicked=new((rect.Left+rect.Right)/2,(rect.Top+rect.Bottom)/2);NativePdfTestInput.SetCursorPos(clicked.Value.X,clicked.Value.Y);Thread.Sleep(120);NativePdfTestInput.mouse_event(2,0,0,0,0);Thread.Sleep(80);NativePdfTestInput.mouse_event(4,0,0,0,0);break;
                    }
                    Thread.Sleep(30);
                }
                if(large&&yes&&clicked.HasValue)
                {
                    if(!copyStarted.Wait(5000))throw new TimeoutException("Large file transfer did not start");
                    for(int i=0;i<12;i++)
                    {
                        if(!copyFinished.IsSet)Interlocked.Increment(ref movementsWhileCopying);
                        var point=new Point(450+i*5,650+i%3);NativePdfTestInput.SetCursorPos(point.X,point.Y);Thread.Sleep(70);
                        if(Cursor.Position!=point)Interlocked.Increment(ref pointerJumps);
                    }
                    movedDuringCopy=new Point(520,650);NativePdfTestInput.SetCursorPos(520,650);
                    var monitor=Stopwatch.StartNew();long finishedAt=-1;
                    while(monitor.ElapsedMilliseconds<10000)
                    {
                        if(Cursor.Position!=movedDuringCopy.Value)Interlocked.Increment(ref pointerJumps);
                        if(copyFinished.IsSet&&finishedAt<0)finishedAt=monitor.ElapsedMilliseconds;
                        if(finishedAt>=0&&monitor.ElapsedMilliseconds-finishedAt>900)break;
                        Thread.Sleep(15);
                    }
                }
                Thread.Sleep(500);Volatile.Write(ref driverFinished,1);
            });
            var timeout=Stopwatch.StartNew();while(Volatile.Read(ref driverFinished)==0&&timeout.ElapsedMilliseconds<12000){Application.DoEvents();Thread.Sleep(10);}
            driver.GetAwaiter().GetResult();Application.DoEvents();
            check(!outgoingPdfDrag&&pdfDragSession==null&&interactionDepth==0,"Native drag returns control to Tracker without leaving a stuck drag session");
            if(clicked is Point position)check(Cursor.Position==(movedDuringCopy??position),yes?"Native drop preserves the current mouse position without any cursor warp":"No leaves the pointer at the actual No-click position");
            return prompts;
            }
            string output=Path.Combine(destination,Path.GetFileName(record.AttachmentPath));
            check(Gesture(targetPoint,true)==1,"Real release over a Copy target shows one native prompt, answered with an actual Yes click");
            check(drops==1&&selected.All(item=>File.Exists(Path.Combine(destination,Path.GetFileName(item.AttachmentPath)))&&JsonIO.Hash(Path.Combine(destination,Path.GetFileName(item.AttachmentPath)))==JsonIO.Hash(item.AttachmentPath)),"Dragging a non-PDF row creates byte-identical copies of every checked attachment after Yes; trace: "+string.Join(" | ",trace));
            if(large)
            {
                check(Interlocked.Read(ref copyMilliseconds)>=3000,"128 MiB attachment copy stays active long enough to exercise mouse movement");
                check(pointerJumps==0&&movementsWhileCopying>=6&&Cursor.Position==new Point(520,650),$"Mouse moved during the active copy ({movementsWhileCopying}/12 samples; {Interlocked.Read(ref copyMilliseconds)} ms transfer) with no snap during or after completion");
                check(selected.All(item=>File.Exists(item.AttachmentPath)&&File.Exists(item.MetadataPath)),"Long copy preserves every original attachment and metadata file");
                return;
            }
            check(Gesture(targetPoint,false)==1&&drops==1,"Actual No click cancels the drop without another target copy");
            validatePdfDropFiles=(records,cancellation)=>{Thread.Sleep(400);return PdfCopyBatch.Prepare(records,cancellation);};
            check(Gesture(targetPoint,true)==1&&drops==2,"Slow availability checks use a separate dialog thread and still complete the real drop");
            validatePdfDropFiles=(records,cancellation)=>PdfCopyBatch.Prepare(records,cancellation);
            Volatile.Write(ref accepts,false);check(Gesture(targetPoint,true,false)==0&&drops==2,"Release over a rejecting target asks no confirmation and performs no copy");
            check(selected.All(item=>File.Exists(item.AttachmentPath)&&File.Exists(item.MetadataPath)),"Native outgoing copies retain every original attachment and Tracker JSON");
            if(explorer)
            {
                string folder=Path.Combine(scratch,"Explorer native drop destination");Directory.CreateDirectory(folder);
                Process.Start(new ProcessStartInfo("explorer.exe","/n,\""+folder+"\""){UseShellExecute=true});
                dynamic shell=Activator.CreateInstance(Type.GetTypeFromProgID("Shell.Application")!)!;nint window=0;
                var clock=Stopwatch.StartNew();
                while(window==0&&clock.ElapsedMilliseconds<10000)
                {
                    foreach(dynamic candidate in shell.Windows())try{if(string.Equals((string)candidate.Document.Folder.Self.Path,folder,StringComparison.OrdinalIgnoreCase))window=(nint)(long)candidate.HWND;}catch{}
                    Application.DoEvents();Thread.Sleep(100);
                }
                check(window!=0,"Explorer opens only the disposable destination folder");
                try
                {
                    NativePdfTestInput.SetWindowPos(window,-1,850,60,600,500,0x0040);Application.DoEvents();
                    Point explorerPoint=new(1250,320);string copy=Path.Combine(folder,Path.GetFileName(record.AttachmentPath));
                    check(Gesture(explorerPoint,false)==1&&!File.Exists(copy),"Explorer drop followed by No leaves the destination empty");
                    check(Gesture(explorerPoint,true)==1,"Explorer drop shows release-time confirmation and accepts Yes");
                    clock.Restart();while(!File.Exists(copy)&&clock.ElapsedMilliseconds<10000){Application.DoEvents();Thread.Sleep(50);}
                    check(selected.All(item=>File.Exists(Path.Combine(folder,Path.GetFileName(item.AttachmentPath)))&&JsonIO.Hash(Path.Combine(folder,Path.GetFileName(item.AttachmentPath)))==JsonIO.Hash(item.AttachmentPath)),"Real Explorer copies the mixed TXT, PDF and ZIP attachments after Yes");
                    check(Directory.GetFiles(folder).Length==selected.Count&&selected.All(item=>File.Exists(item.AttachmentPath)&&File.Exists(item.MetadataPath)),"Explorer receives only selected attachments and leaves all library originals intact");
                }
                finally{NativePdfTestInput.PostMessage(window,0x0010,0,0);Marshal.FinalReleaseComObject(shell);}
            }

        }
        finally
        {
            NativePdfTestInput.mouse_event(4,0,0,0,0);Cursor.Position=originalPointer;
            if(target!=null&&!target.IsDisposed)target.BeginInvoke(new Action(target.Close));targetThread.Join(3000);mapDirty=false;Hide();
        }
    }
}
