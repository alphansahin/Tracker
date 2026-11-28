using System.Diagnostics;

namespace Tracker;

internal static class SourceBrowserTests
{
    static void Wait(Task task){var watch=Stopwatch.StartNew();while(!task.IsCompleted&&watch.ElapsedMilliseconds<15000){Application.DoEvents();Thread.Sleep(5);}if(!task.IsCompleted)throw new TimeoutException("Source browser timed out.");task.GetAwaiter().GetResult();Application.DoEvents();}
    public static void Run(string scratch,Action<bool,string> check)
    {
        string folder=Path.Combine(scratch,"Source ordering");Directory.CreateDirectory(folder);
        string old=Path.Combine(folder,"old paper.pdf"),recent=Path.Combine(folder,"new paper.pdf"),text=Path.Combine(folder,"readme.txt");
        File.WriteAllText(old,"small");File.WriteAllText(recent,new string('x',200));File.WriteAllText(text,"ok");
        File.SetLastWriteTimeUtc(old,new DateTime(2020,1,1,0,0,0,DateTimeKind.Utc));File.SetLastWriteTimeUtc(recent,new DateTime(2025,1,1,0,0,0,DateTimeKind.Utc));File.SetLastWriteTimeUtc(text,new DateTime(2022,1,1,0,0,0,DateTimeKind.Utc));
        File.SetCreationTimeUtc(old,new DateTime(2021,1,1,0,0,0,DateTimeKind.Utc));File.SetCreationTimeUtc(recent,new DateTime(2023,1,1,0,0,0,DateTimeKind.Utc));File.SetCreationTimeUtc(text,new DateTime(2024,1,1,0,0,0,DateTimeKind.Utc));
        var opened=new List<ProcessStartInfo>();
        using(var host=new Form{Width=850,Height=650,ShowInTaskbar=false,StartPosition=FormStartPosition.Manual,Location=new(-20000,-20000)})
        using(var browser=new FolderFileBrowser(false,opened.Add))
        {
            host.Controls.Add(browser);host.Show();browser.Navigate(folder);Wait(browser.NavigationTask);
            check(browser.DisplayedFiles.Select(Path.GetFileName).SequenceEqual(["new paper.pdf","old paper.pdf","readme.txt"]),"Source files default to name ordering");
            browser.SetOrdering("Date modified",true);check(browser.DisplayedFiles[0]==recent&&browser.DisplayedFiles[^1]==old,"Source files order by newest modification date");
            browser.SetOrdering("Date created",false);check(browser.DisplayedFiles[0]==old&&browser.DisplayedFiles[^1]==text,"Source files order by creation date");
            browser.SetOrdering("Size",true);check(browser.DisplayedFiles[0]==recent&&browser.DisplayedFiles[^1]==text,"Source file sizes sort numerically");
            browser.SetOrdering("File type",false);check(browser.DisplayedFiles[^1]==text,"Source files order by file extension");
            browser.SelectFile(old);Application.DoEvents();browser.ClickOrderingColumn("Date modified");check(browser.DisplayedFiles[0]==recent&&browser.SelectedSourceFile==old,"Column-header ordering keeps the selected source file");
            browser.ClickOrderingColumn("Date modified");check(browser.DisplayedFiles[0]==old,"Repeated column-header clicks reverse the ordering");
            browser.DoubleClickSelectedFile();check(opened.Count==1&&opened[0].FileName==old&&opened[0].UseShellExecute&&opened[0].Verb=="open","Double-click opens the selected source file using its default application without shell-string quoting");
            browser.ActivateSelectedFile();check(opened.Count==2&&opened[1].FileName==old,"Source item activation supports keyboard opening too");
            File.Delete(old);browser.ActivateSelectedFile();check(opened.Count==2&&browser.BrowserStatus.StartsWith("Cannot open file"),"Missing source files show an explanation instead of throwing or launching an application");host.Hide();
        }
        File.WriteAllText(old,"small");var queued=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using(var host=new Form{Width=850,Height=650,ShowInTaskbar=false,StartPosition=FormStartPosition.Manual,Location=new(-20000,-20000)})
        using(var browser=new FolderFileBrowser(true,opened.Add))
        {
            browser.IsChecked=queued.Contains;browser.FileChecked+=(file,value)=>{if(value)queued.Add(file);else queued.Remove(file);};browser.FileStatus=file=>file==old?"Not added":"Added";
            host.Controls.Add(browser);host.Show();browser.Navigate(folder);Wait(browser.NavigationTask);browser.SetAllChecked(true);browser.SelectFile(old);Application.DoEvents();
            int count=opened.Count;browser.DoubleClickSelectedFile();check(opened.Count==count+1&&queued.Count==2&&browser.SelectedSourceFile==old,"Native filename double-click opens a bulk source without toggling its checkbox or losing the selection");
            browser.SetOrdering("Status",false);browser.UpdateStatuses();check(browser.DisplayedFiles[0]==recent&&queued.Count==2&&browser.SelectedSourceFile==old,"Bulk status ordering preserves checks and selected metadata context");host.Hide();
        }
        check(TrashHelp.Explanation.Contains("attachments stay")&&TrashHelp.Explanation.Contains("Permanently deleted"),"Trash hover explains retained attachments, restoration and permanent-deletion limits");
    }
}
