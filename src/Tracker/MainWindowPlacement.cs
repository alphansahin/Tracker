using System.Text.Json;

namespace Tracker;

internal sealed record MainWindowPlacement(int Left,int Top,int Width,int Height,bool Maximized=false)
{
    internal static Rectangle Fit(Rectangle saved,IReadOnlyList<Rectangle> areas,Size minimum)
    {
        if(areas.Count==0)throw new ArgumentException("A display working area is required.");
        bool valid=saved.Width>0&&saved.Height>0&&saved.Width<=100000&&saved.Height<=100000&&Math.Abs((long)saved.X)<=1000000&&Math.Abs((long)saved.Y)<=1000000;
        var target=areas[0];long best=0;
        if(valid)foreach(var area in areas){var overlap=Rectangle.Intersect(saved,area);long amount=(long)Math.Max(0,overlap.Width)*Math.Max(0,overlap.Height);if(amount>best){best=amount;target=area;}}
        if(!valid||best==0)saved=new(target.X+(target.Width-Math.Min(1440,target.Width))/2,target.Y+(target.Height-Math.Min(900,target.Height))/2,Math.Min(1440,target.Width),Math.Min(900,target.Height));
        int width=Math.Clamp(saved.Width,Math.Min(minimum.Width,target.Width),target.Width),height=Math.Clamp(saved.Height,Math.Min(minimum.Height,target.Height),target.Height);
        return new(Math.Clamp(saved.X,target.Left,target.Right-width),Math.Clamp(saved.Y,target.Top,target.Bottom-height),width,height);
    }
    internal static MainWindowPlacement? Read(string applicationFolder)
    {
        try
        {
            using var doc=JsonDocument.Parse(File.ReadAllText(LibraryLocation.SettingsPath(applicationFolder)));
            return doc.RootElement.TryGetProperty("MainWindow",out var value)?value.Deserialize<MainWindowPlacement>(JsonIO.Options):null;
        }
        catch(Exception ex)when(ex is IOException or UnauthorizedAccessException or JsonException or InvalidDataException or InvalidOperationException){return null;}
    }
    internal static void Restore(Form form,string applicationFolder)
    {
        var primary=Screen.PrimaryScreen??Screen.AllScreens[0];var areas=new[]{primary.WorkingArea}.Concat(Screen.AllScreens.Where(screen=>screen.DeviceName!=primary.DeviceName).Select(screen=>screen.WorkingArea)).ToArray();
        var saved=Read(applicationFolder)??new MainWindowPlacement(primary.WorkingArea.X+(primary.WorkingArea.Width-Math.Min(1440,primary.WorkingArea.Width))/2,primary.WorkingArea.Y+(primary.WorkingArea.Height-Math.Min(900,primary.WorkingArea.Height))/2,Math.Min(1440,primary.WorkingArea.Width),Math.Min(900,primary.WorkingArea.Height));
        var bounds=Fit(new(saved.Left,saved.Top,saved.Width,saved.Height),areas,form.MinimumSize);
        var area=areas.First(rect=>rect.Contains(bounds));form.MinimumSize=new(Math.Min(form.MinimumSize.Width,area.Width),Math.Min(form.MinimumSize.Height,area.Height));
        form.StartPosition=FormStartPosition.Manual;form.Bounds=bounds;if(saved.Maximized)form.WindowState=FormWindowState.Maximized;
    }
    internal static void Save(Form form,string applicationFolder,bool? maximized=null)
    {
        var bounds=form.WindowState==FormWindowState.Normal?form.Bounds:form.RestoreBounds;if(bounds.Width<=0||bounds.Height<=0)return;
        var placement=new MainWindowPlacement(bounds.Left,bounds.Top,bounds.Width,bounds.Height,maximized??form.WindowState==FormWindowState.Maximized);
        if(placement==Read(applicationFolder))return;
        var path=LibraryLocation.SettingsPath(applicationFolder);
        var settings=File.Exists(path)?JsonIO.Read<System.Text.Json.Nodes.JsonObject>(path):new System.Text.Json.Nodes.JsonObject();
        settings["MainWindow"]=JsonSerializer.SerializeToNode(placement,JsonIO.Options);JsonIO.Write(path,settings);
    }
}
