using System.Diagnostics;
using System.Reflection;
using System.Text.RegularExpressions;

namespace Tracker;

internal static class VersionTests
{
    static IEnumerable<Control> All(Control parent)=>parent.Controls.Cast<Control>().SelectMany(child=>new[]{child}.Concat(All(child)));
    internal static void Run(string scratch,string report,Action<bool,string> check)
    {
        string version=BuildInfo.ProductVersion;
        check(Regex.IsMatch(version,@"^3\.\d+\.\d+$"),"Application exposes a complete numeric v3.x.x version");
        var assembly=typeof(BuildInfo).Assembly;
        check(assembly.GetName().Version?.ToString()==version+".0","Assembly version matches the semantic application version");
        check(assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion==version,"Informational version is the same clean semantic version without an unrelated suffix");
        var file=FileVersionInfo.GetVersionInfo(BuildInfo.ExecutablePath);
        check(file.FileVersion==version+".0"&&file.ProductVersion==version,"Windows executable properties match the application version");
        check(file.ProductName==BuildInfo.DisplayName&&BuildInfo.DisplayName=="Tracker v"+version,"Windows product name and UI heading share a versioned display name");
        using(var main=new MainForm(null))check(main.Text==BuildInfo.DisplayName,"Main-window title displays the current v3.x.x version without opening a library");
        string app=Path.Combine(scratch,"Version UI settings");Directory.CreateDirectory(app);
        using var settings=new SettingsDialog(app,null);
        settings.ShowInTaskbar=false;settings.StartPosition=FormStartPosition.Manual;settings.Location=new(-20000,-20000);settings.Show();Application.DoEvents();
        var tabs=All(settings).OfType<TabControl>().Single();tabs.SelectedIndex=3;
        var clock=Stopwatch.StartNew();
        while(clock.ElapsedMilliseconds<5000&&!All(settings).OfType<Label>().Any(label=>label.Text.StartsWith("Match —"))){Application.DoEvents();Thread.Sleep(10);}
        check(All(settings).Single(control=>control.Name=="ProductVersion").Text==BuildInfo.DisplayName,"Settings About displays the complete current version rather than only Tracker V3");
        var integrity=BuildIntegrity.Inspect(BuildInfo.ExecutablePath);check(integrity.HasReference&&integrity.Matches,"Versioned portable executable retains a valid stamped integrity reference");
        using(var bitmap=new Bitmap(settings.Width,settings.Height))
        {
            settings.DrawToBitmap(bitmap,new Rectangle(0,0,settings.Width,settings.Height));
            bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"version-about.png"));
        }
        settings.Hide();
    }
}
