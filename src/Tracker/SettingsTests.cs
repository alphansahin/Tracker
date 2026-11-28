namespace Tracker;

internal static class SettingsTests
{
    static IEnumerable<Control> All(Control control)=>control.Controls.Cast<Control>().SelectMany(child=>new[]{child}.Concat(All(child)));
    internal static void Run(string scratch,string report,Action<bool,string> check)
    {
        string app=Path.Combine(scratch,"Settings portable app");Directory.CreateDirectory(app);
        check(LibraryLocation.UserName(app)==Environment.UserName&&!File.Exists(LibraryLocation.SettingsPath(app)),"Default user name comes from Windows without writing settings or using the About credit");
        string root=LibraryLocation.CreateNew(app,"library");
        JsonIO.Write(LibraryLocation.SettingsPath(app),new{Library="library",CustomPreference="Keep me"});LibraryLocation.SaveUserName(app," Test\r\nWriter ");
        check(LibraryLocation.UserName(app)=="Test Writer"&&LibraryLocation.Find(app)==root&&File.ReadAllText(LibraryLocation.SettingsPath(app)).Contains("Keep me"),"Saving a custom name normalizes whitespace and preserves the library pointer and other preferences");
        LibraryLocation.Remember(app,root);check(LibraryLocation.UserName(app)=="Test Writer","Switching/remembering libraries retains the configured user name");
        check(MainForm.NewPersonalDraft("documents",true,null,null,"Test Writer").Author=="Test Writer"&&MainForm.NewPersonalDraft("chronicles",true,null,null,"Test Writer").Author=="Test Writer","New notes and chronicles use the configured user name");
        foreach(string category in new[]{"documents","cabinets"})
            check(new ImportDraft(Path.Combine(scratch,"paper.pdf"),category).Value.Author==""&&MainForm.NewPersonalDraft(category,false,null,null,"Test Writer").Author=="","External "+category+" start with an empty Author for single, bulk and drop drafts");
        check(MainForm.NewPersonalDraft("documents",false,"recording.wav","Recording","Test Writer").Author=="Test Writer","New recordings use the personal default user name");
        var map=new FolderMap{Roots=[new FolderNode{Title="Projects",Expanded=true,Keywords=["radio"],Children=[new FolderNode{Title="Child",Keywords=["MIMO"]}]}]};JsonIO.Write(FolderMap.FilePath(root),map);
        var before=Directory.GetFiles(root,"*",SearchOption.AllDirectories).ToDictionary(path=>path,JsonIO.Hash);
        string health=LibraryDiagnostics.Describe(root);check(health.Contains("Valid Tracker library")&&health.Contains("2 folders")&&health.Contains("2 keyword entries")&&health.Contains("2 levels"),"Library settings report validated tree JSON, folder/keyword counts and tree depth");
        var entries=SettingsDialog.Locations(app,root).ToArray();var tree=entries.Single(entry=>entry.Name=="Active Folders tree JSON");
        var jsonFiles=entries.Where(entry=>entry.IsFile).Select(entry=>Path.GetFileName(entry.Path)).ToHashSet(StringComparer.OrdinalIgnoreCase);
        check(new[]{"tracker-settings.json","active-folders.tracker-map.json","tracker-view.json",ImportLocations.Filename}.All(jsonFiles.Contains),"Settings catalogs every fixed application/library JSON file, without obsolete conversion markers");
        check(entries.Count(entry=>entry.Name is "Deletion recovery JSON" or "Temporary deletion JSON")==2&&!entries.Any(entry=>entry.Name.Contains("migration",StringComparison.OrdinalIgnoreCase)||entry.Name=="Legacy cleanup JSON"),"Settings lists current recovery journals and omits obsolete conversion/cleanup entries");
        var locate=SettingsDialog.LocateCommand(tree);check(locate.FileName=="explorer.exe"&&locate.ArgumentList.Contains(tree.Path)&&tree.Purpose.Contains("KeywordsExpanded"),"Locate selects the exact tree JSON in Explorer and describes its structure");
        var missing=entries.Single(entry=>entry.Name=="Import settings JSON");var missingLocate=SettingsDialog.LocateCommand(missing);
        check(missingLocate.FileName==root&&!File.Exists(missing.Path),"Locating a not-yet-created JSON opens its containing folder without creating it");
        using(var settings=new SettingsDialog(app,root))
        {
            settings.ShowInTaskbar=false;settings.StartPosition=FormStartPosition.Manual;settings.Location=new(-20000,-20000);settings.Show();Application.DoEvents();
            var tabs=All(settings).OfType<TabControl>().Single();check(tabs.TabPages.Cast<TabPage>().Select(page=>page.Text).SequenceEqual(new[]{"General","Library","Files and folders","About"}),"Settings provides General, Library, Files and folders, and About tabs");
            var footer=settings.Controls.Find("SettingsActions",false).Single();check(footer.Bottom<=settings.ClientSize.Height&&tabs.Bottom<=footer.Top&&footer.Height>=40,"Settings Save/Cancel actions remain visible below every tab");
            tabs.SelectedIndex=2;Application.DoEvents();var locations=All(settings).OfType<ListView>().Single(view=>view.Name=="LocationList");
            check(locations.Items.Count==entries.Length&&locations.View==View.Details&&locations.Height>180,"Files and folders uses a compact one-row-per-location list with every catalog entry retained");
            locations.SelectedItems.Clear();locations.Items[Array.FindIndex(entries,entry=>entry.Name==tree.Name)].Selected=true;Application.DoEvents();
            check(All(settings).OfType<TextBox>().Single(box=>box.Name=="LocationPath").Text==tree.Path&&All(settings).OfType<TextBox>().Single(box=>box.Name=="LocationPurpose").Text==tree.Purpose,"Selecting a compact location shows its complete copyable path and purpose below the list");
            check(All(settings).OfType<PictureBox>().Single().Image is {Width:>64,Height:>64}&&SettingsDialog.Credits.Contains("Alphan Sahin")&&SettingsDialog.Credits.Contains("OpenAI Codex")&&BuildInfo.CompiledText.StartsWith("Compiled:"),"About embeds the approved Tracker icon, credits and automatically generated compilation date");
            foreach(int page in new[]{0,1,2,3}){tabs.SelectedIndex=page;Application.DoEvents();using var bitmap=new Bitmap(settings.Width,settings.Height);settings.DrawToBitmap(bitmap,new Rectangle(0,0,settings.Width,settings.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"settings-"+page+"-preview.png"));}
            var hashBox=All(settings).OfType<TextBox>().Single(box=>box.Name=="ExecutableHash");var hashWait=System.Diagnostics.Stopwatch.StartNew();while(!hashBox.Text.Contains(BuildInfo.ExecutableHash)&&hashWait.ElapsedMilliseconds<5000){Application.DoEvents();Thread.Sleep(5);}
            check(BuildInfo.ExecutableHash.Length==64&&BuildInfo.ExecutableHash.All(Uri.IsHexDigit)&&hashBox.ReadOnly&&hashBox.Text.Contains(BuildInfo.ExecutableHash),"About shows a complete copyable SHA-256 hash of the running build without blocking the interface");
            var integrityStatus=All(settings).OfType<Label>().Single(label=>label.Name=="IntegrityStatus");var integrityWait=System.Diagnostics.Stopwatch.StartNew();while(integrityStatus.Text.StartsWith("Checking")&&integrityWait.ElapsedMilliseconds<10000){Application.DoEvents();Thread.Sleep(5);}
            var integrity=BuildIntegrity.Inspect(BuildInfo.ExecutablePath);
            check(All(settings).OfType<TextBox>().Single(box=>box.Name=="ExpectedIntegrityHash").Text==integrity.Expected&&All(settings).OfType<TextBox>().Single(box=>box.Name=="CurrentIntegrityHash").Text==integrity.Current&&integrityStatus.Text==integrity.Status,"About shows the embedded expected hash, freshly calculated current hash, and integrity result");
            if(Path.GetExtension(BuildInfo.ExecutablePath).Equals(".exe",StringComparison.OrdinalIgnoreCase))check(integrity.HasReference&&integrity.Matches,"The published executable starts successfully and matches its automatically stamped build reference");
            check(!All(settings).OfType<Button>().Any(button=>button.AccessibleName is "Verify hash" or "Recheck integrity"),"About checks integrity automatically without manual verify or recheck buttons");
            tabs.SelectedIndex=0;integrityStatus.Text="Not checked";tabs.SelectedIndex=3;integrityWait.Restart();while(integrityStatus.Text.StartsWith("Checking")&&integrityWait.ElapsedMilliseconds<10000){Application.DoEvents();Thread.Sleep(5);}
            check(integrityStatus.Text==integrity.Status,"Returning to About automatically reruns the current integrity check");
            using(var bitmap=new Bitmap(settings.Width,settings.Height)){settings.DrawToBitmap(bitmap,new Rectangle(0,0,settings.Width,settings.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"settings-3-preview.png"));}
            settings.Size=new(620,440);Application.DoEvents();check(footer.Bottom<=settings.ClientSize.Height&&tabs.Bottom<=footer.Top,"Settings actions remain accessible at the minimum window size");
            settings.DefaultUserName="Unsaved draft";settings.DialogResult=DialogResult.Cancel;settings.Close();
        }
        check(LibraryLocation.UserName(app)=="Test Writer"&&before.All(file=>File.Exists(file.Key)&&JsonIO.Hash(file.Key)==file.Value),"Browsing/canceling Settings and validating the tree leave library files and saved preferences unchanged");
        using(var settings=new SettingsDialog(app,root)){settings.DefaultUserName="New Writer";check(settings.Save()&&LibraryLocation.UserName(app)=="New Writer","Settings Save persists the personal default for the next opening");}
        string mapPath=FolderMap.FilePath(root);File.WriteAllText(mapPath,"{broken");string hash=JsonIO.Hash(mapPath);check(LibraryDiagnostics.Describe(root).Contains("Tree map needs attention")&&JsonIO.Hash(mapPath)==hash,"Malformed tree JSON is reported without rewriting or repairing library files");
        string empty=Path.Combine(scratch,"Not a library");Directory.CreateDirectory(empty);check(LibraryDiagnostics.Describe(empty).StartsWith("Not a recognized")&&!Directory.EnumerateFileSystemEntries(empty).Any(),"Library validation rejects an empty folder without initializing a library");
    }
}
