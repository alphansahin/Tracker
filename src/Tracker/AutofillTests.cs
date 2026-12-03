using System.Diagnostics;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Fonts.Standard14Fonts;
using UglyToad.PdfPig.Writer;

namespace Tracker;

internal static class AutofillTests
{
    [System.Runtime.InteropServices.DllImport("user32.dll",EntryPoint="SendMessageW")]
    static extern nint SendCharacter(nint handle,uint message,nint character,nint parameter);
    public static void Run(string scratch,string samples,string report,Action<bool,string> check)
    {
        string fixture=Path.Combine(scratch,"autofill.pdf"),fallback=Path.Combine(scratch,"fallback.pdf"),blank=Path.Combine(scratch,"scan.pdf");
        void Pdf(string path,bool metadata,bool text,int pages=6)
        {
            using var builder=new PdfDocumentBuilder();
            if(metadata){builder.DocumentInformation.Title="Reliable embedded title";builder.DocumentInformation.Author="Jane Researcher";}
            var font=builder.AddStandard14Font(Standard14Font.Helvetica);var page=builder.AddPage(600,800);
            if(text)
            {
                page.AddText("Neural Radio Communications",20,new PdfPoint(50,730),font);
                page.AddText("Jane Researcher and John Scientist",12,new PdfPoint(50,695),font);
                page.AddText("IEEE Journal of Test Networks 2025",10,new PdfPoint(50,670),font);
                page.AddText("Abstract - First page searchable keywords",10,new PdfPoint(50,620),font);
            }
            for(int number=2;number<=pages;number++)
            {
                var following=builder.AddPage(600,800);
                if(text)following.AddText($"PAGE {number} SEARCHABLE CONTENT",12,new PdfPoint(50,730),font);
            }
            File.WriteAllBytes(path,builder.Build());
        }
        Pdf(fixture,true,true);Pdf(fallback,false,true);Pdf(blank,false,false);
        string hash=JsonIO.Hash(fixture);var result=DocumentAutofill.Read(fixture);
        check(result.Fields["Title"]=="Reliable embedded title"&&result.Fields["Author"]=="Jane Researcher","PDF autofill uses embedded title and author");
        string extracted=result.Fields["Details / keywords"];
        check(extracted.Contains("searchable keywords")&&Enumerable.Range(2,3).All(n=>extracted.Contains($"PAGE {n} SEARCHABLE CONTENT"))&&!extracted.Contains("PAGE 5"),"PDF details contain pages 1 through 4 and exclude page 5");
        string shortPdf=Path.Combine(scratch,"short.pdf");Pdf(shortPdf,false,true,2);
        var shortResult=DocumentAutofill.Read(shortPdf);check(!shortResult.Fields["Details / keywords"].Contains("PAGE 2 SEARCHABLE CONTENT")&&shortResult.Message.Contains("first 1"),"Two-page PDFs import one page under the page-count-minus-two rule");
        foreach(var (pages,expected) in new[]{(1,1),(3,1),(5,3),(11,9),(12,10),(15,10)})
        {
            string boundary=Path.Combine(scratch,$"autofill-{pages}-pages.pdf");Pdf(boundary,false,true,pages);
            var filled=DocumentAutofill.Read(boundary);string body=filled.Fields["Details / keywords"];
            check(body.Contains("searchable keywords")&&Enumerable.Range(2,expected-1).All(n=>body.Contains($"PAGE {n} SEARCHABLE CONTENT"))&&
                !body.Contains($"PAGE {expected+1} SEARCHABLE CONTENT")&&filled.Message.Contains($"first {expected} "),
                $"PDF autofill reads {expected} initial page(s) from a {pages}-page document");
        }
        string coverPdf=Path.Combine(scratch,"blank-cover.pdf");
        using(var builder=new PdfDocumentBuilder())
        {
            builder.AddPage(600,800);var font=builder.AddStandard14Font(Standard14Font.Helvetica);
            builder.AddPage(600,800).AddText("Text after an image-only cover",12,new PdfPoint(50,730),font);builder.AddPage(600,800);builder.AddPage(600,800);File.WriteAllBytes(coverPdf,builder.Build());
        }
        check(DocumentAutofill.Read(coverPdf).Fields["Details / keywords"].Contains("Text after an image-only cover"),"A blank first page does not prevent text extraction from subsequent pages");
        check(result.Fields["Year"]=="2025"&&result.Fields["Source"]=="IEEE"&&result.Fields.ContainsKey("Venue")&&!result.Fields.ContainsKey("Date")&&!result.Fields.ContainsKey("Score (0–100)"),"PDF autofill suggests publication fields while preserving added date and review score");
        var inferred=DocumentAutofill.Read(fallback);check(inferred.Fields["Title"]=="Neural Radio Communications"&&inferred.Fields["Author"].Contains("Jane Researcher"),"PDF without metadata infers title and author from first-page layout");
        check(DocumentAutofill.Read(blank).Fields.Count==0&&DocumentAutofill.Read(blank).Message.Contains("OCR"),"Image-only or blank first pages explain that selectable text/OCR is needed");
        check(!DocumentAutofill.Supports("a.doc")&&DocumentAutofill.Read(Path.Combine(scratch,"missing.pdf")).Fields.Count==0,"Unsupported and missing attachments have a manual fallback");
        string textFile=Path.Combine(scratch,"notes.txt");File.WriteAllText(textFile,"Text notes for keyword indexing");check(DocumentAutofill.Read(textFile).Fields["Details / keywords"].Contains("Text notes"),"Text attachments can autofill Details / keywords locally");
        string longText=new string('x',80000)+" LongTextAutofillTail";
        foreach(string extension in new[]{"txt","md"})
        {
            string longFile=Path.Combine(scratch,"long-autofill."+extension);File.WriteAllText(longFile,longText);
            check(DocumentAutofill.Read(longFile).Fields["Details / keywords"]==longText,$"{extension.ToUpperInvariant()} autofill preserves text beyond 32,000 characters");
        }
        using(var cancellation=new CancellationTokenSource()){cancellation.Cancel();bool cancelled=false;try{DocumentAutofill.Read(fixture,cancellation.Token);}catch(OperationCanceledException){cancelled=true;}check(cancelled,"Cancelled extraction stops before reading the PDF");}
        foreach(string path in Directory.EnumerateFiles(samples,"*.pdf",SearchOption.AllDirectories))
        {
            string before=JsonIO.Hash(path);var sample=DocumentAutofill.Read(path);
            check(sample.Fields.TryGetValue("Title",out var title)&&title.Contains("Femtocell",StringComparison.OrdinalIgnoreCase)&&sample.Fields["Details / keywords"].Length>500,"Supplied PDF extracts its publication title and first-page text: "+Path.GetFileName(path)+" [title: "+title+"]");
            check(JsonIO.Hash(path)==before,"PDF autofill leaves original sample unchanged: "+Path.GetFileName(path));
        }
        IEnumerable<Control> All(Control root)=>root.Controls.Cast<Control>().SelectMany(c=>new[]{c}.Concat(All(c)));
        void Wait(RecordEditor editor){var watch=Stopwatch.StartNew();while(!editor.AutofillTask.IsCompleted&&watch.ElapsedMilliseconds<20000){Application.DoEvents();Thread.Sleep(10);}editor.AutofillTask.GetAwaiter().GetResult();}
        using(var editor=new RecordEditor(new Record(),true))
        {
            editor.ShowInTaskbar=false;editor.StartPosition=FormStartPosition.Manual;editor.Location=new(-20000,-20000);editor.Show();Application.DoEvents();
            var controls=All(editor).ToList();var browse=controls.OfType<Button>().Single(b=>b.AccessibleName=="Browse…");var create=controls.OfType<Button>().Single(b=>b.AccessibleName=="Create");
            check(editor.SelectedFile==null&&browse.Visible,"New document editor opens without a file and exposes Browse");
            create.PerformClick();check(editor.DialogResult==DialogResult.None,"New document cannot be created without choosing an attachment");
            editor.ExecuteShortcut(Keys.Alt|Keys.F);Wait(editor);check(controls.OfType<CheckBox>().Single().Checked&&create.Enabled,"Autofill can be enabled before browsing without blocking the editor");
            editor.SelectAttachment(fixture);Wait(editor);
            check(controls.OfType<TextBox>().Single(c=>c.Name=="Title").Text=="Reliable embedded title"&&controls.OfType<TextBox>().Single(c=>c.Multiline).Text.Contains("PAGE 4 SEARCHABLE CONTENT"),"Selecting a file inside the editor supplies its title and runs enabled autofill");
            editor.Close();
        }
        using(var note=new RecordEditor(new Record{Title="Note"},true,textOnly:true))
        {
            note.ShowInTaskbar=false;note.StartPosition=FormStartPosition.Manual;note.Location=new(-20000,-20000);note.Show();
            check(!All(note).OfType<Button>().Single(b=>b.AccessibleName=="Browse…").Visible,"Text-only notes keep their existing attachment-free entry workflow");
            check(!All(note).OfType<CheckBox>().Single(c=>c.Name=="Autofill").Visible&&!All(note).OfType<Label>().Any(c=>c.Visible&&c.Text.StartsWith("PDF:")),"New notes hide the file-autofill checkbox and PDF hint");
            All(note).OfType<Button>().Single(b=>b.AccessibleName=="Create").PerformClick();check(note.DialogResult==DialogResult.OK,"Notes can still be created without selecting a file");
        }
        using(var chronicle=new RecordEditor(new Record{Title="Chronicle",Category="chronicles"},true,textOnly:true))
        {
            chronicle.ShowInTaskbar=false;chronicle.StartPosition=FormStartPosition.Manual;chronicle.Location=new(-20000,-20000);chronicle.Show();Application.DoEvents();
            chronicle.ExecuteShortcut(Keys.Alt|Keys.F);
            check(!All(chronicle).OfType<CheckBox>().Single(c=>c.Name=="Autofill").Visible&&!All(chronicle).OfType<CheckBox>().Single(c=>c.Name=="Autofill").Checked&&!All(chronicle).OfType<Label>().Any(c=>c.Visible&&c.Text.StartsWith("PDF:")),"New chronicles hide file autofill and its shortcut cannot enable a hidden control");chronicle.Close();
        }
        using(var cabinet=new RecordEditor(new Record{Category="cabinets"},true))
        {
            cabinet.ShowInTaskbar=false;cabinet.StartPosition=FormStartPosition.Manual;cabinet.Location=new(-20000,-20000);cabinet.Show();Application.DoEvents();
            check(All(cabinet).OfType<CheckBox>().Single(c=>c.Name=="Autofill").Visible,"New cabinets retain file-autofill controls");cabinet.Close();
        }
        using(var editor=new RecordEditor(new Record{Title="Long details"},true,textOnly:true))
        {
            editor.ShowInTaskbar=false;editor.StartPosition=FormStartPosition.Manual;editor.Location=new(-20000,-20000);editor.Show();Application.DoEvents();
            var box=All(editor).OfType<TextBox>().Single(c=>c.Name=="Details / keywords");
            box.Text=longText;box.SelectionStart=box.TextLength;box.SelectionLength=0;
            SendCharacter(box.Handle,0x0102,(nint)'Z',0);
            check(box.Text==longText+"Z","Details accepts native typed input after more than 80,000 characters");
            All(editor).OfType<Button>().Single(b=>b.AccessibleName=="Create").PerformClick();
            check(editor.Value.Details==longText+"Z","Creating a record preserves long Details text");
            string longRoot=LibraryLocation.CreateNew(scratch,"Long Details Library");
            using(var library=new Library(longRoot))
            {
                var saved=library.Add(editor.Value,null,editor.Value.Details);
                check(Library.ReadMetadata(saved.MetadataPath).Records.Single().Details==longText+"Z"&&library.Search("documents","LongTextAutofillTailZ").Single().Id==saved.Id,
                    "JSON storage and indexed search preserve the tail of long Details text");
                using var reopened=new RecordEditor(saved);
                check(All(reopened).OfType<TextBox>().Single(c=>c.Name=="Details / keywords").Text==longText+"Z","Reopening long Details text retains its complete contents");
            }
            editor.Close();
        }
        using(var editor=new RecordEditor(new Record{Title="autofill",Author="default user",Year="2026"},true,fixture))
        {
            editor.ShowInTaskbar=false;editor.StartPosition=FormStartPosition.Manual;editor.Location=new(-20000,-20000);editor.Show();Application.DoEvents();
            var controls=All(editor).ToList();TextBox Field(string name)=>controls.OfType<TextBox>().Single(c=>c.Name==name);
            var toggle=controls.OfType<CheckBox>().Single();check(!toggle.Checked,"Autofill is opt-in when adding a record");
            Field("Title").Text="My manual title";editor.ExecuteShortcut(Keys.Alt|Keys.F);Field("Author").Text="Author edited while reading";Wait(editor);
            check(Field("Title").Text=="My manual title"&&Field("Author").Text=="Author edited while reading"&&Field("Year").Text=="2025"&&Field("Details / keywords").Text.Contains("searchable keywords"),"Async PDF autofill preserves manual edits before and during extraction");
            using(var bitmap=new Bitmap(editor.Width,editor.Height)){editor.DrawToBitmap(bitmap,new Rectangle(0,0,editor.Width,editor.Height));bitmap.Save(Path.Combine(Path.GetDirectoryName(report)!,"autofill-preview.png"));}
            editor.ExecuteShortcut(Keys.Alt|Keys.F);Field("Year").Text="2030";editor.ExecuteShortcut(Keys.Alt|Keys.F);editor.ExecuteShortcut(Keys.Alt|Keys.K);Wait(editor);
            check(!toggle.Checked&&Field("Details / keywords").Text==""&&Field("Year").Text=="2030","Clearing keywords cancels pending autofill without stale results repopulating fields");
            check(controls.OfType<Button>().Single(b=>b.AccessibleName=="Create").Enabled,"Create is re-enabled after autofill cancellation");editor.Close();
        }
        using(var editor=new RecordEditor(new Record{Title="original filename"},true,fixture))
        {
            editor.ShowInTaskbar=false;editor.StartPosition=FormStartPosition.Manual;editor.Location=new(-20000,-20000);editor.Show();editor.ExecuteShortcut(Keys.Alt|Keys.F);Wait(editor);
            editor.SelectAttachment(blank);Wait(editor);var boxes=All(editor).OfType<TextBox>().ToList();
            check(boxes.Single(c=>c.Name=="Title").Text=="scan"&&boxes.Single(c=>c.Name=="Author").Text==""&&boxes.Single(c=>c.Multiline).Text=="","Switching attachments removes prior automatic suggestions when the new PDF has none");
            editor.SelectAttachment(fixture);Task previous=editor.AutofillTask;editor.SelectAttachment(fallback);Wait(editor);
            var watch=Stopwatch.StartNew();while(!previous.IsCompleted&&watch.ElapsedMilliseconds<20000){Application.DoEvents();Thread.Sleep(10);}
            check(editor.SelectedFile==fallback&&boxes.Single(c=>c.Name=="Title").Text=="Neural Radio Communications","Switching files during extraction ignores stale results from the previous attachment");
            var create=All(editor).OfType<Button>().Single(b=>b.AccessibleName=="Create");create.PerformClick();
            check(editor.DialogResult==DialogResult.OK&&editor.Value.Details.Contains("searchable keywords"),"Create saves autofilled details into the record model");
            using var library=new Library(LibraryLocation.CreateNew(scratch,"Autofill Library"));var stored=library.Add(editor.Value,editor.SelectedFile);
            check(library.Search("documents","PAGE 4 SEARCHABLE CONTENT").Single().Id==stored.Id&&File.Exists(stored.AttachmentPath),"Saved PDF fourth-page text is indexed and its attachment is copied into the library");
        }
        using(var existing=new RecordEditor(new Record{Title="Existing title",Details="Existing notes",MetadataPath=Path.Combine(scratch,"record.tracker.json"),Attachment="autofill.pdf"}))
        {
            existing.ShowInTaskbar=false;existing.StartPosition=FormStartPosition.Manual;existing.Location=new(-20000,-20000);existing.Show();existing.ExecuteShortcut(Keys.Alt|Keys.F);Wait(existing);
            var boxes=All(existing).OfType<TextBox>().ToList();check(boxes.Single(c=>c.Name=="Title").Text=="Existing title"&&boxes.Single(c=>c.Multiline).Text=="Existing notes"&&boxes.Single(c=>c.Name=="Author").Text=="Jane Researcher","Updating an existing record autofills empty fields and preserves stored metadata");existing.Close();
        }
        string broken=Path.Combine(scratch,"broken.pdf");File.WriteAllText(broken,"not a PDF");
        using(var editor=new RecordEditor(new Record{Title="Manual entry"},true,broken))
        {
            editor.ShowInTaskbar=false;editor.StartPosition=FormStartPosition.Manual;editor.Location=new(-20000,-20000);editor.Show();editor.ExecuteShortcut(Keys.Alt|Keys.F);Wait(editor);
            check(All(editor).OfType<Button>().Single(b=>b.AccessibleName=="Create").Enabled&&All(editor).OfType<Label>().Any(l=>l.Text.StartsWith("Could not autofill")),"Damaged PDFs show an inline explanation and allow manual creation");editor.Close();
        }
        check(JsonIO.Hash(fixture)==hash,"Autofill does not modify the selected attachment");
    }
}
