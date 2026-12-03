using System.Runtime.InteropServices;

namespace Tracker;

internal static class PdfCopyTests
{
    [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
    struct ShellOperation
    {
        internal nint Owner;
        internal uint Function;
        [MarshalAs(UnmanagedType.LPWStr)] internal string From;
        [MarshalAs(UnmanagedType.LPWStr)] internal string To;
        internal ushort Flags;
        [MarshalAs(UnmanagedType.Bool)] internal bool Aborted;
        internal nint Mappings;
        [MarshalAs(UnmanagedType.LPWStr)] internal string? Progress;
    }
    [DllImport("shell32.dll",CharSet=CharSet.Unicode,EntryPoint="SHFileOperationW")]
    static extern int ShellCopy(ref ShellOperation operation);

    internal static void Run(string scratch,Action<bool,string> check)
    {
        string root=Path.Combine(scratch,"Outgoing PDF fixtures");Directory.CreateDirectory(root);
        string first=Path.Combine(root,"paper α.pdf"),second=Path.Combine(root,"Another PAPER.PDF"),text=Path.Combine(root,"notes.txt"),empty=Path.Combine(root,"empty.pdf"),locked=Path.Combine(root,"locked.pdf");
        foreach(string file in new[]{first,second,locked})File.WriteAllText(file,"%PDF-1.4\n"+Path.GetFileName(file)+"\n%%EOF");
        File.WriteAllText(text,"not a PDF");File.WriteAllText(empty,"");
        Record RecordFor(string attachment)=>new(){Attachment=attachment,MetadataPath=Path.Combine(root,attachment+".tracker.json")};
        var one=RecordFor(Path.GetFileName(first));var two=RecordFor(Path.GetFileName(second));
        File.WriteAllText(one.MetadataPath,"{\"metadata\":\"must stay here\"}");
        string firstHash=JsonIO.Hash(first),secondHash=JsonIO.Hash(second),metadataHash=JsonIO.Hash(one.MetadataPath);
        var sources=new[]{one,two,one,RecordFor("notes.txt"),RecordFor("missing.pdf"),RecordFor("empty.pdf"),RecordFor("locked.pdf"),RecordFor("..\\outside.pdf")};
        PdfCopyBatch batch;
        using(var held=new FileStream(locked,FileMode.Open,FileAccess.ReadWrite,FileShare.None))
            batch=PdfCopyBatch.Prepare(sources);
        check(batch.Files.Select(file=>file.Path).SequenceEqual(new[]{first,second,text,empty})&&batch.Unavailable==3&&batch.Duplicate==1,
            "Attachment copy includes mixed types and empty files, deduplicates paths, and skips missing/locked/unsafe entries");
        using(var probe=new FileStream(second,FileMode.Open,FileAccess.ReadWrite,FileShare.None))
            check(probe.CanWrite,"PDF preparation releases all source handles before the outgoing drag");
        var data=batch.CreateData();var paths=(string[])data.GetData(DataFormats.FileDrop)!;
        check(paths.SequenceEqual(new[]{first,second,text,empty})&&paths.All(Path.IsPathFullyQualified),"Explorer/Chrome file-drop payload contains absolute real attachment paths, including Unicode and spaces");
        check(!data.GetDataPresent(DataFormats.UnicodeText)&&!data.GetDataPresent(DataFormats.Text)&&paths.All(path=>!path.EndsWith(".json",StringComparison.OrdinalIgnoreCase)),
            "Outgoing drag exposes attachments only, without JSON or plain path-text fallbacks");
        var preferred=(MemoryStream)data.GetData("Preferred DropEffect")!;
        check(PdfCopyBatch.AllowedEffect==DragDropEffects.Copy&&BitConverter.ToInt32(preferred.ToArray())==(int)DragDropEffects.Copy,
            "OLE allowed and preferred effects request copying only, never moving library files");
        check(batch.TotalBytes==paths.Sum(path=>new FileInfo(path).Length)&&batch.ConfirmationText==$"Copy 4 files ({PdfCopyBatch.FormatSize(batch.TotalBytes)})?"&&!batch.ConfirmationText.Contains('\n'),
            "Generic confirmation reports the exact file count and combined size without long instructions");
        bool cancelled=false;using(var cancellation=new CancellationTokenSource()){cancellation.Cancel();try{PdfCopyBatch.Prepare(sources,cancellation.Token);}catch(OperationCanceledException){cancelled=true;}}
        check(cancelled,"Cancelled PDF preparation stops without creating outgoing data");
        check(PdfCopyBatch.Prepare([RecordFor("notes.txt")]).Files.Length==1,"Non-PDF-only checked batches are supported");
        var arbitrary=new List<Record>();
        foreach(string name in new[]{"report.docx","archive.zip","data.json","binary.bin","README"})
        {
            File.WriteAllBytes(Path.Combine(root,name),new byte[]{0,1,2,3,255});arbitrary.Add(RecordFor(name));
        }
        var mixed=PdfCopyBatch.Prepare(arbitrary);check(mixed.Files.Length==arbitrary.Count&&mixed.Files.Select(file=>file.Path).SequenceEqual(arbitrary.Select(record=>record.AttachmentPath)),"DOCX, ZIP, JSON attachments, binary and extensionless files are accepted without format filtering");
        check(mixed.TotalBytes==25&&!mixed.Files.Any(file=>file.Path==one.MetadataPath),"Attachment size totals cover every selected type without adding Tracker metadata sidecars");
        File.SetAttributes(first,FileAttributes.ReadOnly);
        try{check(PdfCopyBatch.Prepare([one]).Files.Length==1,"Read-only PDFs can be prepared for copying without requesting write access");}
        finally{File.SetAttributes(first,FileAttributes.Normal);}
        string left=Path.Combine(root,"left"),right=Path.Combine(root,"right");Directory.CreateDirectory(left);Directory.CreateDirectory(right);
        File.WriteAllText(Path.Combine(left,"same.pdf"),"left PDF");File.WriteAllText(Path.Combine(right,"same.pdf"),"right PDF");
        var sameNames=PdfCopyBatch.Prepare([new Record{MetadataPath=Path.Combine(left,"same.pdf.tracker.json"),Attachment="same.pdf"},new Record{MetadataPath=Path.Combine(right,"same.pdf.tracker.json"),Attachment="same.pdf"}]);
        check(sameNames.Files.Length==2&&sameNames.Files[0].Path!=sameNames.Files[1].Path,"Different PDFs sharing a filename retain both real source paths for the destination to handle");

        // Exercise Windows Shell's folder-copy consumer against the exact CF_HDROP path list.
        // This tests Explorer's copying mechanism, not a simulated live Explorer mouse gesture.
        string destination=Path.Combine(scratch,"PDF shell copy destination");Directory.CreateDirectory(destination);
        var operation=new ShellOperation{Function=2,From=string.Join('\0',paths)+"\0\0",To=destination+"\0\0",Flags=0x0010|0x0004|0x0200|0x0400};
        int result=ShellCopy(ref operation);
        check(result==0&&!operation.Aborted&&paths.All(path=>File.Exists(Path.Combine(destination,Path.GetFileName(path)))&&JsonIO.Hash(path)==JsonIO.Hash(Path.Combine(destination,Path.GetFileName(path)))),
            "Windows Shell copies the outgoing file list to a folder with byte-identical attachment contents");
        check(!Directory.EnumerateFiles(destination).Any(path=>path.EndsWith(".json",StringComparison.OrdinalIgnoreCase))&&JsonIO.Hash(one.MetadataPath)==metadataHash&&JsonIO.Hash(first)==firstHash&&JsonIO.Hash(second)==secondHash,
            "Folder copy leaves original library PDFs/metadata unchanged and omits JSON sidecars");
        check(batch.SourcesUnchanged(),"Prepared PDF source stamps remain valid after a folder copy");
        File.AppendAllText(second,"changed");check(!batch.SourcesUnchanged(),"Changing a prepared source invalidates its outgoing approval stamp");
        File.Delete(first);check(!batch.SourcesUnchanged(),"Removing a prepared source invalidates its outgoing approval stamp");
        using var main=new MainForm(null);main.VerifyPdfCopyUi(scratch,check);
    }
}
