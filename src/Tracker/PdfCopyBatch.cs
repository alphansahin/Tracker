using System.Collections.Specialized;

namespace Tracker;

internal sealed record PdfCopyFile(string Path,long Length,long ModifiedUtc);

// Historical type name; outgoing batches now support every attachment type.
internal sealed record PdfCopyBatch(PdfCopyFile[] Files,int Unavailable,int Duplicate)
{
    internal const DragDropEffects AllowedEffect=DragDropEffects.Copy;
    internal string SkippedDescription=>string.Join(", ",new[]{
        Unavailable>0?$"{Unavailable:N0} unavailable":null,
        Duplicate>0?$"{Duplicate:N0} duplicate":null}.Where(s=>s!=null));

    // Only probe source readability. No copying, staging, writes, or retained file handles.
    internal static PdfCopyBatch Prepare(IEnumerable<Record> records,CancellationToken cancellation=default,bool probeFiles=true)
    {
        var files=new List<PdfCopyFile>();var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int unavailable=0,duplicate=0;
        foreach(var record in records)
        {
            cancellation.ThrowIfCancellationRequested();
            try
            {
                string path=record.AttachmentPath;
                if(!seen.Add(path)){duplicate++;continue;}
                if(!probeFiles){files.Add(new(path,-1,-1));continue;}
                using(var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
                    stream.ReadByte(); // Empty attachments are valid files too.
                var info=new FileInfo(path);
                files.Add(new(path,info.Length,info.LastWriteTimeUtc.Ticks));
            }
            catch(Exception ex)when(ex is IOException or InvalidDataException or UnauthorizedAccessException or ArgumentException or NotSupportedException){unavailable++;}
        }
        return new(files.ToArray(),unavailable,duplicate);
    }

    internal bool SourcesUnchanged()
    {
        try{return Files.All(file=>{var info=new FileInfo(file.Path);return info.Exists&&info.Length==file.Length&&info.LastWriteTimeUtc.Ticks==file.ModifiedUtc;});}
        catch(Exception ex)when(ex is IOException or UnauthorizedAccessException){return false;}
    }

    internal DataObject CreateData()
    {
        if(Files.Length==0)throw new InvalidOperationException("No readable checked attachments are available to copy.");
        var data=new DataObject();var paths=new StringCollection();paths.AddRange(Files.Select(file=>file.Path).ToArray());
        // Real CF_HDROP paths are supported by Explorer and Chrome file-upload targets.
        // Do not use virtual shell streams that Chrome may not accept, or plain path text.
        data.SetFileDropList(paths);
        data.SetData("Preferred DropEffect",new MemoryStream(BitConverter.GetBytes((int)AllowedEffect)));
        return data;
    }

    internal long TotalBytes=>Files.Sum(file=>Math.Max(0,file.Length));
    internal static string FormatSize(long bytes)
    {
        string[] units=["B","KB","MB","GB","TB"];double value=bytes;int unit=0;
        while(value>=1024&&unit<units.Length-1){value/=1024;unit++;}
        return unit==0?$"{bytes:N0} B":$"{value:N1} {units[unit]}";
    }
    internal string ConfirmationText=>$"Copy {Files.Length:N0} {(Files.Length==1?"file":"files")} ({FormatSize(TotalBytes)})?";
}
