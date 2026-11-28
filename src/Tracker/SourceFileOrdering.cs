using System.Collections;

namespace Tracker;

internal sealed record SourceFileEntry(string Path,string Name,string Type,DateTime Modified,DateTime Created,long Size)
{
    public static SourceFileEntry Read(FileInfo file)
    {
        try{return new(file.FullName,file.Name,file.Extension,file.LastWriteTimeUtc,file.CreationTimeUtc,file.Length);}
        catch(IOException){return new(file.FullName,file.Name,file.Extension,DateTime.MinValue,DateTime.MinValue,-1);}
        catch(UnauthorizedAccessException){return new(file.FullName,file.Name,file.Extension,DateTime.MinValue,DateTime.MinValue,-1);}
    }
}

internal sealed class SourceFileOrdering(IReadOnlyDictionary<string,SourceFileEntry> entries,string field,bool descending,Func<string,string>? status):IComparer
{
    public int Compare(object? x,object? y)
    {
        string first=(string)((ListViewItem)x!).Tag!,second=(string)((ListViewItem)y!).Tag!;
        var a=entries[first];var b=entries[second];
        int order=field switch
        {
            "Date modified"=>a.Modified.CompareTo(b.Modified),"Date created"=>a.Created.CompareTo(b.Created),
            "Size"=>a.Size.CompareTo(b.Size),"File type"=>StringComparer.OrdinalIgnoreCase.Compare(a.Type,b.Type),
            "Status"=>StringComparer.OrdinalIgnoreCase.Compare(status?.Invoke(first),status?.Invoke(second)),
            _=>StringComparer.OrdinalIgnoreCase.Compare(a.Name,b.Name)
        };
        if(order==0)order=StringComparer.OrdinalIgnoreCase.Compare(a.Name,b.Name);
        return descending?-order:order;
    }
}
