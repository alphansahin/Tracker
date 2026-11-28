using System.Text.Json;

namespace Tracker;

public sealed partial class MainForm
{
    internal void VerifyLargeLibraryViews(string root,Action<bool,string> check,List<string> log)
    {
        previewMode=true;library=new Library(root);library.Refresh();map=FolderMap.Load(root);mapHash=JsonIO.Hash(FolderMap.FilePath(root));BuildTree();
        ShowInTaskbar=false;StartPosition=FormStartPosition.Manual;Location=new(-20000,-20000);Show();Application.DoEvents();
        activeFolder=false;search.Clear();RunSearch();int documents=rows.Count;
        tabs.SelectedIndex=1;tabs.SelectedIndex=0;Application.DoEvents();
        var documentsGrid=grid;int resizeCount=resultGridResizes;
        grid.CurrentCell=grid.Rows[Math.Min(100,documents-1)].Cells[1];
        int selectedIndex=grid.CurrentCell.RowIndex,scrollIndex=grid.FirstDisplayedScrollingRowIndex;
        int payloads=library.SearchPayloadReads,executions=library.SearchExecutions;
        var watch=System.Diagnostics.Stopwatch.StartNew();tabs.SelectedIndex=1;tabs.SelectedIndex=0;Application.DoEvents();watch.Stop();
        check(rows.Count==documents&&library.SearchPayloadReads==payloads&&library.SearchExecutions==executions,"Returning between Documents and Chronicles reuses cached views without rereading document payloads or rerunning searches");
        check(ReferenceEquals(grid,documentsGrid)&&resultGridResizes==resizeCount,"Returning to a category retains its native grid without reconstructing rows");
        check(grid.CurrentCell?.RowIndex==selectedIndex&&grid.FirstDisplayedScrollingRowIndex==scrollIndex,"Returning to a category retains its selected row and scroll position");
        log.Add($"BENCHMARK: Documents → Chronicles → Documents with {documents:N0} PDF-style records: {watch.Elapsed.TotalMilliseconds:F2}ms");
        search.Text="publication 00001";RunSearch();int filtered=rows.Count;executions=library.SearchExecutions;payloads=library.SearchPayloadReads;
        tabs.SelectedIndex=1;tabs.SelectedIndex=0;Application.DoEvents();
        check(rows.Count==filtered&&library.SearchExecutions==executions&&library.SearchPayloadReads==payloads,"Filtered inactive-tab counts and returning tab views do not rerun hidden document queries");
        var savedRows=rows;long savedRevision=library.SearchRevision;
        using(var bookkeeping=new Sqlite(library.CachePath))bookkeeping.Execute("INSERT INTO issues(path,message) VALUES(?,?)","ui-bookkeeping","Non-record update");
        tabs.SelectedIndex=1;tabs.SelectedIndex=0;Application.DoEvents();
        check(ReferenceEquals(savedRows,rows)&&library.SearchRevision==savedRevision&&library.SearchPayloadReads==payloads,"Tab switching after non-record database updates retains the sorted list and avoids document reloading");
        var newRecord=library.Add(new Record{Title="Added after cached view"},null,"fixture");search.Text="Added after cached view";RunSearch();
        check(rows.Any(record=>record.Id==newRecord.Id),"Changed library data invalidates cached UI views");
        timer.Stop();Hide();mapDirty=false;
    }
    Library? viewCacheOwner;long viewCacheRevision=-1;
    readonly Dictionary<string,(string Signature,List<Record> Rows)> viewCache=new(StringComparer.Ordinal);
    readonly Dictionary<string,(List<Record> Raw,List<Record> Sorted,string Field,bool Ascending)> sortedViews=new(StringComparer.Ordinal);
    List<Record> CachedSort(string category,List<Record> raw,Func<Record,string> field,IComparer<string> comparer)
    {
        if(sortField!="Issue"&&sortedViews.TryGetValue(category,out var existing)&&ReferenceEquals(existing.Raw,raw)&&existing.Field==sortField&&existing.Ascending==sortAscending)return existing.Sorted;
        var sorted=(sortAscending?raw.OrderBy(field,comparer):raw.OrderByDescending(field,comparer)).ToList();
        sortedViews[category]=(raw,sorted,sortField,sortAscending);return sorted;
    }
    List<Record> CachedView(string category,string filter,Action<SearchProgress>? progress=null)
    {
        var current=library!;long revision=current.SearchRevision;
        if(!ReferenceEquals(viewCacheOwner,current)||viewCacheRevision!=revision){viewCache.Clear();sortedViews.Clear();viewCacheOwner=current;viewCacheRevision=revision;}
        bool folder=category=="documents"&&activeFolder;
        string[]? rules=folder?Rules().ToArray():filter.Length>0?KeywordRules.SearchRows(filter):null;
        string[]? extra=folder&&filter.Length>0?KeywordRules.SearchRows(filter):null;
        string signature=JsonSerializer.Serialize(new{folder,rules,extra});
        if(viewCache.TryGetValue(category,out var cached)&&cached.Signature==signature){progress?.Invoke(new("Using cached results",cached.Rows.Count,cached.Rows.Count));return cached.Rows;}
        var results=current.Search(category,rules:rules,extraRules:extra,progress:progress);viewCache[category]=(signature,results);return results;
    }
}
