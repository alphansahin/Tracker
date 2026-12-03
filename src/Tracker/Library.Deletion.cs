namespace Tracker;

public sealed partial class Library
{
    sealed class DeleteMove{public DeleteMove(){}public string Original{get;set;}="";public string Staged{get;set;}="";}
    sealed class DeleteOperation{public DeleteOperation(){}public bool Committed{get;set;}public List<DeleteMove> Moves{get;set;}=[];}
    internal const string DeletePending=".tracker-delete-pending";
    string DeletionLibraryKey=>Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(Root.ToUpperInvariant())))[..24];
    internal string DeletionCleanupRoot=>Path.Combine(TrackerTemp.Root,"committed-deletions",DeletionLibraryKey);
    void PruneLocalCleanupFolders()
    {
        // Nonrecursive deletion cannot remove another operation/library's files.
        foreach(string path in new[]{DeletionCleanupRoot,Path.GetDirectoryName(DeletionCleanupRoot)!,TrackerTemp.Root})
            try{if(Directory.Exists(path))Directory.Delete(path,false);}catch(IOException){}catch(UnauthorizedAccessException){}
    }
    void FinishCommittedDeletion(string directory)
    {
        // Only committed deletions may leave the portable library. Keep the journal
        // and its files together in an atomic same-volume rename, then clean outside sync.
        if(Path.GetPathRoot(directory)!.Equals(Path.GetPathRoot(DeletionCleanupRoot),StringComparison.OrdinalIgnoreCase))
        {
            string target=Path.Combine(DeletionCleanupRoot,Path.GetFileName(directory));
            try{Directory.CreateDirectory(DeletionCleanupRoot);RetryDelete(()=>Directory.Move(directory,target));directory=target;}
            catch(Exception ex)when(ex is IOException or UnauthorizedAccessException)
            {
                // Some cloud filters refuse a move outside their sync root. Cleanup
                // can still finish in place; if locked, its intact journal is retried.
                if(!Directory.Exists(directory)&&Directory.Exists(target))directory=target;
            }
        }
        try{RemoveDeleteDirectory(directory);}finally{PruneLocalCleanupFolders();}
    }
    void RemoveDeleteDirectory(string directory)
    {
        if(!Directory.Exists(directory))return;
        string allowed=Path.GetFullPath(Path.Combine(Root,DeletePending))+Path.DirectorySeparatorChar;
        string localAllowed=Path.GetFullPath(DeletionCleanupRoot)+Path.DirectorySeparatorChar;
        var info=new DirectoryInfo(directory);
        string full=Path.GetFullPath(directory);
        if((!full.StartsWith(allowed,StringComparison.OrdinalIgnoreCase)&&!full.StartsWith(localAllowed,StringComparison.OrdinalIgnoreCase))||SkipTraversalLink(info.Attributes,info.LinkTarget))throw new IOException("Unsafe deletion staging path.");
        if(Directory.EnumerateDirectories(directory).Any())throw new IOException("Unexpected subfolder in deletion staging; files were retained for review.");
        // Keep the authoritative journal until every staged file and backup is gone.
        // Dropbox/antivirus may lock one file after earlier files were removed.
        string manifest=Path.Combine(directory,"operation.json");
        foreach(string file in Directory.EnumerateFiles(directory).Where(file=>!file.Equals(manifest,StringComparison.OrdinalIgnoreCase)))RemoveStagedFile(file);
        RemoveStagedFile(manifest);
        RetryDelete(()=>Directory.Delete(directory,false));
    }
    static void RetryDelete(Action action)
    {
        for(int attempt=0;;attempt++)
        {
            try{action();return;}
            catch(IOException)when(attempt<3){Thread.Sleep(40*(attempt+1));}
            catch(UnauthorizedAccessException)when(attempt<3){Thread.Sleep(40*(attempt+1));}
        }
    }
    static void RemoveStagedFile(string path)=>RetryDelete(()=>{if(File.Exists(path)){File.SetAttributes(path,File.GetAttributes(path)&~FileAttributes.ReadOnly);File.Delete(path);}});
    void RollBackDeletion(string directory,DeleteOperation operation)
    {
        foreach(var move in operation.Moves.AsEnumerable().Reverse())
        {
            string staged=SafeFiles.Resolve(directory,move.Staged),original=SafeFiles.Resolve(Root,move.Original);if(!File.Exists(staged))continue;
            if(File.Exists(original))throw new IOException("Cannot restore deletion staging because a newer file exists: "+original+". Preserved files are in "+directory);
            Directory.CreateDirectory(Path.GetDirectoryName(original)!);File.Move(staged,original,false);
        }
        RemoveDeleteDirectory(directory);
    }
    void RecoverPendingDeletions()
    {
        var cleanupClock=System.Diagnostics.Stopwatch.StartNew();
        foreach(string cleanupRoot in new[]{DeletionCleanupRoot})
        {
        try
        {
        if(Directory.Exists(cleanupRoot))
        {
            var localInfo=new DirectoryInfo(cleanupRoot);
            if(SkipTraversalLink(localInfo.Attributes,localInfo.LinkTarget))throw new IOException("Local deletion cleanup must not be a linked folder.");
            foreach(string local in Directory.EnumerateDirectories(cleanupRoot))
            {
                try
                {
                    var info=new DirectoryInfo(local);if(SkipTraversalLink(info.Attributes,info.LinkTarget))throw new IOException("Linked local cleanup folders are not supported.");
                    if(!Directory.EnumerateFileSystemEntries(local).Any()){Directory.Delete(local);continue;}
                    if(!JsonIO.Read<DeleteOperation>(Path.Combine(local,"operation.json")).Committed)throw new IOException("Uncommitted files were retained for review.");
                    if(cleanupClock.ElapsedMilliseconds>500){Issues.Add("Deletion cleanup pending: temporary files will be retried: "+local);continue;}
                    RemoveDeleteDirectory(local);
                }
                catch(Exception ex){Issues.Add("Deletion cleanup pending: committed temporary files will be retried during Refresh and background checks: "+local+": "+ex.Message);}
            }
            PruneLocalCleanupFolders();
        }
        }
        catch(Exception ex)when(ex is IOException or UnauthorizedAccessException)
        {Issues.Add("Temporary deletion cleanup is unavailable; library operations can continue without administrator rights. Pending temporary files will be retried: "+ex.Message);}
        }
        string pending=Path.Combine(Root,DeletePending);if(!Directory.Exists(pending))return;
        var pendingInfo=new DirectoryInfo(pending);if(SkipTraversalLink(pendingInfo.Attributes,pendingInfo.LinkTarget))throw new IOException("Deletion staging must be a normal folder inside the library.");
        foreach(string directory in Directory.EnumerateDirectories(pending))
        {
            try
            {
                var info=new DirectoryInfo(directory);if(SkipTraversalLink(info.Attributes,info.LinkTarget))throw new IOException("Linked deletion staging folders are not supported.");
                if(!Directory.EnumerateFileSystemEntries(directory).Any()){Directory.Delete(directory);continue;}
                var operation=JsonIO.Read<DeleteOperation>(Path.Combine(directory,"operation.json"));
                if(operation.Committed)
                {
                    if(cleanupClock.ElapsedMilliseconds>500){Issues.Add("Deletion cleanup pending: staged files will be retried: "+directory);continue;}
                    try{FinishCommittedDeletion(directory);}
                    catch(Exception ex)when(ex is IOException or UnauthorizedAccessException){Issues.Add("Deletion cleanup pending: records are deleted; Windows or a sync application is still using staged files. Tracker retries during Refresh and background checks: "+directory+": "+ex.Message);}
                }
                else RollBackDeletion(directory,operation);
            }
            catch(Exception ex){Issues.Add("Interrupted deletion needs attention: "+directory+": "+ex.Message);}
        }
    }
    internal void CleanupTemporaryDeletions()=>RecoverPendingDeletions();
    internal int LastDeletionMetadataReads {get;private set;}
    public void DeleteRecords(IReadOnlyCollection<Record> selected,bool permanent=true,Action<string>? progress=null)
    {
        if(!permanent)throw new InvalidOperationException("New deletions permanently remove metadata and attachments; records are no longer hidden in Tracker trash.");
        LastDeletionMetadataReads=0;if(selected.Count==0)return;
        var reporter=new IndexProgressReporter(progress);reporter.Report("Checking library before deletion",force:true);
        // One safety refresh reconciles Dropbox changes and independent ownership.
        // Do not then deserialize the entire library a second time.
        Refresh(progress==null?null:message=>progress("Deletion check: "+message));
        if(Issues.Any(issue=>issue.Contains(".tracker.json:",StringComparison.OrdinalIgnoreCase)))throw new IOException("Resolve unreadable record metadata in Issues before deleting records.");
        string Identity(Record record)=>record.MetadataPath.ToUpperInvariant()+"|"+record.Id;
        var wanted=selected.Select(Identity).ToHashSet(StringComparer.Ordinal);var current=new List<Record>();
        var selectedPaths=selected.Select(record=>Path.GetFullPath(record.MetadataPath)).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        foreach(string path in selectedPaths)
        {
            _=SafeFiles.Resolve(Root,Relative(path));LastDeletionMetadataReads++;
            current.AddRange(ReadMetadata(path).Records.Where(record=>!record.PermanentlyDeleted&&wanted.Contains(Identity(record))));
        }
        if(current.Count!=wanted.Count)throw new IOException("A selected record changed or disappeared. Refresh and try again.");
        var owners=new Dictionary<string,List<string>>(StringComparer.OrdinalIgnoreCase);
        void Owner(string path,string identity){if(!owners.TryGetValue(path,out var list))owners[path]=list=[];list.Add(identity);}
        foreach(var reference in attachmentReferences)
        {
            string metadata=SafeFiles.Resolve(Root,reference.Metadata);
            Owner(SafeFiles.Resolve(Path.GetDirectoryName(metadata)!,reference.Attachment),metadata.ToUpperInvariant()+"|"+reference.Id);
        }
        // Hidden records have no active index rows. Retain their ownership guard.
        foreach(var row in db.Read("SELECT path FROM files WHERE NOT EXISTS(SELECT 1 FROM records WHERE records.path=files.path)"))
        {
            LastDeletionMetadataReads++;
            foreach(var record in ReadMetadata(SafeFiles.Resolve(Root,row[0])).Records.Where(record=>!record.PermanentlyDeleted))Owner(record.AttachmentPath,Identity(record));
        }
        var shared=current.FirstOrDefault(record=>owners.TryGetValue(record.AttachmentPath,out var list)&&list.Any(identity=>!wanted.Contains(identity)));
        if(shared!=null)throw new IOException("Deletion stopped: this attachment still has more than one owner. Resolve its indexing issue, then retry: "+shared.AttachmentPath);
        var paths=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach(var record in current)
        {
            paths.Add(record.MetadataPath);paths.Add(record.MetadataPath+".bak");paths.Add(record.AttachmentPath);
        }
        var operation=new DeleteOperation();foreach(string path in paths.Where(File.Exists))
        {
            for(string? parent=Path.GetDirectoryName(path);parent!=null&&!parent.Equals(Root,StringComparison.OrdinalIgnoreCase);parent=Path.GetDirectoryName(parent)){var info=new DirectoryInfo(parent);if(SkipTraversalLink(info.Attributes,info.LinkTarget))throw new IOException("Import an independent attachment copy before deleting files through a linked folder: "+path);}
            operation.Moves.Add(new(){Original=Relative(path),Staged=operation.Moves.Count.ToString("D6")+".data"});
        }
        string pendingRoot=Path.Combine(Root,DeletePending);var pendingInfo=new DirectoryInfo(pendingRoot);if(pendingInfo.Exists&&SkipTraversalLink(pendingInfo.Attributes,pendingInfo.LinkTarget))throw new IOException("Deletion staging must be a normal folder inside the library.");
        string directory=Path.Combine(Root,DeletePending,Guid.NewGuid().ToString("N"));Directory.CreateDirectory(directory);string manifest=Path.Combine(directory,"operation.json");JsonIO.Write(manifest,operation,true);
        try
        {
            int moved=0;foreach(var move in operation.Moves){File.Move(SafeFiles.Resolve(Root,move.Original),SafeFiles.Resolve(directory,move.Staged),false);reporter.Report("Staging files for deletion",++moved,operation.Moves.Count);}
            operation.Committed=true;JsonIO.Write(manifest,operation);
        }
        catch
        {
            operation.Committed=false;RollBackDeletion(directory,operation);Refresh();throw;
        }
        reporter.Report("Updating deleted search entries",0,selectedPaths.Length,force:true);
        db.Execute("BEGIN IMMEDIATE");
        try
        {
            int removed=0;foreach(string path in selectedPaths){RemoveIndex(Relative(path));reporter.Report("Updating deleted search entries",++removed,selectedPaths.Length);}
            db.Execute("COMMIT");
        }
        catch{db.Execute("ROLLBACK");throw;}
        finally{ResetSearchCache();}
        var relativePaths=selectedPaths.Select(Relative).ToHashSet(StringComparer.OrdinalIgnoreCase);
        attachmentReferences.RemoveAll(reference=>relativePaths.Contains(reference.Metadata));
        var deletedKeys=current.Select(RecordIssue.Key).ToHashSet(StringComparer.Ordinal);foreach(string key in RecordIssues.Keys.Where(deletedKeys.Contains).ToArray())RecordIssues.Remove(key);
        var missing=current.Select(record=>"Missing attachment: "+Relative(record.AttachmentPath)).ToHashSet(StringComparer.OrdinalIgnoreCase);Issues.RemoveAll(missing.Contains);
        reporter.Report("Removing staged files",force:true);
        try{FinishCommittedDeletion(directory);}
        catch(Exception ex)when(ex is IOException or UnauthorizedAccessException){Issues.Add("Deletion cleanup pending: records are deleted; Windows or syncing still has staged files open. Refresh will retry: "+directory+": "+ex.Message);}
        reporter.Report("Deletion complete",selectedPaths.Length,selectedPaths.Length,force:true);
    }
}
