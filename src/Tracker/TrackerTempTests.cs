namespace Tracker;

internal static class TrackerTempTests
{
    internal static void Run(string scratch,Action<bool,string> check)
    {
        string parent=Path.Combine(scratch,"Temporary ownership"),sessions=Path.Combine(parent,"sessions");Directory.CreateDirectory(parent);
        string other=Path.Combine(parent,"another-app.tmp");File.WriteAllText(other,"Do not touch");
        using var first=new TrackerTempSession(sessions);string firstFile=Path.Combine(first.Folder,"recording.wav");File.WriteAllText(firstFile,"Recording draft");
        using var second=new TrackerTempSession(sessions);string secondFile=Path.Combine(second.Folder,"recording.wav");File.WriteAllText(secondFile,"Second active instance");
        TrackerTempSession.CleanupAbandoned(sessions);
        check(File.Exists(firstFile)&&File.Exists(secondFile),"Temporary cleanup leaves both running Tracker instances' leased files intact");
        first.Dispose();check(!Directory.Exists(first.Folder)&&File.Exists(secondFile)&&File.ReadAllText(other)=="Do not touch","Closing a Tracker session removes only its own temporary files and preserves other apps and active instances");
        using(var held=new FileStream(secondFile,FileMode.Open,FileAccess.Read,FileShare.None))
        {
            second.Dispose();check(File.Exists(secondFile)&&File.Exists(Path.Combine(second.Folder,"session.lock")),"A locked temporary recording retains its ownership marker and lease file for later cleanup");
            TrackerTempSession.CleanupAbandoned(sessions);check(File.Exists(secondFile),"Locked abandoned session files remain available for a later retry");
        }
        TrackerTempSession.CleanupAbandoned(sessions);check(!Directory.Exists(second.Folder),"A later startup cleanup removes an abandoned Tracker session once its file lock is released");
        string unknown=Path.Combine(sessions,Guid.NewGuid().ToString("N"));Directory.CreateDirectory(unknown);string keep=Path.Combine(unknown,"unowned.txt");File.WriteAllText(keep,"Unrecognized data");
        TrackerTempSession.CleanupAbandoned(sessions);check(File.Exists(keep)&&File.Exists(other),"Session cleanup ignores unmarked folders and files belonging to other applications");
        string destination=Path.Combine(parent,"Completed.txt"),source=Path.Combine(parent,"Source.txt");File.WriteAllText(source,"Complete attachment contents");
        string staged=TrackerTemp.StagingFile(destination);
        check(!string.Equals(Path.GetPathRoot(destination),Path.GetPathRoot(TrackerTemp.Root),StringComparison.OrdinalIgnoreCase)||staged.StartsWith(TrackerTemp.Root+Path.DirectorySeparatorChar,StringComparison.OrdinalIgnoreCase),"Same-drive attachment and metadata staging uses Tracker's single user TEMP root outside the library");
        bool rejected=false;using(var held=new FileStream(source,FileMode.Open,FileAccess.Read,FileShare.None))try{TrackerTemp.CopyComplete(source,destination);}catch(IOException){rejected=true;}
        check(rejected&&!File.Exists(destination),"A locked source cannot publish an empty or partial attachment in the destination");
        TrackerTemp.CopyComplete(source,destination);check(File.ReadAllText(destination)=="Complete attachment contents","Only a fully written attachment is moved into its final destination");
        File.WriteAllText(source,"Replacement must not overwrite");bool collision=false;try{TrackerTemp.CopyComplete(source,destination);}catch(IOException){collision=true;}
        check(collision&&File.ReadAllText(destination)=="Complete attachment contents","Staged copying preserves an existing destination on filename collisions");
        int tries=0;TrackerTemp.RetryAccess(()=>{if(++tries<3)throw new IOException("Temporary sharing lock",unchecked((int)0x80070020));});
        check(tries==3,"Final file operations retry transient sharing locks without changing existing data");
        string metadata=Path.Combine(parent,"locked.json");JsonIO.Write(metadata,new{Title="Original"});string original=JsonIO.Hash(metadata);bool locked=false;
        using(var held=new FileStream(metadata,FileMode.Open,FileAccess.Read,FileShare.Read))try{JsonIO.Write(metadata,new{Title="Replacement"});}catch(IOException){locked=true;}
        check(locked&&JsonIO.Hash(metadata)==original,"A persistent destination lock fails safely after bounded retries and preserves the original JSON");
        JsonIO.Write(metadata,new{Title="Replacement"});check(File.ReadAllText(metadata).Contains("Replacement"),"Metadata can be saved again after the destination lock is released");
        string bucket=Path.Combine(parent,"committed-deletions",new string('A',24)),pending=Path.Combine(bucket,Guid.NewGuid().ToString("N"));Directory.CreateDirectory(pending);
        string journal=Path.Combine(pending,"operation.json"),pendingFile=Path.Combine(pending,"000000.data");JsonIO.Write(journal,new{Committed=true});File.WriteAllText(pendingFile,"Already deleted attachment");
        using(var held=new FileStream(pendingFile,FileMode.Open,FileAccess.Read,FileShare.None))
        {
            TrackerTemp.CleanupCommitted(parent);check(File.Exists(journal)&&File.Exists(pendingFile),"Exit cleanup preserves a locked committed operation's journal for a later retry");
        }
        TrackerTemp.CleanupCommitted(parent);check(!Directory.Exists(bucket)&&File.Exists(other),"Exit cleanup removes committed temporary operations from previously opened libraries without touching other apps' files");
        string unknownOperation=Path.Combine(bucket,Guid.NewGuid().ToString("N"));Directory.CreateDirectory(unknownOperation);File.WriteAllText(Path.Combine(unknownOperation,"operation.json"),"[]");
        TrackerTemp.CleanupCommitted(parent);check(Directory.Exists(unknownOperation),"Unrecognized temporary operation journals are preserved without failing shutdown cleanup");
    }
}
