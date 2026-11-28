using System.Runtime.InteropServices;
namespace Tracker;

// Windows 10/11's SQLite, without COM, registration, NuGet packages or a server.
public sealed class Sqlite : IDisposable
{
    IntPtr db;
    [DllImport("winsqlite3", CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_open_v2([MarshalAs(UnmanagedType.LPUTF8Str)] string path, out IntPtr db, int flags, IntPtr vfs);
    [DllImport("winsqlite3", CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_close(IntPtr db);
    [DllImport("winsqlite3", CallingConvention=CallingConvention.Cdecl)] static extern IntPtr sqlite3_errmsg(IntPtr db);
    [DllImport("winsqlite3", CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_prepare_v2(IntPtr db, [MarshalAs(UnmanagedType.LPUTF8Str)] string sql, int bytes, out IntPtr stmt, IntPtr tail);
    [DllImport("winsqlite3", CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_step(IntPtr stmt);
    [DllImport("winsqlite3", CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_finalize(IntPtr stmt);
    [DllImport("winsqlite3", CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_bind_text(IntPtr stmt, int index, [MarshalAs(UnmanagedType.LPUTF8Str)] string value, int length, IntPtr destructor);
    [DllImport("winsqlite3", CallingConvention=CallingConvention.Cdecl)] static extern IntPtr sqlite3_column_text(IntPtr stmt, int column);
    public Sqlite(string path)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        if (sqlite3_open_v2(path, out db, 6 | 0x10000, IntPtr.Zero) != 0) { string error = Error; Dispose(); throw new IOException(error); }
        Execute("PRAGMA busy_timeout=5000");
        Execute("PRAGMA journal_mode=WAL");
        Execute("PRAGMA synchronous=NORMAL");
        Execute("CREATE TABLE IF NOT EXISTS files(path TEXT PRIMARY KEY, stamp TEXT NOT NULL)");
        Execute("CREATE TABLE IF NOT EXISTS records(key INTEGER PRIMARY KEY,path TEXT NOT NULL,payload TEXT NOT NULL,category TEXT NOT NULL)");
        Execute("CREATE INDEX IF NOT EXISTS records_path ON records(path)");
        Execute("CREATE INDEX IF NOT EXISTS records_category_key ON records(category,key)");
        Execute("CREATE TABLE IF NOT EXISTS index_revision(id INTEGER PRIMARY KEY CHECK(id=1), value INTEGER NOT NULL)");
        Execute("INSERT OR IGNORE INTO index_revision VALUES(1,0)");
        foreach(string operation in new[]{"INSERT","UPDATE","DELETE"})Execute($"CREATE TRIGGER IF NOT EXISTS records_revision_{operation.ToLowerInvariant()} AFTER {operation} ON records BEGIN UPDATE index_revision SET value=value+1 WHERE id=1; END");
        Execute("CREATE TABLE IF NOT EXISTS grams(term TEXT NOT NULL,key INTEGER NOT NULL,PRIMARY KEY(term,key)) WITHOUT ROWID");
        Execute("CREATE INDEX IF NOT EXISTS grams_key ON grams(key)");
        Execute("CREATE TABLE IF NOT EXISTS issues(path TEXT NOT NULL,message TEXT NOT NULL)");
        // Version 3 caches store library-relative paths, so moving the library does not invalidate them.
        if(Query("PRAGMA user_version")[0][0]!="3")
        {
            Execute("BEGIN IMMEDIATE");
            try
            {
                if(Query("PRAGMA user_version")[0][0]!="3")
                {
                    Execute("DELETE FROM grams");Execute("DELETE FROM records");Execute("DELETE FROM files");Execute("DELETE FROM issues");Execute("PRAGMA user_version=3");
                }
                Execute("COMMIT");
            }
            catch{Execute("ROLLBACK");throw;}
        }
    }
    string Error => Marshal.PtrToStringUTF8(sqlite3_errmsg(db)) ?? "SQLite error";
    public List<string[]> Query(string sql, params string[] values)
        =>Read(sql,values).ToList();
    public IEnumerable<string[]> Read(string sql, params string[] values)
    {
        if (sqlite3_prepare_v2(db, sql, -1, out var stmt, IntPtr.Zero) != 0) throw new IOException(Error);
        try
        {
            for (int i=0;i<values.Length;i++) if (sqlite3_bind_text(stmt,i+1,values[i],-1,new IntPtr(-1))!=0) throw new IOException(Error);
            int rc;
            while ((rc=sqlite3_step(stmt)) == 100)
            { var row = new string[ColumnCount(stmt)]; for(int i=0;i<row.Length;i++) row[i]=Marshal.PtrToStringUTF8(sqlite3_column_text(stmt,i)) ?? ""; yield return row; }
            if(rc!=101) throw new IOException(Error);
        }
        finally { sqlite3_finalize(stmt); }
    }
    [DllImport("winsqlite3", EntryPoint="sqlite3_column_count", CallingConvention=CallingConvention.Cdecl)] static extern int ColumnCount(IntPtr stmt);
    public void Execute(string sql, params string[] values) => Query(sql, values);
    [DllImport("winsqlite3", CallingConvention=CallingConvention.Cdecl)] static extern int sqlite3_reset(IntPtr stmt);
    public void ExecuteMany(string sql,IEnumerable<string[]> rows)
    {
        if(sqlite3_prepare_v2(db,sql,-1,out var stmt,IntPtr.Zero)!=0)throw new IOException(Error);
        try
        {
            foreach(var row in rows)
            {
                for(int i=0;i<row.Length;i++)if(sqlite3_bind_text(stmt,i+1,row[i],-1,new IntPtr(-1))!=0)throw new IOException(Error);
                if(sqlite3_step(stmt)!=101)throw new IOException(Error);
                if(sqlite3_reset(stmt)!=0)throw new IOException(Error);
            }
        }
        finally{sqlite3_finalize(stmt);}
    }
    public void Dispose() { if(db!=IntPtr.Zero) { sqlite3_close(db); db=IntPtr.Zero; } }
}
