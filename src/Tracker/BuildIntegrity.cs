using System.Security.Cryptography;
using System.Text;

namespace Tracker;

internal sealed record IntegrityResult(string Expected,string Current,string Status,bool HasReference,bool Matches);
internal static class BuildIntegrity
{
    internal static readonly byte[] Prefix=Encoding.ASCII.GetBytes("\r\nTracker-Integrity-SHA256-v1:");
    internal static readonly byte[] Suffix=Encoding.ASCII.GetBytes(":End-Tracker-Integrity\r\n");
    internal static int FooterLength=>Prefix.Length+64+Suffix.Length;
    internal static IntegrityResult Inspect(string path)
    {
        try
        {
            using var stream=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
            if(stream.Length<FooterLength)return Missing();
            var footer=new byte[FooterLength];stream.Position=stream.Length-footer.Length;stream.ReadExactly(footer);
            if(!footer.AsSpan(0,Prefix.Length).SequenceEqual(Prefix)||!footer.AsSpan(Prefix.Length+64).SequenceEqual(Suffix))return Missing();
            string expected=Encoding.ASCII.GetString(footer,Prefix.Length,64);
            if(expected.Length!=64||!expected.All(Uri.IsHexDigit))return Missing();expected=expected.ToUpperInvariant();
            long offset=stream.Length-FooterLength+Prefix.Length;string current=HashWithoutReference(stream,offset);
            bool match=expected.Equals(current,StringComparison.Ordinal);
            return new(expected,current,match?"Match — executable matches its embedded build reference.":"Changed — executable differs from its embedded build reference.",true,match);
        }
        catch(Exception ex)when(ex is IOException or UnauthorizedAccessException){return new("Unavailable","Unavailable","Unable to check: "+ex.Message,false,false);}
    }
    static IntegrityResult Missing()=>new("Unavailable","Unavailable","Embedded build reference is missing or damaged — cannot verify integrity.",false,false);
    static string HashWithoutReference(Stream stream,long offset)
    {
        using var hash=IncrementalHash.CreateHash(HashAlgorithmName.SHA256);byte[] buffer=new byte[65536];stream.Position=0;
        void Read(long count){while(count>0){int read=stream.Read(buffer,0,(int)Math.Min(count,buffer.Length));if(read==0)throw new EndOfStreamException();hash.AppendData(buffer,0,read);count-=read;}}
        Read(offset);stream.Position+=64;Read(stream.Length-stream.Position);return Convert.ToHexString(hash.GetHashAndReset());
    }
    // Used on isolated test fixtures. Release stamping is performed independently
    // by Stamp-Integrity.ps1 after dotnet publish creates the final executable.
    internal static void StampFixture(string path)
    {
        using var stream=new FileStream(path,FileMode.Open,FileAccess.ReadWrite,FileShare.None);
        stream.Position=stream.Length;stream.Write(Prefix);stream.Write(Encoding.ASCII.GetBytes(new string('0',64)));stream.Write(Suffix);
        long offset=stream.Length-FooterLength+Prefix.Length;string hash=HashWithoutReference(stream,offset);stream.Position=offset;stream.Write(Encoding.ASCII.GetBytes(hash));stream.Flush(true);
    }
}
