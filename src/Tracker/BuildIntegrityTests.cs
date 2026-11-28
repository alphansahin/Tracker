namespace Tracker;

internal static class BuildIntegrityTests
{
    internal static void Run(string scratch,Action<bool,string> check)
    {
        string file=Path.Combine(scratch,"Integrity fixture.bin");File.WriteAllBytes(file,Enumerable.Range(0,256).Select(value=>(byte)value).ToArray());
        check(!BuildIntegrity.Inspect(file).HasReference,"An unstamped executable is reported as missing a reference, never as a successful match");
        BuildIntegrity.StampFixture(file);var original=BuildIntegrity.Inspect(file);check(original.HasReference&&original.Matches&&original.Expected==original.Current&&original.Expected.Length==64,"An embedded build reference matches independently calculated integrity data");
        using(var stream=new FileStream(file,FileMode.Open,FileAccess.ReadWrite)){stream.Position=20;stream.WriteByte(199);}
        var changed=BuildIntegrity.Inspect(file);check(changed.HasReference&&!changed.Matches&&changed.Expected==original.Expected&&changed.Current!=original.Current,"Changing executable bytes leaves the embedded reference fixed and reports Changed");
        using(var stream=new FileStream(file,FileMode.Open,FileAccess.ReadWrite)){stream.Position=20;stream.WriteByte(20);}
        using(var stream=new FileStream(file,FileMode.Open,FileAccess.ReadWrite)){stream.Position=stream.Length-BuildIntegrity.FooterLength+BuildIntegrity.Prefix.Length;stream.WriteByte((byte)(original.Expected[0]=='0'?'1':'0'));}
        var referenceChanged=BuildIntegrity.Inspect(file);check(referenceChanged.HasReference&&!referenceChanged.Matches&&referenceChanged.Current==original.Current,"Changing the reference field itself is also detected; only that field is excluded from the calculated integrity hash");
        using(var stream=new FileStream(file,FileMode.Append,FileAccess.Write))stream.WriteByte(0);
        check(!BuildIntegrity.Inspect(file).HasReference,"Appending data after the embedded reference is reported as damaged or missing integrity metadata");
    }
}
