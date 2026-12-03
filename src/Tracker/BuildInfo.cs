using System.Reflection;

namespace Tracker;

internal static class BuildInfo
{
    internal static string ProductVersion
    {
        get
        {
            string? value=typeof(BuildInfo).Assembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;
            if(!string.IsNullOrWhiteSpace(value))return value.Split('+')[0];
            return typeof(BuildInfo).Assembly.GetName().Version?.ToString(3)??"3.0.0";
        }
    }
    internal static string DisplayName=>"Tracker v"+ProductVersion;
    static readonly Lazy<string> BinaryHash=new(CalculateExecutableHash);
    internal static string ExecutablePath=>Environment.ProcessPath is {} path&&!Path.GetFileNameWithoutExtension(path).Equals("dotnet",StringComparison.OrdinalIgnoreCase)?path:Path.Combine(AppContext.BaseDirectory,"Tracker.dll");
    internal static string CalculateExecutableHash()
    {
        try
        {
            using var stream=new FileStream(ExecutablePath,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete);
            return Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(stream));
        }
        catch(Exception ex)when(ex is IOException or UnauthorizedAccessException){return "Unavailable: "+ex.Message;}
    }
    internal static string ExecutableHash=>BinaryHash.Value;
    internal static string CompiledText
    {
        get
        {
            string? value=typeof(BuildInfo).Assembly.GetCustomAttributes<AssemblyMetadataAttribute>().FirstOrDefault(item=>item.Key=="BuildUtc")?.Value;
            return DateTimeOffset.TryParse(value,System.Globalization.CultureInfo.InvariantCulture,System.Globalization.DateTimeStyles.RoundtripKind,out var compiled)?"Compiled: "+compiled.ToLocalTime().ToString("yyyy-MM-dd HH:mm zzz")+" (local time)":"Compilation date unavailable";
        }
    }
}
