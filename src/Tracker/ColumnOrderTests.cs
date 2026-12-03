namespace Tracker;

internal static class ColumnOrderTests
{
    internal static void Run(string scratch,Action<bool,string> check)
    {
        using var main=new MainForm(null);main.VerifyResultColumnOrders(scratch,check);
    }
}
