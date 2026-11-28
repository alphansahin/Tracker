namespace Tracker;

internal static class AdditionConfirmation
{
    static Func<IWin32Window,string,bool> prompt=(owner,message)=>MessageBox.Show(owner,message,"Confirm addition",
        MessageBoxButtons.YesNo,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.Yes;
    internal static bool Confirm(IWin32Window owner,string root,IEnumerable<Record> records)
    {
        var items=records.ToArray();if(items.Length==0)return false;
        string categories=string.Join(", ",items.Select(r=>r.Category).Distinct());
        return prompt(owner,$"Create {items.Length:N0} record(s) in {categories}?\n\nLibrary: {root}\n\nHave you finished the details? You can undo this addition while the addition window remains open.");
    }
    internal static IDisposable TestPrompt(Func<IWin32Window,string,bool> response)
    {var previous=prompt;prompt=response;return new Restore(()=>prompt=previous);}
    sealed class Restore(Action restore):IDisposable{public void Dispose()=>restore();}
}
