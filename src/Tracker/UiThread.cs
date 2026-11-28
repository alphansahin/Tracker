namespace Tracker;

internal static class UiThread
{
    public static void Run(Control control,Action action)
    {
        if(control.IsDisposed||!control.IsHandleCreated)return;
        try{if(control.InvokeRequired)control.Invoke(action);else action();}
        catch(InvalidOperationException) when(control.IsDisposed||!control.IsHandleCreated){}
    }
}
