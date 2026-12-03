namespace Tracker;

internal static class UiThread
{
    public static void Run(Control control,Action action)
    {
        if(control.IsDisposed||control.Disposing||!control.IsHandleCreated)return;
        void Apply(){if(!control.IsDisposed&&!control.Disposing&&control.IsHandleCreated)action();}
        try{if(control.InvokeRequired)control.Invoke(Apply);else Apply();}
        catch(ObjectDisposedException){}
        catch(InvalidOperationException) when(control.IsDisposed||control.Disposing||!control.IsHandleCreated){}
    }
}
