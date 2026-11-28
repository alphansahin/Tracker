namespace Tracker;

internal sealed class SourceFileListView : ListView
{
    protected override void WndProc(ref Message message)
    {
        // Native ListView flips a checkbox on filename double-click. Opening a source
        // file should preserve the import queue, so activate the row directly instead.
        if(message.Msg==0x0203)
        {
            long point=message.LParam.ToInt64();var hit=HitTest(new Point((short)(point&0xffff),(short)((point>>16)&0xffff)));
            if(hit.Item!=null&&(hit.Location&ListViewHitTestLocations.StateImage)==0)
            {
                hit.Item.Selected=true;hit.Item.Focused=true;OnItemActivate(EventArgs.Empty);message.Result=IntPtr.Zero;return;
            }
        }
        base.WndProc(ref message);
    }
    internal void DoubleClickItem(ListViewItem item)
    {
        var area=item.GetBounds(ItemBoundsPortion.Label);var point=new Point(area.Left+Math.Min(12,area.Width/2),area.Top+area.Height/2);
        var message=Message.Create(Handle,0x0203,new IntPtr(1),new IntPtr((point.Y<<16)|(point.X&0xffff)));WndProc(ref message);
    }
    internal void ActivateSelected()=>OnItemActivate(EventArgs.Empty);
    internal void ClickColumn(int index)=>OnColumnClick(new ColumnClickEventArgs(index));
}
