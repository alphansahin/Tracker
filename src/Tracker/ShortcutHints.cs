namespace Tracker;

internal sealed class ShortcutHints : IDisposable
{
    readonly Dictionary<Keys,Action> actions=[];
    readonly List<string> guide=[];
    readonly ToolTip hints=new(){InitialDelay=350,ReshowDelay=100,AutoPopDelay=20000,ShowAlways=true};
    public static string Text(Keys keys)
    {
        var parts=new List<string>();if((keys&Keys.Control)!=0)parts.Add("Ctrl");if((keys&Keys.Shift)!=0)parts.Add("Shift");if((keys&Keys.Alt)!=0)parts.Add("Alt");
        parts.Add((keys&Keys.KeyCode) switch{Keys.Insert=>"Ins",Keys.Delete=>"Del",Keys.Enter=>"Enter",Keys.Escape=>"Esc",Keys.Up=>"↑",Keys.Down=>"↓",Keys.Oemcomma=>",",var code=>code.ToString()});return string.Join('+',parts);
    }
    public void Add(Keys keys,Action action)
    {
        if(!actions.TryAdd(keys,action))throw new InvalidOperationException("Duplicate keyboard shortcut: "+Text(keys));
    }
    public void Register(Button button,string name,Keys keys,string description,bool newline=false,bool dispatch=true)
    {
        Update(button,name,keys,description,newline);
        guide.Add(name+" ("+Text(keys)+") — "+description);
        if(dispatch)Add(keys,()=>{if(button.Enabled&&button.Visible)button.PerformClick();});
    }
    public void Update(Button button,string name,Keys keys,string description,bool newline=false)
    {
        button.Text=name+(newline?"\n":" ")+"("+Text(keys)+")";button.AccessibleName=name;button.AccessibleDescription=description+" ("+Text(keys)+")";hints.SetToolTip(button,button.AccessibleDescription);
    }
    public void Register(ToolStripItem button,string name,Keys keys,string description,Action? execute=null)
    {
        button.Text=name;button.AccessibleName=name;button.ToolTipText=description+" ("+Text(keys)+")";button.AccessibleDescription=button.ToolTipText;
        guide.Add(name+" ("+Text(keys)+") — "+description);
        Add(keys,()=>{if(button.Enabled){if(execute!=null)execute();else button.PerformClick();}});
    }
    public void Register(ToolStripMenuItem item,string name,Keys keys,string description,Action execute)
    {
        item.Text=name;item.AccessibleName=name.TrimEnd('…');item.ShortcutKeyDisplayString=Text(keys);item.ShowShortcutKeys=true;item.ToolTipText=description+" ("+Text(keys)+")";item.AccessibleDescription=item.ToolTipText;
        guide.Add(name+" ("+Text(keys)+") — "+description);Add(keys,()=>{if(item.Enabled)execute();});
    }
    public bool Process(Keys keys){if(!actions.TryGetValue(keys,out var action))return false;action();return true;}
    public string Hint(Control control)=>hints.GetToolTip(control)??"";
    public void SetContext(Button button,string context)=>hints.SetToolTip(button,(button.AccessibleDescription??"")+"\n\n"+context);
    public string Guide()=>string.Join("\r\n\r\n",guide);
    public void Dispose()=>hints.Dispose();
}
