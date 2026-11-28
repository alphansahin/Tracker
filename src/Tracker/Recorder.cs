using System.Runtime.InteropServices;
using System.Text;
namespace Tracker;
public sealed class Recorder : TrackerForm
{
    [DllImport("winmm.dll",CharSet=CharSet.Unicode)] static extern int mciSendString(string command,StringBuilder? result,int length,IntPtr callback);
    [DllImport("winmm.dll",CharSet=CharSet.Unicode)] static extern bool mciGetErrorString(int error,StringBuilder text,int length);
    readonly string alias="tracker"+Guid.NewGuid().ToString("N");
    readonly ShortcutHints shortcuts=new();
    readonly ComboBox rate=new(){DropDownStyle=ComboBoxStyle.DropDownList};
    readonly ComboBox bits=new(){DropDownStyle=ComboBoxStyle.DropDownList};
    readonly ComboBox channels=new(){DropDownStyle=ComboBoxStyle.DropDownList};
    readonly TrackBar position=new(){Minimum=0,Maximum=1,Dock=DockStyle.Fill,TickStyle=TickStyle.None,Margin=new(3,0,3,0)};
    readonly Label state=new(){Text="Ready",Dock=DockStyle.Fill,TextAlign=ContentAlignment.TopLeft};
    bool opened,recording;
    public string Output { get; }=TrackerTemp.NewFile(".wav");
    void Send(string command)
    {
        int rc=mciSendString(command,null,0,IntPtr.Zero);
        if(rc!=0) { var s=new StringBuilder(512); mciGetErrorString(rc,s,512); throw new IOException(s.ToString()); }
    }
    public Recorder()
    {
        Text="New recording"; Width=640; Height=260;MinimumSize=new(520,260);StartPosition=FormStartPosition.CenterParent;
        var panel=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new(12),ColumnCount=1,RowCount=5};Controls.Add(panel);
        foreach(int height in new[]{56,22,34,44})panel.RowStyles.Add(new(SizeType.Absolute,height));panel.RowStyles.Add(new(SizeType.Percent,100));
        var formats=new TableLayoutPanel{Name="RecordingFormat",Dock=DockStyle.Fill,ColumnCount=3,RowCount=2,Margin=Padding.Empty};
        for(int i=0;i<3;i++)formats.ColumnStyles.Add(new(SizeType.Percent,100f/3));formats.RowStyles.Add(new(SizeType.Absolute,20));formats.RowStyles.Add(new(SizeType.Absolute,30));panel.Controls.Add(formats,0,0);
        rate.Items.AddRange(["6000","8000","11025","22050","44100"]); rate.SelectedItem="44100";
        bits.Items.AddRange(["8","16"]); bits.SelectedItem="16"; channels.Items.AddRange(["Mono (1 channel)","Stereo (2 channels)"]);channels.SelectedIndex=1;
        var inputs=new[]{rate,bits,channels};var labels=new[]{"Sample rate (Hz)","Resolution (bits)","Channels"};
        for(int i=0;i<3;i++){formats.Controls.Add(new Label{Text=labels[i],Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft},i,0);inputs[i].Anchor=AnchorStyles.Left|AnchorStyles.Right;formats.Controls.Add(inputs[i],i,1);}
        var positionLabel=new Label{Text="Playback starting position: 0 ms",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft};panel.Controls.Add(positionLabel,0,1);panel.Controls.Add(position,0,2);
        position.ValueChanged+=(_,_)=>positionLabel.Text=$"Playback starting position: {position.Value:N0} ms";
        var start=new Button{Text="Record"}; var stop=new Button{Text="Stop",Enabled=false}; var play=new Button{Text="Play",Enabled=false}; var save=new Button{Text="Use recording",Enabled=false};
        var actions=new TableLayoutPanel{Name="RecordingActions",Dock=DockStyle.Fill,ColumnCount=4,RowCount=1,Margin=Padding.Empty};foreach(var button in new[]{start,stop,play,save}){actions.ColumnStyles.Add(new(SizeType.Percent,25));button.Dock=DockStyle.Fill;actions.Controls.Add(button);}panel.Controls.Add(actions,0,3);panel.Controls.Add(state,0,4);
        shortcuts.Register(start,"Record",Keys.Control|Keys.R,"Start a new recording with the selected audio format",true);shortcuts.Register(stop,"Stop",Keys.Control|Keys.T,"Stop recording or playback",true);shortcuts.Register(play,"Play",Keys.Control|Keys.P,"Play from the selected starting position",true);shortcuts.Register(save,"Use recording",Keys.Control|Keys.S,"Use this recording and enter its document metadata",true);shortcuts.Add(Keys.Escape,Close);
        void Attempt(Action action) { try { action(); } catch(Exception ex) { MessageBox.Show(this,ex.Message,"Recording error"); } }
        start.Click+=(_,_)=>Attempt(()=>
        {
            if(opened) Send("close "+alias);
            opened=false; Send("open new type waveaudio alias "+alias); opened=true;
            Send($"set {alias} time format milliseconds");Send($"set {alias} channels {channels.SelectedIndex+1}");Send($"set {alias} samplespersec {rate.Text}");Send($"set {alias} bitspersample {bits.Text}"); Send("record "+alias);
            recording=true; start.Enabled=false; stop.Enabled=true; play.Enabled=save.Enabled=false;rate.Enabled=bits.Enabled=channels.Enabled=false;state.Text="Recording…";
        });
        stop.Click+=(_,_)=>Attempt(()=>
        {
            Send("stop "+alias);recording=false;start.Enabled=true;stop.Enabled=false;play.Enabled=save.Enabled=true;rate.Enabled=bits.Enabled=channels.Enabled=true;
            var length=new StringBuilder(64);int rc=mciSendString("status "+alias+" length",length,64,IntPtr.Zero);if(rc!=0)throw new IOException("Cannot determine recording length.");
            position.Value=0;position.Maximum=int.TryParse(length.ToString(),out int ms)?Math.Max(1,ms):1;position.TickFrequency=Math.Max(1,position.Maximum/10);state.Text="Stopped — ready to play or save.";
        });
        play.Click+=(_,_)=>Attempt(()=>{Send($"play {alias} from {position.Value}");stop.Enabled=true;state.Text="Playing…";});
        save.Click+=(_,_)=>Attempt(()=>{ Send("stop "+alias);Send($"save {alias} \"{Output}\""); DialogResult=DialogResult.OK; });
        FormClosed+=(_,_)=>{ if(opened) mciSendString("close "+alias,null,0,IntPtr.Zero); if(recording) recording=false; };
    }
    protected override bool ProcessCmdKey(ref Message msg,Keys keyData)=>shortcuts.Process(keyData)||base.ProcessCmdKey(ref msg,keyData);
    protected override void Dispose(bool disposing){if(disposing)shortcuts.Dispose();base.Dispose(disposing);}
}

