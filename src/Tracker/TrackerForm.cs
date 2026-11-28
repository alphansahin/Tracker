namespace Tracker;

// Use the same embedded multi-size icon for the main window and owned dialogs.
public class TrackerForm : Form
{
    readonly Icon applicationIcon;
    public TrackerForm()
    {
        using var stream=typeof(TrackerForm).Assembly.GetManifestResourceStream("Tracker.AppIcon")??throw new InvalidDataException("Tracker application icon is missing.");
        using var source=new Icon(stream);applicationIcon=(Icon)source.Clone();Icon=applicationIcon;
    }
    protected override void Dispose(bool disposing){base.Dispose(disposing);if(disposing)applicationIcon.Dispose();}
}
