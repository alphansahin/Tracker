using System.Reflection;

namespace Tracker;

internal static class TreeIcons
{
    internal static Image? Embedded(string name)
    {
        var assembly=Assembly.GetExecutingAssembly();string? resource=assembly.GetManifestResourceNames().FirstOrDefault(path=>path.EndsWith(".icons."+name+".bmp",StringComparison.Ordinal));
        if(resource==null)return null;using var stream=assembly.GetManifestResourceStream(resource)!;using var bitmap=new Bitmap(stream);return new Bitmap(bitmap);
    }
    internal static ImageList Create(int maxLevel)
    {
        using var font=new Font("Microsoft Sans Serif",8.25f,FontStyle.Regular,GraphicsUnit.Point);
        int width=Math.Max(16,TextRenderer.MeasureText("L"+maxLevel,font,Size.Empty,TextFormatFlags.NoPadding).Width);
        var images=new ImageList{ImageSize=new(width,16),ColorDepth=ColorDepth.Depth32Bit};
        _=images.Handle; // Copy each bitmap immediately before its drawing buffer is disposed.
        foreach(string name in new[]{"LK","K"})
        {
            using var source=Embedded(name)??throw new InvalidDataException("Missing embedded tree icon: "+name);
            using var canvas=new Bitmap(width,16);using(var graphics=Graphics.FromImage(canvas)){graphics.Clear(Color.Transparent);graphics.DrawImage(source,new Rectangle(0,0,Math.Min(16,source.Width),16));}images.Images.Add(name,canvas);
        }
        for(int level=0;level<=maxLevel;level++)
        {
            using var canvas=new Bitmap(width,16);using(var graphics=Graphics.FromImage(canvas)){graphics.Clear(Color.White);TextRenderer.DrawText(graphics,"L"+level,font,new Point(0,0),Color.Navy,Color.White,TextFormatFlags.NoPadding);}images.Images.Add("L"+level,canvas);
        }
        return images;
    }
}
