namespace Tracker;

public sealed partial class MainForm
{
    internal void VerifyDeepTreeIcons(string root,Action<bool,string> check)
    {
        previewMode=true;map=FolderMap.Load(root);BuildTree();
        var nodes=TreeNodes(tree.Nodes).Where(node=>node.Tag is TreeTag{Kind:"branch"}).ToArray();
        check(nodes.Length==101&&nodes[^1].ImageKey=="L100"&&tree.ImageList!.Images.ContainsKey("L100"),"Actual tree branches beyond L4 use their own generated embedded icon keys");timer.Stop();
    }
}
