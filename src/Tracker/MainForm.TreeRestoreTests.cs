using System.Text.Json;

namespace Tracker;

public sealed partial class MainForm
{
    void VerifyTreeOpeningRestore(Action<bool,string> check)
    {
        var savedMap=map;var savedView=CaptureViewState();string path=FolderMap.FilePath(library!.Root);
        try
        {
            activeFolder=false;map=new FolderMap{Roots=[new FolderNode{Title="Open root",Expanded=true,Keywords=["radio"],Children=[new FolderNode{Title="Closed child",Keywords=["MIMO"]}]},new FolderNode{Title="Closed root",Keywords=["OFDM"]}]};
            JsonIO.Write(path,map);mapHash=JsonIO.Hash(path);mapDirty=false;BuildTree();tree.SelectedNode=null;
            Dictionary<string,bool> State()=>TreeNodes(tree.Nodes).Where(node=>node.Nodes.Count>0).ToDictionary(ExpansionKey,node=>node.IsExpanded);
            var baseline=State();string normalMap=JsonSerializer.Serialize(map,JsonIO.Options);var sameRows=rows;
            bool Same()=>State().Count==baseline.Count&&State().All(pair=>baseline[pair.Key]==pair.Value);
            SetTreeExpansion(true);check(expandTree.Text.StartsWith("Restore openings")&&collapseTree.Text.StartsWith("Collapse all")&&expandTree.AccessibleDescription!.Contains("Restore")&&expandTree.Text.Contains("Ctrl+Shift+X"),"Expanded toggle changes its label and hover to Restore openings while preserving its shortcut");
            SetTreeExpansion(true);check(Same()&&expansionOverride==null&&ReferenceEquals(rows,sameRows)&&expandTree.Text.StartsWith("Expand all"),"Expand-all toggle restores the exact previous branch openings and original label without changing results");
            SetTreeExpansion(false);check(collapseTree.Text.StartsWith("Restore openings")&&expandTree.Text.StartsWith("Expand all")&&collapseTree.Text.Contains("Ctrl+Shift+B"),"Collapsed toggle shows Restore openings on the active button only");
            SetTreeExpansion(false);check(Same()&&expansionOverride==null&&collapseTree.Text.StartsWith("Collapse all"),"Collapse-all toggle restores the previous mixed open/closed state and original label");
            SetTreeExpansion(true);SetTreeExpansion(false);SetTreeExpansion(false);check(Same(),"Switching expand/collapse modes retains the original opening snapshot");
            SetTreeExpansion(true);check(JsonSerializer.Serialize(map,JsonIO.Options)==normalMap,"Temporary expansion does not overwrite normal openings in the saved map model");
            mapDirty=true;SaveMap();map=FolderMap.Load(library.Root);BuildTree();check(Same()&&expansionOverride==null,"Reloading after a saved temporary expanded view restores the normal openings");
        }
        finally{map=savedMap;JsonIO.Write(path,map);mapHash=JsonIO.Hash(path);mapDirty=false;BuildTree();ApplyViewState(savedView);}
    }
}
