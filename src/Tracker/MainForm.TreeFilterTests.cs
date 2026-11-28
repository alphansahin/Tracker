using System.Text.Json;

namespace Tracker;

public sealed partial class MainForm
{
    void VerifyTreeFilter(Action<bool,string> check,string output)
    {
        var savedMap=map;var savedView=CaptureViewState();bool savedDirty=mapDirty;string mapHashBefore=JsonIO.Hash(FolderMap.FilePath(library!.Root));
        try
        {
            map=new FolderMap{Roots=[new FolderNode{Title="Projects",Expanded=true,Children=[new FolderNode{Title="Wireless networks",Keywords=["radio, MIMO","OFDM"]},new FolderNode{Title="Optics",Keywords=["photons"]}]},new FolderNode{Title="Books",Keywords=["history"]}]};
            BuildTree();var originalRoots=tree.Nodes.Cast<TreeNode>().ToArray();
            tree.SelectedNode=TreeNodes(tree.Nodes).Single(node=>node.Text=="radio, MIMO");SetActiveFolder(true);mapDirty=false;
            var baseline=TreeNodes(tree.Nodes).ToDictionary(ExpansionKeyForTest,node=>node.IsExpanded);
            string model=JsonSerializer.Serialize(map,JsonIO.Options),path=FolderPath();var previousRows=rows;var previousRules=Rules().ToArray();int payloads=library.SearchPayloadReads;
            treeFilter.Text="WIRELESS";
            check(TreeFilterActive&&tree.Nodes.Count==1,"Tree filtering applies immediately as text changes, without Enter or a button");
            check(TreeFilterActive&&tree.Nodes.Count==1&&tree.Nodes[0].Text=="Projects"&&tree.Nodes[0].Nodes.Count==1&&tree.Nodes[0].Nodes[0].Text=="Wireless networks"&&tree.Nodes[0].Nodes[0].Nodes.Count>0&&!tree.Nodes[0].Nodes[0].IsExpanded,"Tree filter reveals matching folders with complete collapsed subtrees for manual expansion");
            var matchedFolder=tree.Nodes[0].Nodes[0];matchedFolder.Expand();matchedFolder.Nodes[0].Expand();
            check(TreeNodes(matchedFolder.Nodes).Any(node=>node.Text=="OFDM")&&matchedFolder.Nodes[0].IsExpanded,"A matching folder and its keyword group can be expanded manually to reveal nonmatching children");matchedFolder.Collapse();
            check(ReferenceEquals(rows,previousRows)&&Rules().SequenceEqual(previousRules)&&FolderPath()==path&&activeFolder&&library.SearchPayloadReads==payloads,"Filtering the tree preserves active document results, keyword rules and selected path without querying records");
            tree.Nodes[0].Collapse();check(!mapDirty&&JsonSerializer.Serialize(map,JsonIO.Options)==model,"Expanding or collapsing filtered tree views does not overwrite saved map openings");
            treeFilter.Text="photons";ApplyTreeFilter();check(TreeNodes(tree.Nodes).Any(node=>node.Text=="Optics")&&TreeNodes(tree.Nodes).Any(node=>node.Text=="photons")&&!TreeNodes(tree.Nodes).Any(node=>node.Text=="Wireless networks")&&Rules().SequenceEqual(previousRules),"Keyword-text filtering keeps its branch path while a hidden active selection retains its rules");
            treeFilterKeywords.Checked=false;check(tree.Nodes.Count==0&&Rules().SequenceEqual(previousRules)&&ReferenceEquals(rows,previousRows),"Disabling Include keywords immediately excludes keyword-only matches without changing document rules");
            treeFilter.Text="Wireless";
            check(TreeNodes(tree.Nodes).Any(node=>node.Text=="Wireless networks")&&TreeNodes(tree.Nodes).Where(node=>node.Tag is TreeTag{Kind:"group"}).All(node=>!node.IsExpanded),"Folder-only filtering expands matching folders while keeping keyword groups collapsed, even with an active keyword leaf");
            SetTreeExpansion(true);check(TreeNodes(tree.Nodes).Where(node=>node.Tag is TreeTag{Kind:"group"}).All(node=>!node.IsExpanded),"Expand all respects collapsed keyword groups in a folder-only filtered view");SetTreeExpansion(true);
            treeFilter.Text="photons";shortcuts.Process(Keys.Control|Keys.Alt|Keys.K);
            check(TreeNodes(tree.Nodes).Any(node=>node.Text=="photons")&&TreeNodes(tree.Nodes).Where(node=>node.Tag is TreeTag{Kind:"group"}).All(node=>node.IsExpanded),"Re-enabling keyword matching restores keyword results and expands their groups");
            treeFilter.Text="no tree match 470195";ApplyTreeFilter();RunSearch();
            check(tree.Nodes.Count==0&&ReferenceEquals(rows,previousRows)&&activeFolder&&FolderPath()==path&&CaptureViewState().FolderId==((TreeTag)originalRoots[0].Nodes[0].Nodes[0].Nodes[0].Tag!).Folder.Id,"No-match tree filters preserve hidden selection, results and saved view identity");
            shortcuts.Process(Keys.Control|Keys.Alt|Keys.Back);
            check(!TreeFilterActive&&treeFilter.Text.Length==0&&tree.Nodes.Cast<TreeNode>().SequenceEqual(originalRoots)&&TreeNodes(tree.Nodes).All(node=>node.IsExpanded==baseline[ExpansionKeyForTest(node)])&&Rules().SequenceEqual(previousRules),"Clearing the tree filter restores original nodes, openings and keyword selection");
            SetTreeExpansion(true);treeFilter.Text="photons";ApplyTreeFilter();SetTreeExpansion(false);ClearTreeFilter();
            check(expansionOverride==true&&expandTree.Text.StartsWith("Restore openings"),"Clearing a filtered temporary tree view restores its prior expand-all toggle state");SetTreeExpansion(true);
            treeFilter.Text="photons";ApplyTreeFilter();tree.SelectedNode=TreeNodes(tree.Nodes).Single(node=>node.Text=="photons");SetActiveFolder(true);
            check(Rules().SequenceEqual(new[]{"photons"})&&FolderPath()=="Projects > Optics","Selecting a filtered keyword applies its own original map rules and path");
            using(var bitmap=new Bitmap(Width,Height)){DrawToBitmap(bitmap,new Rectangle(0,0,Width,Height));bitmap.Save(output);}
            ShowAllContents();ClearTreeFilter();check(!activeFolder&&SelectedTag==null,"Show all contents while tree-filtered clears the hidden selection without reactivating it on restore");
            treeFilter.Text="Wireless";ApplyTreeFilter();map.Roots[0].Children.Add(new FolderNode{Title="New project"});BuildTree();
            check(!TreeFilterActive&&TreeNodes(tree.Nodes).Any(node=>node.Text=="New project")&&TreeNodes(tree.Nodes).Any(node=>node.Text=="Books"),"Rebuilding an edited map clears the navigation filter and retains the complete tree");
            check(JsonIO.Hash(FolderMap.FilePath(library.Root))==mapHashBefore,"Tree navigation filtering never writes the library map file");
            treeFilter.Text="Projects";
            check(tree.Nodes.Count==1&&tree.Nodes[0].Text=="Projects"&&tree.Nodes[0].Nodes.Count==3&&!tree.Nodes[0].IsExpanded,"A matching parent retains all children while keeping them initially collapsed");
            tree.Nodes[0].Expand();check(tree.Nodes[0].Nodes.Cast<TreeNode>().Any(node=>node.Text=="New project")&&tree.Nodes[0].Nodes.Cast<TreeNode>().All(node=>!node.IsExpanded),"Manual expansion reveals every immediate child without expanding the next generation");ClearTreeFilter();
            SetTreeExpansion(true);treeFilter.Text="Projects";
            check(expansionOverride==null&&expandTree.Text.StartsWith("Expand all")&&!tree.Nodes[0].IsExpanded,"Applying a filter resets expansion controls to describe the current filtered view");
            treeFilterKeywords.Checked=false;SetTreeExpansion(true);
            check(TreeNodes(tree.Nodes).Where(node=>node.Tag is TreeTag{Kind:"branch"}&&node.Nodes.Count>0).All(node=>node.IsExpanded)&&TreeNodes(tree.Nodes).Where(node=>node.Tag is TreeTag{Kind:"group"}).All(node=>!node.IsExpanded),"Expand all opens all retained filtered folder children while unchecked keyword groups remain closed");
            SetTreeExpansion(false);check(tree.Nodes.Cast<TreeNode>().All(node=>!node.IsExpanded)&&collapseTree.Text.StartsWith("Restore openings"),"Collapse all closes every filtered root without reopening the selected item's ancestors");
            SetTreeExpansion(false);check(tree.Nodes.Cast<TreeNode>().All(node=>!node.IsExpanded)&&expandTree.Text.StartsWith("Expand all"),"Restoring a filtered expansion toggle returns to its original collapsed match view");
            ClearTreeFilter();SetTreeExpansion(true);treeFilterKeywords.Checked=true;
            treeFilterKeywords.Checked=false;SaveViewState();
            using(var reopened=new MainForm(null))
            {
                reopened.previewMode=true;reopened.library=new Library(library.Root,library.CachePath);reopened.map=FolderMap.Load(library.Root);reopened.BuildTree();reopened.ApplyViewState(LibraryViewState.Load(library.Root));
                check(!reopened.treeFilterKeywords.Checked&&reopened.treeFilter.PlaceholderText=="Find folders","A new Tracker window restores an unchecked Include keywords preference from the library");
                reopened.treeFilterKeywords.Checked=true;reopened.SaveViewState();check(LibraryViewState.Load(library.Root).TreeFilterIncludeKeywords,"The checked Include keywords preference is saved too");
                reopened.timer.Stop();reopened.library.Dispose();reopened.library=null;
            }
            check(JsonSerializer.Deserialize<LibraryViewState>("{\"Version\":1}",JsonIO.Options)!.TreeFilterIncludeKeywords,"Older view settings without the checkbox property retain the previous checked default");
        }
        finally{map=savedMap;BuildTree();ApplyViewState(savedView);SaveViewState();mapDirty=savedDirty;}
    }
    static string ExpansionKeyForTest(TreeNode node)=>node.Tag is TreeTag tag?$"{tag.Folder.Id}|{tag.Kind}|{tag.Index}":"";
}
