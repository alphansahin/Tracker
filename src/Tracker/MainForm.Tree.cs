namespace Tracker;
public sealed partial class MainForm
{
    bool? expansionOverride;
    Dictionary<string,bool>? originalOpenings;
    static IEnumerable<TreeNode> TreeNodes(TreeNodeCollection nodes)=>nodes.Cast<TreeNode>().SelectMany(node=>new[]{node}.Concat(TreeNodes(node.Nodes)));
    static string ExpansionKey(TreeNode node)=>node.Tag is TreeTag tag?tag.Folder.Id+"|"+tag.Kind:"";
    void ResetExpansionOverride(){expansionOverride=null;originalOpenings=null;UpdateExpansionButtons();}
    void UpdateExpansionButtons()
    {
        expandTree.BackColor=expansionOverride==true?Color.LightBlue:SystemColors.Control;collapseTree.BackColor=expansionOverride==false?Color.LightBlue:SystemColors.Control;
        shortcuts.Update(expandTree,expansionOverride==true?"Restore openings":"Expand all",Keys.Control|Keys.Shift|Keys.X,expansionOverride==true?"Restore the tree openings from before Expand all":"Temporarily expand every branch and keyword group",true);
        shortcuts.Update(collapseTree,expansionOverride==false?"Restore openings":"Collapse all",Keys.Control|Keys.Shift|Keys.B,expansionOverride==false?"Restore the tree openings from before Collapse all":"Temporarily collapse the tree while retaining the selected keyword filter",true);
        const string note="Temporary tree view. Click the active button again to restore previous openings. Normal openings are kept in the saved map when Tracker closes.";
        shortcuts.SetContext(expandTree,note);shortcuts.SetContext(collapseTree,note);
    }
    void SetTreeExpansion(bool expand)
    {
        bool previous=loadingTree;var selected=tree.SelectedNode;loadingTree=true;tree.BeginUpdate();
        try
        {
            if(expansionOverride==expand&&originalOpenings!=null)
            {
                tree.CollapseAll();foreach(var node in TreeNodes(tree.Nodes))if(originalOpenings.GetValueOrDefault(ExpansionKey(node)))node.Expand();
                ResetExpansionOverride();
            }
            else
            {
                originalOpenings??=TreeNodes(tree.Nodes).Where(node=>node.Tag is TreeTag&&node.Nodes.Count>0).ToDictionary(ExpansionKey,node=>node.IsExpanded);
                expansionOverride=expand;if(expand){if(TreeFilterActive)ExpandFilteredTree();else tree.ExpandAll();}else tree.CollapseAll();UpdateExpansionButtons();
            }
            if(TreeFilterActive)while(selected!=null&&Parents(selected).Any(parent=>!parent.IsExpanded))selected=selected.Parent;
            tree.SelectedNode=selected;
        }
        finally{tree.EndUpdate();loadingTree=previous;}
    }
    void SetupTree()
    {
        tree.ShowNodeToolTips=true;
        tree.NodeMouseHover+=(_,e)=>{if(e.Node?.Tag is TreeTag tag)e.Node.ToolTipText=KeywordHint(tag);};
        tree.AfterSelect+=(_,e)=>
        {
            if(loadingTree)return;
            if(TreeFilterActive){if(e.Action is TreeViewAction.ByMouse or TreeViewAction.ByKeyboard)SetActiveFolder(true);return;}
            if(e.Action is TreeViewAction.ByMouse or TreeViewAction.ByKeyboard)SetActiveFolder(true);
            else if(activeFolder)RunSearch();
        };
        tree.AfterLabelEdit+=(_,e)=>
        {
            if(e.Label==null)return;
            if(string.IsNullOrWhiteSpace(e.Label)){e.CancelEdit=true;return;}
            if(e.Node?.Tag is not TreeTag tag)return;
            if(tag.Kind=="group"){e.CancelEdit=true;return;}
            if(tag.Kind=="keyword")tag.Folder.Keywords[tag.Index]=e.Label; else tag.Folder.Title=e.Label;
            mapDirty=true;RefreshKeywordHints();if(TreeFilterActive)BeginInvoke(new Action(()=>BuildTree()));else BeginInvoke(new Action(RunSearch));
        };
        tree.BeforeLabelEdit+=(_,e)=>{if((e.Node?.Tag as TreeTag)?.Kind=="group")e.CancelEdit=true;};
        void Expansion(TreeNode? node,bool expanded)
        {
            if(loadingTree||TreeFilterActive||expansionOverride!=null||node?.Tag is not TreeTag tag)return;
            if(tag.Kind=="branch")tag.Folder.Expanded=expanded;else if(tag.Kind=="group")tag.Folder.KeywordsExpanded=expanded;
            mapDirty=true;
        }
        tree.AfterExpand+=(_,e)=>Expansion(e.Node,true);tree.AfterCollapse+=(_,e)=>Expansion(e.Node,false);
        tree.KeyDown+=(_,e)=>
        {
            Action? action=e.KeyData switch
            {
                Keys.Control|Keys.Insert=>()=>AddBranch(false),Keys.Insert=>()=>AddBranch(true),Keys.Control|Keys.K=>AddKeyword,
                Keys.F2=>()=>tree.SelectedNode?.BeginEdit(),Keys.Delete=>DeleteNode,Keys.Control|Keys.Up=>()=>MoveNode(-1),Keys.Control|Keys.Down=>()=>MoveNode(1),
                Keys.Enter=>()=>SetActiveFolder(true),_=>null
            };
            if(action!=null){e.SuppressKeyPress=true;Attempt(action);}
        };
        tree.ItemDrag+=(_,e)=>{if(e.Item is TreeNode n&&(n.Tag as TreeTag)?.Kind!="group")tree.DoDragDrop(n,DragDropEffects.Move);};
        tree.DragOver+=(_,e)=>
        {
            var target=tree.GetNodeAt(tree.PointToClient(new(e.X,e.Y))); var source=e.Data?.GetData(typeof(TreeNode)) as TreeNode;
            e.Effect=CanDrop(source,target)?DragDropEffects.Move:DragDropEffects.None;
        };
        tree.DragDrop+=(_,e)=>Attempt(()=>
        {
            var target=tree.GetNodeAt(tree.PointToClient(new(e.X,e.Y)));var source=e.Data?.GetData(typeof(TreeNode)) as TreeNode;
            if(!CanDrop(source,target))return;var from=(TreeTag)source!.Tag!;var to=(TreeTag)target!.Tag!;
            if(from.Kind=="keyword") { string text=from.Folder.Keywords[from.Index];from.Folder.Keywords.RemoveAt(from.Index);to.Folder.Keywords.Add(text); }
            else {FindSiblings(from.Folder).Remove(from.Folder);to.Folder.Children.Add(from.Folder);}
            to.Folder.Expanded=true;mapDirty=true;BuildTree(to.Folder.Id);
        });
        var menu=new ContextMenuStrip();
        void Item(string title,Action action){menu.Items.Add(title,null,(_,_)=>Attempt(action));}
        Item("Insert root branch (Ctrl+Insert)",()=>AddBranch(false));Item("Insert subbranch (Insert)",()=>AddBranch(true));Item("Insert keyword (Ctrl+K)",AddKeyword);
        Item("Rename (F2)",()=>tree.SelectedNode?.BeginEdit());Item("Delete (Del)",DeleteNode);Item("Move up",()=>MoveNode(-1));Item("Move down",()=>MoveNode(1));Item("Save (Ctrl+S)",SaveMap);
        Item("Expand all (Ctrl+Shift+X)",()=>SetTreeExpansion(true));Item("Collapse all (Ctrl+Shift+B)",()=>SetTreeExpansion(false));
        tree.ContextMenuStrip=menu;tree.NodeMouseClick+=(_,e)=>{if(e.Button==MouseButtons.Right)tree.SelectedNode=e.Node;SetActiveFolder(true);};
    }
    bool CanDrop(TreeNode? source,TreeNode? target)
    {
        if(source?.Tag is not TreeTag from||target?.Tag is not TreeTag to||to.Kind=="keyword"||from.Kind=="group")return false;
        if(from.Kind=="keyword")return from.Folder!=to.Folder;
        return from.Folder!=to.Folder&&!Descendants(from.Folder).Contains(to.Folder);
    }
    static IEnumerable<FolderNode> Descendants(FolderNode node)=>node.Children.SelectMany(x=>new[]{x}.Concat(Descendants(x)));
    List<FolderNode> FindSiblings(FolderNode target)
    {
        if(map.Roots.Contains(target))return map.Roots;
        foreach(var root in map.Roots)foreach(var node in new[]{root}.Concat(Descendants(root)))if(node.Children.Contains(target))return node.Children;
        throw new InvalidOperationException("Branch no longer exists.");
    }
    void BuildTree(string? select=null)
    {
        var previous=CaptureViewState();bool explicitSelection=select!=null;
        ResetTreeFilterState();ResetExpansionOverride();LoadIcons();
        loadingTree=true;tree.BeginUpdate();
        try
        {
            tree.Nodes.Clear();TreeNode? selected=null;
            TreeNode Build(FolderNode node,int depth)
            {
                string icon="L"+depth;var view=new TreeNode(node.Title){Tag=new TreeTag(node),ImageKey=icon,SelectedImageKey=icon,ToolTipText=KeywordHint(new(node))};
                if(node.Id==select)selected=view;
                if(node.Keywords.Count>0)
                {
                    var group=new TreeNode("Keywords"){Tag=new TreeTag(node,"group"),ImageKey="LK",SelectedImageKey="LK",ToolTipText=KeywordHint(new(node,"group"))};view.Nodes.Add(group);
                    for(int i=0;i<node.Keywords.Count;i++)group.Nodes.Add(new TreeNode(node.Keywords[i]){Tag=new TreeTag(node,"keyword",i),ImageKey="K",SelectedImageKey="K",ToolTipText=KeywordHint(new(node,"keyword",i))});
                    if(node.KeywordsExpanded)group.Expand();
                }
                foreach(var child in node.Children)view.Nodes.Add(Build(child,depth+1));
                if(node.Expanded)view.Expand();return view;
            }
            foreach(var root in map.Roots)tree.Nodes.Add(Build(root,0));
            tree.SelectedNode=explicitSelection?selected:FindSelection(previous.FolderId,previous.NodeKind,previous.KeywordText,previous.KeywordIndex);
        }
        finally{tree.EndUpdate();loadingTree=false;}
        RunSearch();
    }
    static IEnumerable<TreeNode> WalkNodes(TreeNodeCollection nodes)=>nodes.Cast<TreeNode>().SelectMany(node=>new[]{node}.Concat(WalkNodes(node.Nodes)));
    TreeNode? FindSelection(string id,string kind,string keyword,int index)
    {
        var branch=WalkNodes(tree.Nodes).FirstOrDefault(node=>node.Tag is TreeTag tag&&tag.Kind=="branch"&&tag.Folder.Id==id);if(branch==null||kind=="branch")return branch;
        var group=branch.Nodes.Cast<TreeNode>().FirstOrDefault(node=>(node.Tag as TreeTag)?.Kind=="group");if(group==null||kind=="group")return group??branch;
        var rows=group.Nodes.Cast<TreeNode>().ToArray();return rows.FirstOrDefault(node=>node.Tag is TreeTag tag&&tag.Index==index&&node.Text==keyword)??rows.FirstOrDefault(node=>node.Text==keyword)??group;
    }
    string FolderPath()
    {
        var names=new List<string>();for(var node=EffectiveTreeSelection;node!=null;node=node.Parent)if((node.Tag as TreeTag)?.Kind=="branch")names.Add(node.Text);names.Reverse();return names.Count>0?string.Join(" > ",names):"(none selected)";
    }
    static string KeywordHint(TreeTag tag)
    {
        IEnumerable<string> rows=tag.Kind=="keyword"?[tag.Folder.Keywords.ElementAtOrDefault(tag.Index)??""]:tag.Folder.Keywords;
        string condition=KeywordRules.Describe(rows);return "Filter: "+(condition.Length>0?condition:"No keyword rows — no matches")+"\n\n"+KeywordRules.Hint;
    }
    void RefreshKeywordHints(){foreach(var node in WalkNodes(tree.Nodes))node.ToolTipText=KeywordHint((TreeTag)node.Tag!);}
    void AddBranch(bool child)
    {
        if(library==null||busy)return;
        var node=new FolderNode();var parent=(tree.SelectedNode?.Tag as TreeTag)?.Folder;
        if(child&&parent==null){MessageBox.Show(this,"Select a parent branch.");return;}
        if(child){parent!.Children.Add(node);parent.Expanded=true;}else map.Roots.Add(node);
        mapDirty=true;BuildTree(node.Id);tree.Focus();tree.SelectedNode?.BeginEdit();
    }
    void AddKeyword()
    {
        if(library==null||busy||tree.SelectedNode?.Tag is not TreeTag tag)return;
        tag.Folder.Keywords.Add("New keyword");tag.Folder.Expanded=tag.Folder.KeywordsExpanded=true;mapDirty=true;BuildTree(tag.Folder.Id);
        var group=tree.SelectedNode?.Nodes.Cast<TreeNode>().FirstOrDefault(n=>(n.Tag as TreeTag)?.Kind=="group");
        if(group!=null){tree.SelectedNode=group.LastNode;tree.Focus();tree.SelectedNode?.BeginEdit();}
    }
    void DeleteNode()
    {
        if(library==null||busy||tree.SelectedNode?.Tag is not TreeTag tag)return;
        if(MessageBox.Show(this,"Delete this tree item and its children? Documents are unaffected.","Delete tree item",MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
        if(tag.Kind=="keyword")tag.Folder.Keywords.RemoveAt(tag.Index);else if(tag.Kind=="group")tag.Folder.Keywords.Clear();else FindSiblings(tag.Folder).Remove(tag.Folder);
        mapDirty=true;BuildTree();
    }
    void MoveNode(int direction)
    {
        if(library==null||busy||tree.SelectedNode?.Tag is not TreeTag tag)return;
        if(tag.Kind=="group")return;
        if(tag.Kind=="keyword")
        {
            int next=tag.Index+direction;if(next<0||next>=tag.Folder.Keywords.Count)return;var list=tag.Folder.Keywords;(list[next],list[tag.Index])=(list[tag.Index],list[next]);
            mapDirty=true;BuildTree(tag.Folder.Id);
            var group=tree.SelectedNode?.Nodes.Cast<TreeNode>().FirstOrDefault(n=>(n.Tag as TreeTag)?.Kind=="group");
            if(group!=null)tree.SelectedNode=group.Nodes[next];return;
        }
        else
        {var list=FindSiblings(tag.Folder);int index=list.IndexOf(tag.Folder),next=index+direction;if(next<0||next>=list.Count)return;(list[next],list[index])=(list[index],list[next]);}
        mapDirty=true;BuildTree(tag.Folder.Id);
    }
    void SaveMap()
    {
        if(library==null||!mapDirty)return;
        string path=FolderMap.FilePath(library.Root);
        if(!File.Exists(path)||JsonIO.Hash(path)!=mapHash)throw new IOException("The active-folder map changed outside Tracker. Your edits are still in memory. Save a copy using the conflict dialog on close, or reload the map.");
        JsonIO.Write(path,map);mapHash=JsonIO.Hash(path);mapDirty=false;SetResultsStatus("Active Folders saved.");
    }
    bool ConfirmMapSave()
    {
        if(!mapDirty)return true;
        try{SaveMap();return true;}
        catch(Exception ex)
        {
            var answer=MessageBox.Show(this,ex.Message+"\n\nSave your tree to a separate JSON file? Choose Cancel to keep editing, or No to discard your tree edits.","Map conflict",MessageBoxButtons.YesNoCancel,MessageBoxIcon.Warning);
            if(answer==DialogResult.Cancel)return false;
            if(answer==DialogResult.Yes)
            {using var picker=new SaveFileDialog{Filter="Tracker map JSON|*.tracker-map.json",FileName="active-folders-conflict.tracker-map.json"};if(picker.ShowDialog(this)!=DialogResult.OK)return false;try{JsonIO.Write(picker.FileName,map,true);}catch(Exception failure){MessageBox.Show(this,failure.Message);return false;}}
            mapDirty=false;return true;
        }
    }
    void ReloadMap()
    {
        if(library==null||busy||!ConfirmMapSave())return;
        var next=FolderMap.Load(library.Root);map=next;mapHash=JsonIO.Hash(FolderMap.FilePath(library.Root));mapDirty=false;BuildTree();
    }
    internal void VerifyTreeKeys(Action<bool,string> check)
    {
        var original=System.Text.Json.JsonSerializer.Deserialize<FolderMap>(System.Text.Json.JsonSerializer.Serialize(map,JsonIO.Options),JsonIO.Options)!;
        void KeyPress(Keys keys)
        {
            typeof(TreeView).GetMethod("OnKeyDown",System.Reflection.BindingFlags.Instance|System.Reflection.BindingFlags.NonPublic)!.Invoke(tree,[new KeyEventArgs(keys)]);
            if(tree.SelectedNode?.IsEditing==true)tree.SelectedNode.EndEdit(false);
        }
        int count=map.Roots.Count;KeyPress(Keys.Control|Keys.Insert);check(map.Roots.Count==count+1,"Ctrl+Insert creates a root branch");
        var root=map.Roots[^1];KeyPress(Keys.Insert);check(root.Children.Count==1,"Insert creates a child branch");
        var child=root.Children[0];KeyPress(Keys.Control|Keys.K);KeyPress(Keys.Control|Keys.K);check(child.Keywords.Count==2,"Ctrl+K creates keyword rows");
        child.Keywords=["first","second"];BuildTree(child.Id);tree.SelectedNode=tree.SelectedNode!.Nodes[0].Nodes[1];
        KeyPress(Keys.Control|Keys.Up);check(child.Keywords[0]=="second"&&SelectedTag?.Kind=="keyword"&&SelectedTag.Index==0,"Ctrl+Up reorders keywords and keeps keyboard focus on the moved row");
        KeyPress(Keys.Control|Keys.Down);check(child.Keywords[1]=="second"&&SelectedTag?.Index==1,"Ctrl+Down reorders the same keyword row");
        var childView=tree.SelectedNode!.Parent!.Parent!;var rootView=childView.Parent!;
        check(!CanDrop(rootView,childView),"Dragging a branch into a descendant is rejected");
        activeFolder=false;KeyPress(Keys.Enter);check(activeFolder,"Tree Enter activates document keyword search");
        SaveMap();var saved=FolderMap.Load(library!.Root);check(saved.Roots[^1].Children[0].Keywords.SequenceEqual(child.Keywords),"Keyboard tree changes persist through JSON map reload");
        map=original;JsonIO.Write(FolderMap.FilePath(library.Root),map);mapHash=JsonIO.Hash(FolderMap.FilePath(library.Root));mapDirty=false;BuildTree();
    }
}

