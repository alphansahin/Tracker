namespace Tracker;

public sealed partial class MainForm
{
    readonly TextBox treeFilter=new SingleLineMetadataBox(){Dock=DockStyle.Fill,PlaceholderText="Find folders / keywords",AccessibleName="Active Folders tree filter"};
    readonly CheckBox treeFilterKeywords=new(){Text="Include keywords",Checked=true,AutoSize=true,Anchor=AnchorStyles.Left,Margin=Padding.Empty,AccessibleName="Include keywords in tree filter"};
    TreeNode[]? unfilteredRoots;
    Dictionary<TreeNode,bool>? treeFilterOpenings;
    TreeNode? filteredSelection;
    bool? treeFilterOverride;
    Dictionary<string,bool>? treeFilterOriginalOpenings;
    bool updatingTreeFilter;
    TreeNode? EffectiveTreeSelection=>TreeFilterActive?filteredSelection:tree.SelectedNode;
    bool TreeFilterActive=>unfilteredRoots!=null;
    const string TreeFilterHint="Find folders and optional keyword text as you type. Paths to matches open automatically. Matching folders keep all children, collapsed until you expand them. Esc restores the original tree. Document rules stay unchanged. Include keywords is remembered with this library. Ctrl+Alt+F focuses here.";
    void SetupTreeFilter(Panel host)
    {
        var row=new TableLayoutPanel{Name="TreeFilterBar",Dock=DockStyle.Top,Height=30,ColumnCount=3,RowCount=1,Padding=new(0,2,0,3),Margin=Padding.Empty};
        row.ColumnStyles.Add(new(SizeType.Percent,100));row.ColumnStyles.Add(new(SizeType.AutoSize));row.ColumnStyles.Add(new(SizeType.Absolute,27));
        row.RowStyles.Add(new(SizeType.Percent,100));
        var clear=new Button{Dock=DockStyle.Fill,Margin=new(2,0,0,0)};
        treeFilterKeywords.Margin=new(5,0,3,0);
        row.Controls.Add(treeFilter,0,0);row.Controls.Add(treeFilterKeywords,1,0);row.Controls.Add(clear,2,0);host.Controls.Add(tree);host.Controls.Add(row);
        shortcuts.Register(clear,"Clear tree filter",Keys.Control|Keys.Alt|Keys.Back,"Restore the full tree and its previous openings without resetting document keyword rules");clear.Text="×";
        clear.Click+=(_,_)=>ClearTreeFilter();
        shortcuts.Add(Keys.Control|Keys.Alt|Keys.F,()=>{treeFilter.Focus();treeFilter.SelectAll();});
        shortcuts.Add(Keys.Control|Keys.Alt|Keys.K,()=>treeFilterKeywords.Checked=!treeFilterKeywords.Checked);
        treeFilterKeywords.AccessibleDescription="Include keyword text when matching the tree. Unchecked matches folder names only and keeps keyword groups collapsed in filtered results. Ctrl+Alt+K toggles.";
        hints.SetToolTip(treeFilterKeywords,treeFilterKeywords.AccessibleDescription);
        treeFilterKeywords.CheckedChanged+=(_,_)=>{treeFilter.PlaceholderText=treeFilterKeywords.Checked?"Find folders / keywords":"Find folders";if(!updatingTreeFilter&&!loadingTree)ApplyTreeFilter();};
        hints.SetToolTip(treeFilter,TreeFilterHint);
        treeFilter.TextChanged+=(_,_)=>{if(!updatingTreeFilter&&!loadingTree)ApplyTreeFilter();};
        treeFilter.KeyDown+=(_,e)=>{if(e.KeyCode==Keys.Enter){e.SuppressKeyPress=true;ApplyTreeFilter();}else if(e.KeyCode==Keys.Escape){e.SuppressKeyPress=true;ClearTreeFilter();}};
    }
    static bool SameTreeTag(TreeNode node,TreeTag tag)=>node.Tag is TreeTag other&&other.Folder.Id==tag.Folder.Id&&other.Kind==tag.Kind&&(tag.Kind!="keyword"||other.Index==tag.Index);
    void RememberFilteredSelection()
    {
        if(unfilteredRoots!=null&&tree.SelectedNode?.Tag is TreeTag tag)filteredSelection=unfilteredRoots.SelectMany(root=>new[]{root}.Concat(TreeNodes(root.Nodes))).FirstOrDefault(node=>SameTreeTag(node,tag));
    }
    void ApplyTreeFilter()
    {
        string query=treeFilter.Text.Trim();if(query.Length==0){ClearTreeFilter();return;}
        var selected=EffectiveTreeSelection?.Tag as TreeTag;bool previous=loadingTree;loadingTree=true;tree.BeginUpdate();
        try
        {
            if(unfilteredRoots==null)
            {
                unfilteredRoots=tree.Nodes.Cast<TreeNode>().ToArray();treeFilterOpenings=TreeNodes(tree.Nodes).ToDictionary(node=>node,node=>node.IsExpanded);
                treeFilterOverride=expansionOverride;treeFilterOriginalOpenings=originalOpenings;
            }
            filteredSelection=selected==null?null:unfilteredRoots.SelectMany(root=>new[]{root}.Concat(TreeNodes(root.Nodes))).FirstOrDefault(node=>SameTreeTag(node,selected));
            // A new filtered view has its own temporary expand/collapse snapshot.
            // The pre-filter snapshot remains separate for Clear to restore.
            ResetExpansionOverride();
            var openPaths=new HashSet<TreeNode>();
            (TreeNode? Node,bool HasMatch) Filter(TreeNode source,bool retainChildren)
            {
                bool searchable=source.Tag is TreeTag{Kind:"branch"}||treeFilterKeywords.Checked&&source.Tag is TreeTag{Kind:"keyword"};
                bool match=searchable&&source.Text.Contains(query,StringComparison.OrdinalIgnoreCase);
                bool retain=retainChildren||match&&source.Tag is TreeTag{Kind:"branch"};
                var results=source.Nodes.Cast<TreeNode>().Select(child=>Filter(child,retain)).ToArray();
                var children=results.Where(child=>child.Node!=null).Select(child=>child.Node!).ToArray();
                bool descendantMatch=results.Any(child=>child.HasMatch);
                if(!retainChildren&&!match&&children.Length==0)return (null,false);
                var clone=new TreeNode(source.Text){Tag=source.Tag,ImageKey=source.ImageKey,SelectedImageKey=source.SelectedImageKey,ToolTipText=source.ToolTipText};clone.Nodes.AddRange(children);
                if(descendantMatch)openPaths.Add(clone);
                return (clone,match||descendantMatch);
            }
            tree.Nodes.Clear();foreach(var root in unfilteredRoots)if(Filter(root,false).Node is {} clone)tree.Nodes.Add(clone);
            foreach(var node in TreeNodes(tree.Nodes))if(openPaths.Contains(node))node.Expand();
            var visibleSelection=selected==null?null:TreeNodes(tree.Nodes).FirstOrDefault(node=>SameTreeTag(node,selected));
            // Native selection must not expand a match merely to reveal a previously
            // selected descendant. Its logical document selection stays canonical.
            while(visibleSelection!=null&&Parents(visibleSelection).Any(parent=>!parent.IsExpanded))visibleSelection=visibleSelection.Parent;
            tree.SelectedNode=visibleSelection;
            hints.SetToolTip(treeFilter,$"Live tree filter: {query} • {TreeNodes(tree.Nodes).Count():N0} visible items. Esc clears. Hidden selection and document results are retained.");
        }
        finally{tree.EndUpdate();loadingTree=previous;}
    }
    static IEnumerable<TreeNode> Parents(TreeNode node){for(var parent=node.Parent;parent!=null;parent=parent.Parent)yield return parent;}
    void ExpandFilteredTree()
    {
        if(treeFilterKeywords.Checked){tree.ExpandAll();return;}
        foreach(var node in TreeNodes(tree.Nodes).Where(node=>node.Tag is TreeTag{Kind:"branch"}))node.Expand();
        foreach(var node in TreeNodes(tree.Nodes).Where(node=>node.Tag is TreeTag{Kind:"group"}))node.Collapse();
    }
    void ClearTreeFilter()
    {
        SetTreeFilterText("");if(unfilteredRoots==null)return;
        var selected=EffectiveTreeSelection?.Tag as TreeTag;bool previous=loadingTree;loadingTree=true;tree.BeginUpdate();
        try
        {
            tree.Nodes.Clear();tree.Nodes.AddRange(unfilteredRoots);tree.CollapseAll();
            foreach(var node in TreeNodes(tree.Nodes))if(treeFilterOpenings?.GetValueOrDefault(node)==true)node.Expand();
            tree.SelectedNode=selected==null?null:TreeNodes(tree.Nodes).FirstOrDefault(node=>SameTreeTag(node,selected));
            expansionOverride=treeFilterOverride;originalOpenings=treeFilterOriginalOpenings;ResetTreeFilterState();UpdateExpansionButtons();
        }
        finally{tree.EndUpdate();loadingTree=previous;}
    }
    void SetTreeFilterText(string text){bool previous=updatingTreeFilter;updatingTreeFilter=true;try{treeFilter.Text=text;}finally{updatingTreeFilter=previous;}}
    void ResetTreeFilterState(){unfilteredRoots=null;treeFilterOpenings=null;filteredSelection=null;treeFilterOverride=null;treeFilterOriginalOpenings=null;SetTreeFilterText("");hints.SetToolTip(treeFilter,TreeFilterHint);}
}
