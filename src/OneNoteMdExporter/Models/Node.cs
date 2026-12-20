using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace alxnbl.OneNoteMdExporter.Models
{
    public class Node(Node parent)
    {
        public string Title { get; set; }

        public Node Parent { get; internal set; } = parent;

        public List<Node> Childs { get; set; } = [];

        public string Id { get; } = Guid.NewGuid().ToString().Replace("-", string.Empty);

        public string OneNoteId { get; set; }

        public DateTime CreationDate { get; set; }

        public DateTime LastModificationDate { get; set; }

        public string OneNotePath { get; set; }

        public void ReplaceParent(Node newParentNode)
        {
            Parent.Childs.Remove(this);
            Parent = newParentNode;
            newParentNode.Childs.Add(this);
        }

        public List<Node> GetChilds()
        {
            if (Childs.Count > 0)
            {
                var res = Childs.SelectMany(n => n.GetChilds()).ToList();
                res.Add(this);
                return res;
            }
            else
                return [this];
        }

        public string GetPath(int pageTitleMaxLength)
        {
            if (Parent == null)
                return Title.ToSafeFileName(pageTitleMaxLength);
            else
                return Path.Combine(Parent.GetPath(pageTitleMaxLength), Title.ToSafeFileName(pageTitleMaxLength));
        }

        public string GetAbsolutePath(int pageTitleMaxLength) => string.Concat("\\", GetPath(pageTitleMaxLength));

        /// <summary>
        /// Section path made of OneNote titles, without the notebook name.
        /// Example: xxx\新分区 1
        /// </summary>
        public string GetTitlePath()
        {
            if (Parent == null || Parent.Parent == null)
                return Title;
            return Parent.GetTitlePath() + "\\" + Title;
        }

        public bool MatchesSectionFilter(string sectionNameFilter)
        {
            if (string.IsNullOrEmpty(sectionNameFilter))
                return true;

            var filter = sectionNameFilter.Replace('/', '\\').Trim('\\');
            if (Title == filter)
                return true;

            var path = GetTitlePath();
            return path.Equals(filter, StringComparison.OrdinalIgnoreCase)
                || path.EndsWith("\\" + filter, StringComparison.OrdinalIgnoreCase);
        }


        public int GetLevel()
        {
            if (Parent == null)
                return 0;
            else
                return Parent.GetLevel() + 1;
        }

        private Node GetNotebookRootnode()
        {
            if (Parent == null)
                return this;
            else
                return Parent.GetNotebook();
        }

        public Notebook GetNotebook()
            => GetNotebookRootnode() is Notebook notebook ? notebook : null;

        public string GetNotebookPath()
        {
            if (Parent == null)
                return Title.ToSafeFileName();
            else
                return Parent.GetNotebookPath();
        }
    }
}
