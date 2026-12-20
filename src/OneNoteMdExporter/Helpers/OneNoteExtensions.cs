using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Microsoft.Office.Interop.OneNote;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using System.Text.RegularExpressions;
using alxnbl.OneNoteMdExporter.Services;
using Serilog;
using alxnbl.OneNoteMdExporter.Services.Export;

namespace alxnbl.OneNoteMdExporter.Helpers
{
    public static class OneNoteExtensions
    {
        public static IList<Notebook> GetNotebooks(this Application oneNoteApp)
        {
            oneNoteApp.GetHierarchy(null, HierarchyScope.hsNotebooks, out string xmlStr);

            var xmlNotebooks = XDocument.Parse(xmlStr).Root;
            var ns = xmlNotebooks.Name.Namespace;

            return xmlNotebooks.Elements(ns + "Notebook").Select(element =>
            {
                return element == null ? null : new Notebook
                {
                    OneNoteId = element.Attribute("ID")?.Value,
                    Title = element.Attribute("name")?.Value,
                    OneNotePath = element.Attribute("path")?.Value,
                    CreationDate = element.GetDate("lastModifiedTime"),
                    LastModificationDate = element.GetDate("lastModifiedTime")
                };
            }).Where(element => element.Title != TemporaryNotebook.Title).ToList();
        }

        public static DateTime GetDate(this XElement element, string attributeName)
        {
            DateTime dt;
            if (DateTime.TryParse(element.Attribute(attributeName)?.Value, out var datetimeRes))
                dt = datetimeRes;
            else dt = DateTime.Now;
            return dt;
        }

        public static Section GetSection(this XElement element, Node parentNode)
        {
            var section = new Section(parentNode)
            {
                Title = element.Attribute("name")?.Value,
                OneNoteId = element.Attribute("ID")?.Value,
                OneNotePath = element.Attribute("path")?.Value,
                CreationDate = element.GetDate("lastModifiedTime"),
                LastModificationDate = element.GetDate("lastModifiedTime"),
                IsSectionGroup = element.Name.LocalName switch
                {
                    "SectionGroup" => true,
                    "Section" => false,
                    _ => throw new NotImplementedException(),
                }
            };

            //// Register section mapping with programmatic ID
            //try
            //{
            //    OneNoteApp.Instance.GetHyperlinkToObject(section.OneNoteId, null, out string sectionLink);
            //    var sectionIdMatch = Regex.Match(sectionLink, @"section-id=\{([^}]+)\}", RegexOptions.IgnoreCase);
            //    if (sectionIdMatch.Success)
            //    {
            //        var programmaticId = sectionIdMatch.Groups[1].Value;
            //        ConverterService.RegisterSectionMapping(section.OneNoteId, programmaticId, section.GetAbsolutePath(AppSettings.MdMaxFileLength), section.Title);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    Log.Warning($"Failed to generate programmatic ID for section {section.Title}: {ex.Message}");
            //}

            return section;
        }

        public static Page GetPage(this XElement element, Section parentSection)
        {
            var pageId = element.Attribute("ID")?.Value;

            _ = DateTime.TryParse(element.Attribute("dateTime").Value, out var creationDate);
            _ = DateTime.TryParse(element.Attribute("lastModifiedTime").Value, out var lastModificationDate);
            _ = int.TryParse(element.Attribute("pageLevel").Value, out var pageLevel);

            var originalTitle = element.Attribute("name").Value;
            var title = originalTitle;

            // Limit title max size, especially for notes with no title where the 1st paragraph is returned as a title
            if (title.Length > AppSettings.PageTitleMaxLength)
                title = new string(title.Take(AppSettings.PageTitleMaxLength).ToArray()) + "...";

            return new Page(parentSection)
            {
                OneNoteId = pageId,
                Title = title,
                OriginalTitle = originalTitle,
                PageLevel = pageLevel,
                CreationDate = creationDate,
                LastModificationDate = lastModificationDate
            };
        }

        private static void RegisterPageLinkMapping(Page page)
        {
            try
            {
                OneNoteApp.Instance.GetHyperlinkToObject(page.OneNoteId, null, out string pageLink);
                var pageIdMatch = Regex.Match(pageLink, @"page-id=\{([^}]+)\}", RegexOptions.IgnoreCase);
                if (pageIdMatch.Success)
                {
                    var oneNoteLinkTranslatorService = new OneNoteLinkTranslatorService();
                    var programmaticId = pageIdMatch.Groups[1].Value;
                    oneNoteLinkTranslatorService.RegisterPageMapping(page.Id, page.OneNoteId, programmaticId, page.GetPageFileAbsolutePath(AppSettings.MdMaxFileLength), page.Title);
                }
            }
            catch (Exception ex)
            {
                Log.Warning($"Failed to generate programmatic ID for page {page.Title}: {ex.Message}");
            }
        }


        /// <summary>
        /// Browse notebook tree and fill Notebook (except pages and attachments)
        /// </summary>
        /// <param name="notebook"></param>
        /// <returns></returns>
        public static void FillNodebookTree(this Application oneNoteApp, Notebook notebook)
        {
            oneNoteApp.GetHierarchy(notebook.OneNoteId, HierarchyScope.hsSections, out var xmlStr);
            var xmlSections = XDocument.Parse(xmlStr).Elements().First();

            FillNodebookSections(notebook, xmlSections);
        }


        private static void FillNodebookSections(Node node, XElement xmlNode)
        {
            List<XElement> xmlChildSections =
                xmlNode.Elements()
                    .Where(e => e.Attribute("isRecycleBin") == null && e.Attribute("isDeletedPages") == null)
                    .ToList();

            foreach (XElement xmlChildSection in xmlChildSections)
            {
                Section childSection = xmlChildSection.GetSection(node);
                node.Childs.Add(childSection);

                if (childSection.IsSectionGroup)
                {
                    // If node is not a section, continue to browse section tree
                    FillNodebookSections(childSection, xmlChildSection);
                }
            }
        }


        /// <summary>
        /// Get pages of a OneNote section and attach them in the notebook tree
        /// </summary>
        /// <param name="section"></param>
        /// <returns>List of pages</returns>
        public static IList<Page> FillSectionPages(this Application oneNoteApp, Section section)
        {
            oneNoteApp.GetHierarchy(section.OneNoteId, HierarchyScope.hsPages, out var xmlStr);
            var xmlSection = XDocument.Parse(xmlStr).Root;
            var ns = xmlSection.Name.Namespace;

            var xmlPages = xmlSection.Descendants(ns + "Page")
                .Where(e => e.Attribute("isRecycleBin") == null && e.Attribute("isDeletedPages") == null);

            var childPages = xmlPages.Select(xmlP => xmlP.GetPage(section)).ToList();
            foreach (var page in childPages)
                ResolveUnnamedPageTitle(oneNoteApp, page);

            LinkDemotedSubpages(childPages);

            foreach (Page page in childPages)
            {
                section.Childs.Add(page);
                RegisterPageLinkMapping(page);
            }

            return childPages;
        }

        /// <summary>
        /// A demoted subpage belongs to the nearest earlier page with a smaller indent.
        /// A new page closes any deeper branch that started before it, including a level-3
        /// page sitting directly under a new level-1 page.
        /// </summary>
        internal static void LinkDemotedSubpages(IList<Page> pages)
        {
            Page pageL1Cursor = null;
            Page pageL2Cursor = null;
            var position = 0;

            foreach (Page page in pages)
            {
                position++;
                page.PageSectionOrder = position;

                if (page.PageLevel <= 1)
                {
                    pageL1Cursor = page;
                    pageL2Cursor = null;
                }
                else if (page.PageLevel == 2)
                {
                    pageL2Cursor = page;
                    AttachDemotedSubpage(page, pageL1Cursor);
                }
                else
                {
                    AttachDemotedSubpage(page, pageL2Cursor ?? pageL1Cursor);
                }
            }
        }

        private static void AttachDemotedSubpage(Page page, Page parent)
        {
            if (parent != null)
                page.SetParentPage(parent);
        }

        /// <summary>
        /// OneNote hierarchy sometimes returns a placeholder title while the page XML still has the real title.
        /// </summary>
        private static void ResolveUnnamedPageTitle(Application oneNoteApp, Page page)
        {
            if (!IsPlaceholderTitle(page.OriginalTitle))
                return;

            try
            {
                oneNoteApp.GetPageContent(page.OneNoteId, out var xmlPageContentStr, PageInfo.piBasic);
                var xmlName = XDocument.Parse(xmlPageContentStr).Root?.Attribute("name")?.Value;
                if (string.IsNullOrWhiteSpace(xmlName) || xmlName == page.OriginalTitle)
                    return;

                page.OriginalTitle = xmlName;
                page.Title = xmlName.Length > AppSettings.PageTitleMaxLength
                    ? xmlName.Substring(0, AppSettings.PageTitleMaxLength) + "..."
                    : xmlName;
            }
            catch (Exception ex)
            {
                Log.Warning($"Failed to resolve page title for {page.OneNoteId}: {ex.Message}");
            }
        }

        private static bool IsPlaceholderTitle(string title)
        {
            if (string.IsNullOrWhiteSpace(title))
                return true;

            return title.Equals("未命名", StringComparison.OrdinalIgnoreCase)
                || title.Equals("Untitled", StringComparison.OrdinalIgnoreCase)
                || title.Equals("Untitled page", StringComparison.OrdinalIgnoreCase)
                || title.Equals("Sans titre", StringComparison.OrdinalIgnoreCase)
                || title.Equals("Sin título", StringComparison.OrdinalIgnoreCase)
                || title.Equals("Sin titulo", StringComparison.OrdinalIgnoreCase);
        }
    }
}
