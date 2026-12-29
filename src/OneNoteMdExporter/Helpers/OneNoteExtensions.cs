using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Microsoft.Office.Interop.OneNote;
using System;
using System.Collections.Generic;
using System.Globalization;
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
            if (DateTime.TryParse(element.Attribute(attributeName)?.Value, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var datetimeRes))
                dt = datetimeRes;
            else dt = DateTime.UtcNow;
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

            _ = DateTime.TryParse(element.Attribute("dateTime")?.Value, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var creationDate);
            _ = DateTime.TryParse(element.Attribute("lastModifiedTime")?.Value, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var lastModificationDate);
            if (!int.TryParse(element.Attribute("pageLevel")?.Value, out var pageLevel) || pageLevel < 1)
                pageLevel = 1;

            var rawTitle = element.Attribute("name")?.Value ?? string.Empty;

            // Limit title max size, especially for notes with no title where the 1st paragraph is returned as a title
            var title = rawTitle.NormalizeTitle(AppSettings.PageTitleMaxLength);

            var page = new Page(parentSection)
            {
                OneNoteId = pageId,
                Title = title,
                PageLevel = pageLevel,
                CreationDate = creationDate,
                LastModificationDate = lastModificationDate
            };

            return page;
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

                // OneNote API incorrectly returns "^M" for "+" in section titles XML.
                childSection.Title = childSection.Title.Replace("^M", "+");

                // OneNote API incorrectly returns "^J" for "," in section titles XML.
                childSection.Title = childSection.Title.Replace("^J", ",");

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
            AttachPagesToSection(section, childPages);
            return childPages;
        }

        /// <summary>
        /// Pure hierarchy builder (COM-free): assigns PageSectionOrder and parent-subpage links
        /// while tolerating orphan indented pages and resetting L2 cursor when a new L1 page starts.
        /// </summary>
        public static void AttachPagesToSection(Section section, IList<Page> childPages)
        {
            Page pageL1Cursor = null;
            Page pageL2Cursor = null;

            int position = 0;
            foreach (Page page in childPages)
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
                    if (pageL1Cursor != null)
                        page.SetParentPage(pageL1Cursor);
                }
                else
                {
                    var parent = pageL2Cursor ?? pageL1Cursor;
                    if (parent != null)
                        page.SetParentPage(parent);
                }

                section.Childs.Add(page);
            }
        }
    }
}
