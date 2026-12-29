using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Text;
using YamlDotNet.Serialization;
using YamlDotNet.Serialization.Converters;
using YamlDotNet.Serialization.NamingConventions;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    /// <summary>
    /// Markdown exporter Service
    /// </summary>
    public class MdExportService : ExportServiceBase
    {
        protected override string ExportFormatCode { get; } = "md";

        protected override string GetResourceFolderPath(Page page)
        {
            if (AppSettings.ResourceFolderLocation == ResourceFolderLocationEnum.RootFolder)
                return Path.Combine(page.GetNotebook().ExportFolder, AppSettings.ResourceFolderName);
            else
                return Path.Combine(Path.GetDirectoryName(GetPageMdFilePath(page)), AppSettings.ResourceFolderName);
        }

        protected override string GetPageMdFilePath(Page page)
        {
            if (page.OverridePageFilePath == null)
            {
                var defaultPath = Path.Combine(page.GetNotebook().ExportFolder, page.GetPageFileRelativePath(AppSettings.MdMaxFileLength) + ".md");

                if (AppSettings.ProcessingOfPageHierarchy == PageHierarchyEnum.HierarchyAsFolderTree)
                {
                    if (page.ParentPage != null)
                        return Path.Combine(Path.ChangeExtension(GetPageMdFilePath(page.ParentPage), null).TrimEnd(' ', '.'), page.TitleWithNoInvalidChars(AppSettings.MdMaxFileLength) + ".md");
                    else
                        return defaultPath;
                }
                else if (AppSettings.ProcessingOfPageHierarchy == PageHierarchyEnum.HierarchyAsPageTitlePrefix)
                {
                    if (page.ParentPage != null)
                        return String.Concat(Path.ChangeExtension(GetPageMdFilePath(page.ParentPage), null), AppSettings.PageHierarchyFileNamePrefixSeparator, page.TitleWithNoInvalidChars(AppSettings.MdMaxFileLength) + ".md");
                    else
                        return defaultPath;
                }
                else
                    return defaultPath;
            }
            else
            {
                return page.OverridePageFilePath;
            }
        }

        protected override string GetAttachmentFilePath(Attachement attachment)
        {
            if (attachment.OverrideExportFilePath == null)
                return Path.Combine(GetResourceFolderPath(attachment.ParentPage), attachment.Id + Path.GetExtension(attachment.FriendlyFileName));
            else
                return attachment.OverrideExportFilePath;
        }

        /// <summary>
        /// Get relative path from Image's folder to attachment folder
        /// </summary>
        /// <param name="attachment"></param>
        /// <returns></returns>
        protected override string GetAttachmentMdReference(Attachement attachment)
            => Path.GetRelativePath(Path.GetDirectoryName(GetPageMdFilePath(attachment.ParentPage)), GetAttachmentFilePath(attachment)).Replace("\\", "/");

        public override NotebookExportResult ExportNotebookInTargetFormat(Notebook notebook, string sectionNameFilter = "", string pageNameFilter = "")
        {
            var result = new NotebookExportResult();

            // Get all sections and section groups, or the one specified in parameter if any
            var sections = notebook.GetSections().Where(s => string.IsNullOrEmpty(sectionNameFilter) || s.Title == sectionNameFilter).ToList();

            Log.Information(String.Format(Localizer.GetString("FoundXSections"), sections.Count));

            // Phase 1: Build complete tree and collect metadata
            Log.Information(Localizer.GetString("NotebookProcessingStartingPhase1"));
            var allPages = new List<Page>();
            
            // Export each section
            int cmptSect = 0;
            foreach (Section section in sections)
            {
                Log.Information($"- {Localizer.GetString("Section")} ({++cmptSect}/{sections.Count}) :  {section.GetPath(AppSettings.MdMaxFileLength)}\\{section.Title}");

                if (section.IsSectionGroup)
                    throw new InvalidOperationException("Cannot call ExportSection on section group with MdExport");

                // Get pages list and collect metadata
                var sectionPages = OneNoteApp.Instance.FillSectionPages(section);
                EnsureSectionPagesUniqueness(section);
                var pages = sectionPages.Where(p => string.IsNullOrEmpty(pageNameFilter) || p.Title == pageNameFilter).ToList();
                allPages.AddRange(pages);
            }

            // Register final disambiguated paths and cached/resolved ProgrammaticIds for all pages in the notebook
            var allNotebookPages = sections.SelectMany(s => s.Childs.OfType<Page>()).ToList();
            RegisterPagesForLinkTranslation(allNotebookPages);
            var activePagePaths = new HashSet<string>(
                allNotebookPages.Select(p => Path.GetFullPath(GetPageMdFilePath(p))),
                StringComparer.OrdinalIgnoreCase);

            // Phase 2: Export content and convert to markdown
            Log.Information("\n" + Localizer.GetString("NotebookProcessingStartingPhase2"));
            int cmptPage = 0;
            try
            {
                foreach (Page page in allPages)
                {
                    Log.Information($"- {Localizer.GetString("Page")} {++cmptPage}/{allPages.Count} : {page.Parent.Title} / {page.TitleWithPageLevelTabulation}");

                    if (CanSkipPage(page))
                    {
                        Log.Information($"  -> skipped (unchanged since last export)");
                        result.PagesSkipped++;
                        continue;
                    }

                    var success = ExportPage(page, out bool hadIncompleteMedia);

                    if (!success) result.PagesOnError++;

                    RecordPageExport(page, success, hadIncompleteMedia, activePagePaths);
                }
            }
            finally
            {
                FlushManifest();
            }

            if (AppSettings.IncrementalExport)
                Log.Information($"Incremental: {result.PagesSkipped} page(s) skipped, {allPages.Count - result.PagesSkipped} processed, {result.PagesOnError} error(s).");

            // Surface broken-image diagnostics collected while exporting the pages.
            result.BrokenImageCount = BrokenImagesInNotebook;
            result.MissingAttachmentCount = MissingAttachmentsInNotebook;
            if (result.BrokenImageCount > 0)
                Log.Warning($"{result.BrokenImageCount} broken image reference(s) detected across the export - the referenced files are missing on disk. Try enabling 'Download all files and images' in OneNote sync options, then re-export.");
            if (result.MissingAttachmentCount > 0)
                Log.Warning($"{result.MissingAttachmentCount} attachment(s) were not cached locally by OneNote during export. Affected pages will be retried automatically on the next --incremental run after sync completes.");

            return result;
        }

        protected override void WritePageMdFile(Page page, string pageMd)
        {
            var targetPath = GetPageMdFilePath(page);
            var tmpPath = targetPath + ".tmp";
            File.WriteAllText(tmpPath, pageMd, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            File.Move(tmpPath, targetPath, overwrite: true);
        }

        protected override void FinalizeExportPageAttachments(Page page, Attachement attachment)
        {
            return; // No markdown file generated for attachments
        }

        protected override void PrepareFolders(Page page)
        {
            var pageDirectory = Path.GetDirectoryName(GetPageMdFilePath(page));

            if (!Directory.Exists(pageDirectory))
                Directory.CreateDirectory(pageDirectory);
        }

        protected override string FinalizePageMdPostProcessing(Page page, string md)
        {
            var res = md;

            if (AppSettings.AddFrontMatterHeader)
                res = AddFrontMatterHeader(page, md);

            return res;
        }

        protected override string GetPageWikilink(Page sourcePage, string linkText, string mdFilePath, string pageId, bool inPipeTable = false)
        {
            var cleanRelNoExt = (mdFilePath ?? string.Empty).Replace('\\', '/').TrimStart('/');

            if (AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.ConvertToWikilink)
            {
                var safeAlias = (linkText ?? string.Empty).Replace("|", "\\|");
                var sep = inPipeTable ? "\\|" : "|";
                return cleanRelNoExt == linkText ?
                    $"[[{cleanRelNoExt}]]" :
                    $"[[{cleanRelNoExt}{sep}{safeAlias}]]";
            }
            else // ConvertToMarkdown
            {
                string relTargetWithExt;
                if (sourcePage?.GetNotebook() != null)
                {
                    var targetAbsPath = Path.Combine(GetNotebookFolderPath(sourcePage.GetNotebook()), cleanRelNoExt.Replace('/', Path.DirectorySeparatorChar) + ".md");
                    var sourceDir = Path.GetDirectoryName(GetPageMdFilePath(sourcePage)) ?? GetNotebookFolderPath(sourcePage.GetNotebook());
                    relTargetWithExt = Path.GetRelativePath(sourceDir, targetAbsPath).Replace('\\', '/');
                }
                else
                {
                    relTargetWithExt = cleanRelNoExt + ".md";
                }

                relTargetWithExt = relTargetWithExt
                    .Replace(" ", "%20")
                    .Replace("(", "%28")
                    .Replace(")", "%29");
                var safeText = (linkText ?? string.Empty).Replace("[", "\\[").Replace("]", "\\]");
                return $"[{safeText}]({relTargetWithExt})";
            }
        }

        public static string AddFrontMatterHeader(Page page, string pageMd)
        {
            string sectionPath = null;
            if (page.Parent is Section sec)
            {
                var notebookRootName = page.GetNotebook()?.GetPath(AppSettings.MdMaxFileLength);
                var rawSecPath = sec.GetPath(AppSettings.MdMaxFileLength).Replace('\\', '/');
                if (!string.IsNullOrEmpty(notebookRootName) && rawSecPath.StartsWith(notebookRootName + "/", StringComparison.OrdinalIgnoreCase))
                    sectionPath = rawSecPath[(notebookRootName.Length + 1)..];
                else
                    sectionPath = sec.Title;
            }

            var headerModel = new FrontMatterHeader
            {
                Title = page.Title,
                Section = sectionPath,
                Author = string.IsNullOrWhiteSpace(page.Author) ? null : page.Author,
                LastModifiedBy = string.IsNullOrWhiteSpace(page.LastModifiedBy) ? null : page.LastModifiedBy,
                Created = page.CreationDate,
                Updated = page.LastModificationDate
            };

            var serializer = new SerializerBuilder()
                .WithNamingConvention(CamelCaseNamingConvention.Instance)
                .ConfigureDefaultValuesHandling(DefaultValuesHandling.OmitNull)
                .WithTypeConverter(new DateTimeConverter(formats: AppSettings.FrontMatterDateFormat, kind: DateTimeKind.Local))
                .Build();
            var headerYaml = serializer.Serialize(headerModel);
            var nl = Environment.NewLine;

            return $"---{nl}{headerYaml}---{nl}{nl}{pageMd}";
        }

        private class FrontMatterHeader
        {
            public string Title { get; set; }
            public string Section { get; set; }
            public string Author { get; set; }
            public string LastModifiedBy { get; set; }
            public DateTime Updated { get; set; }
            public DateTime Created { get; set; }
        }
    }

}
