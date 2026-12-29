using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Microsoft.Office.Interop.OneNote;
using Serilog;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml.Linq;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    /// <summary>
    /// Base class for Export Service. 
    /// Contains all shared logic between exporter of different formats.
    /// Abstract methods needs to be implemented by each exporter
    /// </summary>
    public abstract class ExportServiceBase : IExportService
    {
        protected abstract string ExportFormatCode { get; }

        /// <summary>
        /// Incremental export manifest for the notebook currently being exported.
        /// Null when incremental export is disabled.
        /// </summary>
        protected IncrementalManifest Manifest { get; private set; }

        /// <summary>
        /// Running count of broken image references (md image whose target file is missing on disk)
        /// found across the notebook currently being exported. Reset at the start of each notebook.
        /// </summary>
        protected int BrokenImagesInNotebook { get; set; } = 0;

        protected int MissingAttachmentsInNotebook { get; set; } = 0;

        private bool _notebookRequiresScratchClone = false;

        private int _unsavedManifestUpdates = 0;

        private const int ManifestFlushInterval = 10;

        protected static string GetNotebookFolderPath(Notebook notebook)
            => Path.Combine(notebook.ExportFolder, notebook.GetNotebookPath());

        /// <summary>
        /// Return location in the export folder of an attachment file
        /// </summary>
        /// <param name="page"></param>
        /// <param name="attachId">Id of the attachment</param>
        /// <param name="oneNoteFilePath">Original file path of the file in OneNote</param>
        /// <returns></returns>
        protected abstract string GetAttachmentFilePath(Attachement attachment);

        /// <summary>
        /// Get the md reference to the attachment
        /// </summary>
        /// <param name="attachment"></param>
        /// <returns></returns>
        protected abstract string GetAttachmentMdReference(Attachement attachment);

        protected abstract string GetResourceFolderPath(Page node);

        protected abstract string GetPageMdFilePath(Page page);


        public NotebookExportResult ExportNotebook(Notebook notebook, string sectionNameFilter = "", string pageNameFilter = "")
        {
            // Reset per-notebook diagnostics before starting a new export.
            BrokenImagesInNotebook = 0;
            MissingAttachmentsInNotebook = 0;
            _notebookRequiresScratchClone = false;
            _unsavedManifestUpdates = 0;
            OneNoteLinkTranslatorService.Reset();

            var exportRoot = !string.IsNullOrWhiteSpace(AppSettings.OutputFolder)
                ? AppSettings.OutputFolder
                : Localizer.GetString("ExportFolder");

            if (AppSettings.IncrementalExport)
            {
                // Stable folder (no timestamp) so successive runs converge on the same output.
                notebook.ExportFolder = Path.Combine(exportRoot, ExportFormatCode, notebook.GetNotebookPath());

                // Do NOT wipe the export folder: incremental relies on previously-exported files
                // staying in place. Only clear the temp scratch folder.
                DirectoryHelper.ClearFolder(GetTmpFolder(notebook));

                Manifest = IncrementalManifest.LoadOrCreate(GetNotebookFolderPath(notebook), notebook.OneNoteId);
            }
            else
            {
                notebook.ExportFolder = Path.Combine(exportRoot, ExportFormatCode, $"{notebook.GetNotebookPath()}-{DateTime.Now:yyyyMMdd HH-mm}");
                CleanUpFolder(notebook);
                Manifest = null;
            }

            // Initialize hierarchy of the notebook from OneNote APIs
            try
            {
                OneNoteApp.Instance.FillNodebookTree(notebook);
            }
            catch (Exception ex)
            {
                return new NotebookExportResult
                {
                    NoteBookExportErrorCode = "ErrorDuringNotebookProcessingNbTree",
                    NoteBookExportErrorMessage = string.Format(Localizer.GetString("ErrorDuringNotebookProcessingNbTree"),
                        notebook.Title, notebook.Id, ex.Message)
                };
            }

            return ExportNotebookInTargetFormat(notebook, sectionNameFilter, pageNameFilter);
        }

        public abstract NotebookExportResult ExportNotebookInTargetFormat(Notebook notebook, string sectionNameFilter = "", string pageNameFilter = "");

        private static void CleanUpFolder(Notebook notebook)
        {
            // Cleanup Notebook export folder
            DirectoryHelper.ClearFolder(GetNotebookFolderPath(notebook));

            // Cleanup temp folder
            DirectoryHelper.ClearFolder(GetTmpFolder(notebook));
        }

        protected abstract void PrepareFolders(Page page);

        protected static string GetTmpFolder(Node node)
            => Path.Combine(Path.GetTempPath(), node.GetNotebookPath());

        protected string GetPageRelativePathInNotebook(Page page)
        {
            try
            {
                return Path.GetRelativePath(GetNotebookFolderPath(page.GetNotebook()), GetPageMdFilePath(page));
            }
            catch
            {
                return GetPageMdFilePath(page);
            }
        }

        /// <summary>
        /// Deterministically disambiguate colliding page file paths in section order during Phase 1,
        /// BEFORE incremental skip checks or cross-page link registration run.
        /// </summary>
        public void EnsureSectionPagesUniqueness(Section section)
        {
            var claimedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var pages = section.Childs.OfType<Page>().ToList();

            foreach (var p in pages)
                p.OverridePageFilePath = null;

            foreach (var page in pages)
            {
                var defaultPath = Path.GetFullPath(GetPageMdFilePath(page));
                if (claimedPaths.Add(defaultPath))
                    continue;

                int suffix = 1;
                while (true)
                {
                    var candidate = $"{Path.ChangeExtension(defaultPath, null)}-{suffix}.md";
                    if (claimedPaths.Add(candidate))
                    {
                        page.OverridePageFilePath = candidate;
                        break;
                    }
                    suffix++;
                }
            }
        }

        /// <summary>
        /// Register all notebook pages in OneNoteLinkTranslatorService using final Phase-1 paths.
        /// Reuses ProgrammaticId from IncrementalManifest when available to avoid O(N) COM IPC calls.
        /// </summary>
        protected void RegisterPagesForLinkTranslation(IEnumerable<Page> pages)
        {
            if (AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.KeepOriginal ||
                AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.Remove)
            {
                return;
            }

            var translator = new OneNoteLinkTranslatorService();
            foreach (var page in pages)
            {
                if (string.IsNullOrEmpty(page.ProgrammaticId)
                    && Manifest != null
                    && Manifest.TryGetEntry(page.OneNoteId, out var cached)
                    && !string.IsNullOrEmpty(cached.ProgrammaticId))
                {
                    page.ProgrammaticId = cached.ProgrammaticId;
                }

                var relMdPathNoExt = Path.ChangeExtension(GetPageRelativePathInNotebook(page), null);
                translator.initializePage(page, relMdPathNoExt);
            }
        }

        /// <summary>
        /// Export a Page and its attachments
        /// </summary>
        /// <param name="page"></param>
        /// <param name="retry">True if the execution is caused by a retry after an error on the page</param>
        /// <returns>True if the export finished with success</returns>
        protected bool ExportPage(Page page, bool retry = false)
            => ExportPage(page, out _, retry);

        protected bool ExportPage(Page page, out bool hadIncompleteMedia, bool retry = false)
        {
            hadIncompleteMedia = false;
            try
            {
                page.Attachements.Clear();
                page.OverrideOneNoteId = null;

                OneNoteApp.Instance.GetPageContent(page.OneNoteId, out var xmlPageContentStr, PageInfo.piBinaryDataFileType);

                var xmlPageContent = XDocument.Parse(xmlPageContentStr).Root;
                var ns = xmlPageContent.Name.Namespace;
                ExtractPageAuthors(xmlPageContent, ns, out var author, out var lastModifiedBy);
                page.Author = author;
                page.LastModifiedBy = lastModifiedBy;

                ProcessPageAttachments(ns, page, xmlPageContent, out bool missingCachedAttachments);

                if (!AppSettings.DisablePageXmlPreProcessing)
                {
                    // Make various OneNote XML fixes before page export
                    var xmlChanged = TransformPageXml(xmlPageContent);
                    if (xmlChanged || _notebookRequiresScratchClone)
                        page.OverrideOneNoteId = TemporaryNotebook.ClonePage(xmlPageContent);
                }
                else if (_notebookRequiresScratchClone)
                {
                    page.OverrideOneNoteId = TemporaryNotebook.ClonePage(xmlPageContent);
                }

                var oneNoteLinkTranslatorService = new OneNoteLinkTranslatorService();
                if (AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.ConvertToMarkdown ||
                    AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.ConvertToWikilink)
                {
                    var relMdPathNoExt = Path.ChangeExtension(GetPageRelativePathInNotebook(page), null);
                    oneNoteLinkTranslatorService.initializePage(page, relMdPathNoExt);
                }

                var docxFileTmpFile = Path.Combine(GetTmpFolder(page), page.Id + ".docx");

                if (File.Exists(docxFileTmpFile))
                    File.Delete(docxFileTmpFile);

                PrepareFolders(page);

                Log.Debug($"{page.OneNoteId}: start OneNote docx publish");
                if (page.OverrideOneNoteId != null)
                    Log.Debug($"Actually using temporary page ${page.OverrideOneNoteId}");

                // Request OneNote to export the page into a DocX file
                try
                {
                    try
                    {
                        OneNoteApp.Instance.Publish(page.OverrideOneNoteId ?? page.OneNoteId, Path.GetFullPath(docxFileTmpFile), PublishFormat.pfWord);
                    }
                    catch (COMException ex) when (page.OverrideOneNoteId == null && (ex.ErrorCode == unchecked((int)0x80042031) || ex.Message.Contains("0x80042031")))
                    {
                        // Sensitivity-labeled shared notebooks reject direct pfWord publish (hrPublishFormatUnsupportedForLabels);
                        // remember this per notebook so remaining pages clone directly without wasting a failing RPC each time.
                        _notebookRequiresScratchClone = true;
                        Log.Debug($"{page.OneNoteId}: direct docx publish hit 0x80042031; retrying via temporary scratch clone");
                        page.OverrideOneNoteId = TemporaryNotebook.ClonePage(xmlPageContent);
                        if (File.Exists(docxFileTmpFile))
                            File.Delete(docxFileTmpFile);
                        OneNoteApp.Instance.Publish(page.OverrideOneNoteId, Path.GetFullPath(docxFileTmpFile), PublishFormat.pfWord);
                    }
                }
                finally
                {
                    TemporaryNotebook.DeleteClonedPage(page.OverrideOneNoteId);
                }

                Log.Debug($"{page.OneNoteId}: success");

                if (AppSettings.Debug || AppSettings.KeepOneNoteTempFiles)
                {
                    // If debug mode enabled, copy the page docx file next to the page md file
                    var docxFilePath = Path.ChangeExtension(GetPageMdFilePath(page), "docx");
                    File.Copy(docxFileTmpFile, docxFilePath, overwrite: true);
                }

                // Convert docx file into Md using PanDoc
                var pageMd = ConverterService.ConvertDocxToMd(page, docxFileTmpFile, GetTmpFolder(page));

                if (AppSettings.Debug)
                {
                    // And write Pandoc markdown file
                    var mdPanDocFilePath = Path.ChangeExtension(GetPageMdFilePath(page), "pandoc.md");
                    File.WriteAllText(mdPanDocFilePath, pageMd);
                }

                if (File.Exists(docxFileTmpFile))
                    File.Delete(docxFileTmpFile);

                // Fail-loudly: do NOT swallow image extraction failures as fake page success (which previously
                // left %TEMP% image paths in .md and recorded Status="ok" in IncrementalManifest).
                ExtractImagesToResourceFolder(page, ref pageMd);

                // Export all file attachments and get updated page markdown including md reference to attachments
                ExportPageAttachments(page, ref pageMd);

                // Apply post processing to Page Md content
                ConverterService.PageMdPostConversion(ref pageMd);

                // Convert OneNote:// links to markdown links
                pageMd = oneNoteLinkTranslatorService.ConvertOneNoteLinks(
                    pageMd,
                    (linkText, mdFilePath, targetPageId, inPipeTable) => GetPageWikilink(page, linkText, mdFilePath, targetPageId, inPipeTable));

                // Apply post processing specific to an export format
                pageMd = FinalizePageMdPostProcessing(page, pageMd);

                WritePageMdFile(page, pageMd);

                // Fail-loudly: warn about any image whose target file is missing on disk, so silent
                // image loss (a known OneNote-sync failure mode) becomes an observable signal.
                int brokenImagesOnPage = VerifyPageImages(page, pageMd);
                hadIncompleteMedia = missingCachedAttachments || brokenImagesOnPage > 0;

                return true;
            }
            catch (Exception ex)
            {
                if (ex.Message.Contains("0x800706BE"))
                {
                    LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessingIsOneNoteRunning"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                }
                else if (ex.Message.Contains("0x800706BA")) // Server RPC not available, occurs after a crash of OneNote
                {
                    if (!retry)
                    {
                        // 1st attempt, reinit OneNote connector and make a 2nd try

                        var delayBeforeRetrySeconds = 10;
                        LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessingRetryInProgress"), page.TitleWithPageLevelTabulation, page.Id, ex.Message, delayBeforeRetrySeconds));

                        // Recreate OneNote COM component to avoid "Server RPC not available" errors
                        OneNoteApp.CleanUp();
                        TemporaryNotebook.ResetSessionState();
                        Thread.Sleep(delayBeforeRetrySeconds * 1000);
                        OneNoteApp.RenewInstance();

                        var retrySuccess = ExportPage(page, out hadIncompleteMedia, true);
                        if (retrySuccess)
                        {
                            Log.Information($"Page '{page.GetPageFileRelativePath(AppSettings.MdMaxFileLength)}': {Localizer.GetString("SuccessPageExportAfterRetry")}");
                            return true;
                        }
                        else
                            LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessing"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                    }
                    else
                    {
                        LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessing"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                    }
                }
                else
                {
                    LogError(page, ex, string.Format(Localizer.GetString("ErrorDuringPageProcessing"), page.TitleWithPageLevelTabulation, page.Id, ex.Message));
                }

                return false;
            }
        }

        protected abstract string GetPageWikilink(Page sourcePage, string linkText, string mdFilePath, string pageId, bool inPipeTable = false);

        /// <summary>
        /// Incremental: true when this page can be skipped because it is unchanged in OneNote
        /// since the last successful export and its previously generated .md file is still present.
        /// Always false when incremental export is disabled.
        /// </summary>
        protected bool CanSkipPage(Page page)
        {
            if (Manifest == null)
                return false;

            return Manifest.CanSkip(page, GetPageRelativePathInNotebook(page), GetPageMdFilePath(page));
        }

        /// <summary>
        /// Incremental: record the outcome of a page export in the manifest, remove stale previous .md
        /// when a page was renamed/moved, and checkpoint manifest periodically (plus immediately on error).
        /// </summary>
        protected void RecordPageExport(Page page, bool success, bool hadIncompleteMedia = false, HashSet<string> activePagePaths = null)
        {
            if (Manifest == null)
                return;

            var relativePath = GetPageRelativePathInNotebook(page);
            var status = !success
                ? IncrementalManifest.StatusError
                : (hadIncompleteMedia ? IncrementalManifest.StatusIncompleteMedia : IncrementalManifest.StatusOk);

            var previousRelativePath = Manifest.RecordPage(page, relativePath, status);

            if (success && !string.IsNullOrEmpty(previousRelativePath))
            {
                TryRemoveStaleMovedPageFile(page.GetNotebook(), previousRelativePath, relativePath, activePagePaths);
            }

            _unsavedManifestUpdates++;
            if (!success || _unsavedManifestUpdates >= ManifestFlushInterval)
            {
                FlushManifest();
            }
        }

        protected void FlushManifest()
        {
            if (Manifest == null)
                return;

            Manifest.Save();
            _unsavedManifestUpdates = 0;
        }

        private static void TryRemoveStaleMovedPageFile(Notebook notebook, string oldRelativePath, string newRelativePath, HashSet<string> activePagePaths)
        {
            try
            {
                var notebookRoot = Path.GetFullPath(GetNotebookFolderPath(notebook))
                    .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
                var oldFullPath = Path.GetFullPath(Path.Combine(notebookRoot, oldRelativePath));

                if (!oldFullPath.StartsWith(notebookRoot, StringComparison.OrdinalIgnoreCase))
                    return;

                if (activePagePaths != null && activePagePaths.Contains(oldFullPath))
                    return;

                if (File.Exists(oldFullPath))
                {
                    File.Delete(oldFullPath);
                    Log.Information($"Incremental: removed stale file '{oldRelativePath}' after page moved/renamed to '{newRelativePath}'.");

                    var oldDir = Path.GetDirectoryName(oldFullPath);
                    if (!string.IsNullOrEmpty(oldDir)
                        && oldDir.StartsWith(notebookRoot, StringComparison.OrdinalIgnoreCase)
                        && Directory.Exists(oldDir)
                        && !Directory.EnumerateFileSystemEntries(oldDir).Any())
                    {
                        Directory.Delete(oldDir, false);
                    }
                }
            }
            catch (Exception ex)
            {
                Log.Warning($"Incremental: could not delete stale page file '{oldRelativePath}': {ex.Message}");
            }
        }

        /// <summary>
        /// Verify that every local image referenced by the exported page markdown actually exists on
        /// disk, and WARN for each one that does not. Silent image loss is a known OneNote-sync failure
        /// mode (see the project FAQ) - this turns it into an observable signal instead of a quietly
        /// broken export. Each broken reference is logged and added to <see cref="BrokenImagesInNotebook"/>.
        /// </summary>
        /// <param name="page">The page whose markdown was just written.</param>
        /// <param name="pageMd">The final markdown content written for the page.</param>
        protected int VerifyPageImages(Page page, string pageMd)
        {
            var pageMdFilePath = GetPageMdFilePath(page);
            var exportRoot = page.GetNotebook()?.ExportFolder;
            int count = 0;
            foreach (var missingRef in FindBrokenImageReferences(pageMd, pageMdFilePath, exportRoot))
            {
                count++;
                BrokenImagesInNotebook++;
                Log.Warning($"Broken image in '{page.TitleWithNoInvalidChars(AppSettings.MdMaxFileLength)}': referenced file '{missingRef}' was not found on disk.");
            }
            return count;
        }

        /// <summary>
        /// Pure helper: enumerate the local image references in <paramref name="pageMd"/> (both the
        /// Markdown <c>![](path)</c> form and the raw HTML <c>&lt;img src="path"&gt;</c> form) whose
        /// target file does not exist on disk. Remote references (http/https/data URIs) are ignored.
        /// Resolution is done relative to the page's own md-file directory, matching what a Markdown
        /// renderer actually resolves, so the check reflects real rendering breakage. No COM dependency.
        /// </summary>
        public static IEnumerable<string> FindBrokenImageReferences(string pageMd, string pageMdFilePath, string allowedExportRoot = null)
        {
            if (string.IsNullOrEmpty(pageMd))
                yield break;

            var baseDir = Path.GetDirectoryName(Path.GetFullPath(pageMdFilePath)) ?? string.Empty;
            string normalizedExportRoot = null;
            if (!string.IsNullOrWhiteSpace(allowedExportRoot))
            {
                normalizedExportRoot = Path.GetFullPath(allowedExportRoot)
                    .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            }

            // Strip fenced code blocks and inline code spans so Markdown examples do not trigger false alarms.
            var scrubbed = Regex.Replace(pageMd, @"^([ \t]*)(`{3,}|~{3,})[^\r\n]*\r?\n[\s\S]*?\r?\n\1\2[ \t]*(?=\r?\n|$)", string.Empty, RegexOptions.Multiline);
            scrubbed = Regex.Replace(scrubbed, @"`+[^`\r\n]*`+", string.Empty);

            // ![alt](<path>) / ![alt](path)  and  <img ... src="path" | src='path' ...>
            var matches = Regex.Matches(
                scrubbed,
                @"!\[[^\]]*\]\((?:<(?<mdangle>[^>]+)>|(?<mdpath>[^)\s]+))(?:\s+""[^""]*"")?\)|<img\b[^>]*?\bsrc\s*=\s*(?:""(?<htmlpath>[^""]+)""|'(?<htmlpathsq>[^']+)')[^>]*>",
                RegexOptions.IgnoreCase);

            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (Match m in matches)
            {
                var raw = m.Groups["mdangle"].Success ? m.Groups["mdangle"].Value
                        : m.Groups["mdpath"].Success ? m.Groups["mdpath"].Value
                        : m.Groups["htmlpath"].Success ? m.Groups["htmlpath"].Value
                        : m.Groups["htmlpathsq"].Value;
                if (string.IsNullOrWhiteSpace(raw))
                    continue;

                // Skip remote, inline data, and Joplin internal (:/id) references.
                if (Regex.IsMatch(raw, @"^(?:[a-z]+:)?//", RegexOptions.IgnoreCase) ||
                    raw.StartsWith("data:", StringComparison.OrdinalIgnoreCase) ||
                    raw.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ||
                    raw.StartsWith(":/", StringComparison.Ordinal))
                    continue;

                // Strip an optional URL fragment/anchor and decode percent-encoding from the path.
                var relPath = raw.Split('#')[0];
                relPath = WebUtility.UrlDecode(relPath);
                if (string.IsNullOrWhiteSpace(relPath))
                    continue;

                string absPath = null;
                bool unparseable = false;
                try
                {
                    absPath = Path.IsPathRooted(relPath)
                        ? Path.GetFullPath(relPath)
                        : Path.GetFullPath(Path.Combine(baseDir, relPath));
                }
                catch
                {
                    // An unparseable path is, for our purposes, a broken reference.
                    unparseable = true;
                }

                if (unparseable)
                {
                    if (seen.Add(raw))
                        yield return raw;
                    continue;
                }

                bool leakedOutsideExport = normalizedExportRoot != null
                    && !absPath.StartsWith(normalizedExportRoot, StringComparison.OrdinalIgnoreCase);

                if ((!File.Exists(absPath) || leakedOutsideExport) && seen.Add(raw))
                    yield return raw;
            }
        }

        public static void ExtractPageAuthors(XElement xmlPageContent, XNamespace ns, out string author, out string lastModifiedBy)
        {
            var titleOe = xmlPageContent.Element(ns + "Title")?.Element(ns + "OE");
            author = titleOe?.Attribute("author")?.Value
                ?? xmlPageContent.Descendants(ns + "OE")
                    .Select(oe => oe.Attribute("author")?.Value)
                    .FirstOrDefault(v => !string.IsNullOrWhiteSpace(v));

            DateTime latestMod = DateTime.MinValue;
            string latestEditor = null;
            foreach (var oe in xmlPageContent.Descendants(ns + "OE"))
            {
                var editor = oe.Attribute("lastModifiedBy")?.Value;
                if (string.IsNullOrWhiteSpace(editor))
                    continue;

                if (DateTime.TryParse(oe.Attribute("lastModifiedTime")?.Value, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var dt)
                    && dt >= latestMod)
                {
                    latestMod = dt;
                    latestEditor = editor;
                }
                else if (latestEditor == null)
                {
                    latestEditor = editor;
                }
            }

            lastModifiedBy = latestEditor ?? titleOe?.Attribute("lastModifiedBy")?.Value;
        }

        /// <summary>
        /// Pre-process OneNote XML page for: Sections unfold, Convert OneNote tags to #hash-tags, Keep checkboxes, etc.
        //  To avoid any modification on OneNote original page, if page XML content was changed due pre-processing 
        //  the modified page is stored in a temporary notebook that will be used to export page in replacement to the original page
        // /!\ Copy a page in the temporary notebook is resource intensive and should be avoided when possible /!\
        /// </summary>
        /// <param name="xmlPageContent">Page to pre-process</param>
        /// <returns>True if pre-processing changed the page XML</returns>
        public static bool TransformPageXml(XElement xmlPageContent)
        {
            // Trigger on any XML tree changes so we know that this page should be cloned to temporary notebook
            var isXmlChanged = false;
            void ChangesHandler(object _, XObjectChangeEventArgs __)
            {
                isXmlChanged = true;
                xmlPageContent.Changed -= ChangesHandler;
            }
            xmlPageContent.Changed += ChangesHandler;

            var ns = xmlPageContent.Name.Namespace;

            /// Unfold page content by removing all OneNote XML attribute "collapsed" everywhere
            foreach (var xmlOutline in xmlPageContent.Descendants(ns + "OE"))
            {
                xmlOutline.Attribute("collapsed")?.Remove();
            }

           /// Keep "OneNote tag information" by adding custom tags in text content
            ConvertOnenoteTags(xmlPageContent, ns);

            /// Make indenting explicit in content by adding empty lines before text blocks
            /// NB: this has to be AFTER the ConvertOnenoteTags method, otherwise the tabs come in between the tags and the text
            if (AppSettings.IndentingStyle != IndentingStyleEnum.LeaveAsIs)
                ConvertIndentation(xmlPageContent, ns, AppSettings.IndentingStyle);

            /// Add horizontal bar before text blocks
            AddHorizontalBarBeforeTextblocks(xmlPageContent, ns);

            if (AppSettings.UseHtmlStyling) /// Keep HTML highlighting (using span elements)
            {
                // Escape HTML span elements for style attributes not handled by pandoc / not supported by markdown
                EscapeStylingSpan(xmlPageContent, ns);
            }

            xmlPageContent.Changed -= ChangesHandler;
            return isXmlChanged;
        }

        /// <summary>
        /// Escape html tag not translated in markdown by PanDoc and that should be 
        /// included in markdown output
        /// </summary>
        /// <param name="xmlPageContent"></param>
        /// <param name="ns"></param>
        private static void EscapeStylingSpan(XElement xmlPageContent, XNamespace ns)
        {
            var styleRegexSearchStr = @"\s*[a-zA-Z0-9\s\.\#;:-]*((?:color|background)[^']*)";
            var styleRegexReplaceStr = @"\s*([^']*)";

            var htmlRegex = new Regex(@"<span\s+style='" + styleRegexSearchStr + @"'>(.*?)<\/span>");
            var styleRegex = new Regex(styleRegexSearchStr);

            foreach (var xmlText in xmlPageContent.Descendants(ns + "T"))
            {
                if (xmlText.FirstNode is not XCData cdataNode)
                {
                    if (!string.IsNullOrEmpty(xmlText.Value))
                        Log.Debug($"Found T-element without CDATA-element, with Value: '{xmlText.Value}'");
                    continue;
                }
                XCData innerNode = xmlText.FirstNode as XCData;
                var styleAttribute = xmlText.Attribute("style") ?? xmlText.Parent?.Attribute("style");

                // Case 1 - Style attribute is defined in a span html tag => Escape span tag
                if (htmlRegex.IsMatch(innerNode.Value))
                {

                    var htmlRegexReplace = new Regex(@"<span\s+style='" + styleRegexReplaceStr + @"'>(.*?)<\/span>");

                    innerNode.Value = htmlRegexReplace.Replace(innerNode.Value, match =>
                    {
                        // Remove \n in style tag to prevent PanDoc to replace them by <BR /> tags
                        return $"«span style='{match.Groups[1].ToString().Replace('\n', ' ')}'»{match.Groups[2]}«/span»";
                    });
                }
                // Case 2 - Style attribute is defined in the parent html tag => Add span tag 
                else if (styleRegex.IsMatch(styleAttribute?.Value ?? ""))
                {
                    var match = styleRegex.Match(styleAttribute?.Value ?? "");
                    if (match.Success)
                    {
                        // Remove \n in style tag to prevent PanDoc to replace them by <BR /> tags
                        var newValue = $"«span style='{match.Groups[1].ToString().Replace('\n', ' ') }'»{innerNode.Value}«/span»";
                        innerNode.Value = newValue;
                    };
                }
            }
        }


        private static readonly string HorizontalBar = "---" + Environment.NewLine + Environment.NewLine;
        private static void AddHorizontalBarBeforeTextblocks(XElement xmlPageContent, XNamespace ns)
        {
            // Skip the first outline element
            foreach (var outline in xmlPageContent.Descendants(ns + "Outline").Skip(1))
            {
                var oeChildren = outline.Element(ns + "OEChildren");
                if (oeChildren == null || !oeChildren.Descendants(ns + "T").Any(t => !string.IsNullOrWhiteSpace(t.Value)))
                    continue;

                // Insert separator at the top of the Outline's OEChildren, never inside a nested Table cell.
                var emptyLineXml = new XElement(ns + "OE", new XAttribute("alignment", "left"),
                    new XElement(ns + "T", 
                    new XCData($"{HorizontalBar}")));
                oeChildren.AddFirst(emptyLineXml);
            }
        }

        const int EmSpacesPerIndent = 2;
        private static void ConvertIndentation(XElement xmlPageContent, XNamespace ns, IndentingStyleEnum indentStyle)
        {
            string defaultFontSize = getQuickStyleFontsize(xmlPageContent, ns);
            foreach (var oe in xmlPageContent.Descendants(ns + "OE"))
            {
                if (oe.Ancestors(ns + "Title").Any() || oe.Ancestors(ns + "Table").Any())
                    continue;

                int indentLevel = oe.Ancestors(ns + "OEChildren").Count() - 1;
                if (indentLevel <= 0)
                    continue;

                // If already a list, we can skip it
                if (oe.Element(ns + "List") != null)
                    continue;

                var firstTextElement = oe.Elements(ns + "T").FirstOrDefault();
                if (firstTextElement == null)
                    continue;

                switch (indentStyle)
                {
                    case IndentingStyleEnum.ConvertToEmSpaces:
                        var prefix = Repeat("&emsp;", indentLevel * EmSpacesPerIndent);
                        if (firstTextElement.FirstNode is XCData cdata)
                            cdata.Value = prefix + cdata.Value;
                        else
                            firstTextElement.ReplaceNodes(new XCData(prefix + firstTextElement.Value));
                        break;
                    case IndentingStyleEnum.ConvertToBullets:
                        var bulletList = CreateListElement(ns, indentLevel, defaultFontSize);
                        firstTextElement.AddBeforeSelf(bulletList);
                        break;
                }
            }
        }

        // Create list element with bullet:
        //      <one:List>
        //          <one:Bullet bullet = "13" fontSize = "11.0"/>
        //      </one:List>
        private static XElement CreateListElement(XNamespace ns, int indentLevel, string fontSize)
        {
            return new XElement(ns + "List",
                new XElement(ns + "Bullet",
                    new XAttribute("bullet", indentLevel.ToString()),
                    new XAttribute("fontSize", fontSize)));
        }

        public static string Repeat(string text, int n)
        {
            var textAsSpan = text.AsSpan();
            var span = new Span<char>(new char[textAsSpan.Length * n]);
            for (var i = 0; i < n; i++)
            {
                textAsSpan.CopyTo(span.Slice((int)i * textAsSpan.Length, textAsSpan.Length));
            }

            return span.ToString();
        }

        private static Dictionary<string, string[]> GetTagDefDict(XElement xmlPageContent, XNamespace ns) {
            // Get all tag definitions from the page content
            Dictionary<string, string[]> tags = [];

            foreach (var tagDef in xmlPageContent.Descendants(ns + "TagDef"))
            {
                if (!string.IsNullOrEmpty(tagDef.Attribute("symbol")?.Value) && !string.IsNullOrEmpty(tagDef.Attribute("index")?.Value))
                {
                    if(TagsDefMap.Map.TryGetValue(tagDef.Attribute("symbol")?.Value, out var value))
                    {
                        tags[tagDef.Attribute("index")?.Value] = value;
                    }
                    else
                    {
                        Log.Debug("GetTagDefDict: tag symbol " + tagDef.Attribute("symbol")?.Value + " ("+ tagDef.Attribute("name")?.Value + ") not found");
                    }

                }
            }
            return tags;
        }

        /// <summary>
        /// Convert Onenote tags to custom tags/emoticons in the text content so the tag information is conveyed to end result.
        /// In theory you could try and replace the custom tags with markdown compatible elements (e.g. for tasks), but this has too many edge cases (e.g. task in table).
        /// If you want to do this, you could use the "FinalizePageMdPostProcessing" method for this.
        /// </summary>
        /// <param name="xmlPageContent"></param>
        /// <param name="ns"></param>
        private static void ConvertOnenoteTags(XElement xmlPageContent, XNamespace ns)
        {
            var tagsDef = GetTagDefDict(xmlPageContent, ns);

            var tagsByParagraph = xmlPageContent.Descendants(ns + "Tag")
                .Where(t => t.Parent != null)
                .GroupBy(t => t.Parent);

            foreach (var group in tagsByParagraph)
            {
                var oe = group.Key;
                var textElements = oe.Elements(ns + "T").ToList();
                if (textElements.Count == 0)
                    continue;

                if (textElements[0].FirstNode is not XCData firstCdata)
                {
                    if (!string.IsNullOrEmpty(textElements[0].Value))
                        Log.Warning($"Found tag, but couldn't add custom tag. No CDATA-field found for element with content: '{textElements[0].Value}'");
                    continue;
                }

                var lastCdata = textElements[^1].FirstNode as XCData ?? firstCdata;
                var prefixParts = new List<string>();
                bool wrapHighlight = false;

                foreach (var tagElement in group)
                {
                    var tagIndex = tagElement.Attribute("index")?.Value;
                    if (string.IsNullOrEmpty(tagIndex) || !tagsDef.TryGetValue(tagIndex, out var customTagSymbols))
                        continue;

                    string customTag = customTagSymbols.Length > 1 && tagElement.Attribute("completed")?.Value == "true"
                        ? customTagSymbols[1]
                        : customTagSymbols[0];

                    if (customTag == "==")
                        wrapHighlight = true;
                    else
                        prefixParts.Add(customTag);
                }

                if (wrapHighlight)
                {
                    firstCdata.Value = "==" + firstCdata.Value;
                    lastCdata.Value = lastCdata.Value + "==";
                }

                if (prefixParts.Count > 0)
                {
                    firstCdata.Value = string.Join(" ", prefixParts) + " " + firstCdata.Value;
                }
            }
        }

        private static string getQuickStyleFontsize(XElement xmlPageContent, XNamespace ns)
        {
            return getElementAttributeValue(xmlPageContent, ns, "QuickStyleDef", "p", "fontSize", "11.0");
        }
        private static string getElementAttributeValue(XElement xmlPageContent, XNamespace ns, string elementLabel, string elementName, string attributeLabel, string defaultValue)
        {
            return xmlPageContent
                .Descendants(ns + elementLabel)
                .FirstOrDefault(e => e.Attribute("name")?.Value == elementName)
                ?.Attribute(attributeLabel)?.Value ?? defaultValue;
        }

        protected abstract string FinalizePageMdPostProcessing(Page page, string md);

        private static void LogError(Page p, Exception ex, string message)
        {
            Log.Warning($"Page '{p.GetPageFileRelativePath(AppSettings.MdMaxFileLength)}': {message}");
            Log.Debug(ex, ex.Message);
        }

        /// <summary>
        /// Final class needs to implement logic to write the md file of the page in the export folder
        /// </summary>
        /// <param name="page">The page</param>
        /// <param name="pageMd">Markdown content of the page</param>
        protected abstract void WritePageMdFile(Page page, string pageMd);


        /// <summary>
        /// Create attachment files in export folder, and update page's markdown to insert md reference that link to the attachment files
        /// </summary>
        /// <param name="page"></param>
        /// <param name="pageMdFileContent">Markdown content of the page</param>
        private void ExportPageAttachments(Page page, ref string pageMdFileContent)
        {
            foreach (Attachement attach in page.Attachements)
            {
                if (attach.Type == AttachementType.File)
                {
                    EnsureAttachmentFileIsNotUsed(page, attach);

                    var exportFilePath = GetAttachmentFilePath(attach);

                    Directory.CreateDirectory(Path.GetDirectoryName(exportFilePath));

                    // Copy attachment file into export folder (idempotent when content-addressed file already exists)
                    if (!File.Exists(exportFilePath))
                        File.Copy(attach.ActualSourceFilePath, exportFilePath, overwrite: true);

                    // Update page markdown to insert md references to attachments
                    InsertPageMdAttachmentReference(ref pageMdFileContent, attach, GetAttachmentMdReference);
                }

                FinalizeExportPageAttachments(page, attach);
            }
        }


        /// <summary>
        /// Final class needs to implement logic to write the md file of the attachment file in the export folder (if needed)
        /// </summary>
        /// <param name="page">The page</param>
        /// <param name="attachment">The attachment</param>
        protected abstract void FinalizeExportPageAttachments(Page page, Attachement attachment);


        /// <summary>
        /// Replace the tag <<FileName>> generated by OneNote by a markdown link referencing the attachment
        /// </summary>
        /// <param name="pageMdFileContent"></param>
        /// <param name="attach"></param>
        public static void InsertPageMdAttachmentReference(ref string pageMdFileContent, Attachement attach, Func<Attachement, string> getAttachMdReferenceMethod)
        {
            var attachOriginalFileName = attach.OneNotePreferredFileName ?? attach.FriendlyFileName ?? string.Empty;
            var attachMdRef = (getAttachMdReferenceMethod(attach) ?? string.Empty)
                .Replace(" ", "%20")
                .Replace("(", "%28")
                .Replace(")", "%29");
            var escapedLabel = attachOriginalFileName.Replace("[", "\\[").Replace("]", "\\]");

            bool replacedCurrent = false;
            var pageMdFileContentModified = Regex.Replace(
                pageMdFileContent,
                @"(\\<){2}(?<fileName>(?:(?!\\<\\<|\\>\\>)[^\r\n])+)(\\>){2}",
                match =>
                {
                    if (replacedCurrent)
                        return match.Value;

                    var refFileName = match.Groups["fileName"]?.Value ?? string.Empty;
                    if (refFileName.Equals(attachOriginalFileName, StringComparison.Ordinal))
                    {
                        replacedCurrent = true;
                        return $"[{escapedLabel}]({attachMdRef})";
                    }

                    return match.Value;
                });

            pageMdFileContent = pageMdFileContentModified;
        }

        private static string ComputeContentHashId(string filePath)
        {
            using var stream = File.OpenRead(filePath);
            var hash = SHA256.HashData(stream);
            return Convert.ToHexString(hash)[..32].ToLowerInvariant();
        }

        private static string ConvertMetafileToPngIfNeeded(string sourcePath)
        {
            var ext = Path.GetExtension(sourcePath);
            if (!string.Equals(ext, ".emf", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(ext, ".wmf", StringComparison.OrdinalIgnoreCase))
            {
                return sourcePath;
            }

            var pngPath = Path.ChangeExtension(sourcePath, ".png");
            if (File.Exists(pngPath))
                return pngPath;

            try
            {
                using var image = Image.FromFile(sourcePath);
                int width = Math.Max(1, image.Width);
                int height = Math.Max(1, image.Height);
                using var bitmap = new Bitmap(width, height);
                bitmap.SetResolution(
                    image.HorizontalResolution > 0 ? image.HorizontalResolution : 96f,
                    image.VerticalResolution > 0 ? image.VerticalResolution : 96f);
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.Clear(Color.White);
                    graphics.DrawImage(image, 0, 0, width, height);
                }
                bitmap.Save(pngPath, ImageFormat.Png);
                return pngPath;
            }
            catch (Exception ex)
            {
                Log.Warning($"Could not convert metafile '{Path.GetFileName(sourcePath)}' to PNG; keeping original format: {ex.Message}");
                return sourcePath;
            }
        }

        /// <summary>
        /// Replace PanDoc IMG HTML tag by markdown reference and copy image file into notebook export directory
        /// </summary>
        /// <param name="page">Section page</param>
        /// <param name="mdFileContent">Content of the MD file</param>
        /// <param name="resourceFolderPath">The path to the notebook folder where store attachments</param>
        public void ExtractImagesToResourceFolder(Page page, ref string mdFileContent)
        {
            string processImgTag(string imgTagHtml, bool outputHtmlTag)
            {
                var imgMatch = Regex.Match(
                    imgTagHtml,
                    @"\bsrc\s*=\s*(?:""(?<src>[^""]+)""|'(?<src>[^']+)')",
                    RegexOptions.IgnoreCase | RegexOptions.Singleline);
                if (!imgMatch.Success)
                    return imgTagHtml;

                var rawSrc = WebUtility.HtmlDecode(imgMatch.Groups["src"].Value)?.Trim();
                if (string.IsNullOrEmpty(rawSrc) ||
                    Regex.IsMatch(rawSrc, @"^(?:[a-z]+:)?//", RegexOptions.IgnoreCase) ||
                    rawSrc.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
                {
                    return imgTagHtml;
                }

                var panDocHtmlImgTagPath = Path.GetFullPath(rawSrc);
                if (File.Exists(panDocHtmlImgTagPath))
                {
                    panDocHtmlImgTagPath = ConvertMetafileToPngIfNeeded(panDocHtmlImgTagPath);
                }

                Attachement imgAttach = page.ImageAttachements.Where(img => PathExtensions.PathEquals(img.ActualSourceFilePath, panDocHtmlImgTagPath)).FirstOrDefault();

                // Only add a new attachment if this is the first time the image is referenced in the page
                if (imgAttach == null)
                {
                    // Add a new attachment to current page
                    imgAttach = new Attachement(page)
                    {
                        Id = File.Exists(panDocHtmlImgTagPath) ? ComputeContentHashId(panDocHtmlImgTagPath) : Guid.NewGuid().ToString("N"),
                        Type = AttachementType.Image,
                        ActualSourceFilePath = Path.GetFullPath(panDocHtmlImgTagPath),
                        OriginalUserFilePath = Path.GetFullPath(panDocHtmlImgTagPath) // Not really a user file path but a PanDoc temp file
                    };

                    page.Attachements.Add(imgAttach);

                    EnsureAttachmentFileIsNotUsed(page, imgAttach);
                }

                var attachRef = GetAttachmentMdReference(imgAttach).Replace(" ", "%20");

                // Alt text deliberately left empty: the only label available here is the
                // PanDoc/OneNote-cache file name, which is an opaque GUID (e.g. "a3f9c2e1bd...").
                // Emitting that as alt text is worse than no alt text - it shows as gibberish on a
                // broken image and is read aloud verbatim by screen readers (Least-Astonishment).
                // An empty alt yields a clean "![](path)" that renders identically and degrades gracefully.
                if (outputHtmlTag)
                    // Inside an HTML table cell GFM cannot use "![]()", so keep a raw <img>.
                    return $"<img src=\"{attachRef}\" alt=\"\" />";
                else
                    return $"![]({attachRef})";
            }

            // Precompute HTML table cell spans so multiple <img> tags inside the same <td>/<th> are ALL processed individually.
            var cellSpans = Regex.Matches(mdFileContent, @"<(?:td|th)\b[^>]*>[\s\S]*?<\/(?:td|th)>", RegexOptions.IgnoreCase)
                .Select(m => (Start: m.Index, End: m.Index + m.Length))
                .ToList();

            var pageTxtModified = Regex.Replace(
                mdFileContent,
                @"<img\b[^>]*>",
                match =>
                {
                    bool imgNestedInHtmlTable = cellSpans.Any(s => match.Index >= s.Start && match.Index < s.End);
                    return processImgTag(match.Value, imgNestedInHtmlTable);
                },
                RegexOptions.IgnoreCase | RegexOptions.Singleline);

            // Move attachments file into output resource folder and delete tmp file
            foreach (var attach in page.ImageAttachements)
            {
                if (!File.Exists(attach.ActualSourceFilePath))
                    continue;

                var attachFilePath = GetAttachmentFilePath(attach);
                Directory.CreateDirectory(Path.GetDirectoryName(attachFilePath));
                if (!File.Exists(attachFilePath))
                    File.Copy(attach.ActualSourceFilePath, attachFilePath, overwrite: true);
                File.Delete(attach.ActualSourceFilePath);
            }


            if (AppSettings.PostProcessingMdImgRef)
            {
                mdFileContent = pageTxtModified;
            }
        }

        /// <summary>
        /// Suffix the attachment file name if it conflicts with an other attachment previously attached to the notebook export
        /// </summary>
        /// <param name="page">The parent Page</param>
        /// <param name="attach">The attachment</param>
        private void EnsureAttachmentFileIsNotUsed(Page page, Attachement attach)
        {
            var notUseFileNameFound = false;
            var cmpt = 0;
            var attachmentFilePath = GetAttachmentFilePath(attach);

            while (!notUseFileNameFound)
            {
                var candidateFilePath = cmpt == 0 ? attachmentFilePath :
                    $"{Path.ChangeExtension(attachmentFilePath, null)}-{cmpt}{Path.GetExtension(attachmentFilePath)}";

                // Content-addressed attachments share the same Id when their file bytes are identical; only disambiguate distinct content.
                var attachmentFileNameAlreadyUsed = page.GetNotebook().GetAllAttachments()
                    .Any(a => a != attach && !string.Equals(a.Id, attach.Id, StringComparison.OrdinalIgnoreCase) && PathExtensions.PathEquals(GetAttachmentFilePath(a), candidateFilePath));

                if (!attachmentFileNameAlreadyUsed)
                {
                    if (cmpt > 0)
                        attach.OverrideExportFilePath = candidateFilePath;

                    notUseFileNameFound = true;
                }
                else
                    cmpt++;
            }

        }

        private void ProcessPageAttachments(XNamespace ns, Page page, XElement xmlPageContent, out bool missingCachedFiles)
        {
            missingCachedFiles = false;
            foreach (var xmlAttachment in xmlPageContent.Descendants(ns + "InsertedFile").Concat(xmlPageContent.Descendants(ns + "MediaFile")))
            {
                var cachePath = xmlAttachment.Attribute("pathCache")?.Value;
                var sourcePath = xmlAttachment.Attribute("pathSource")?.Value;
                var preferredName = xmlAttachment.Attribute("preferredName")?.Value;

                if (string.IsNullOrEmpty(cachePath) || !File.Exists(cachePath))
                {
                    missingCachedFiles = true;
                    MissingAttachmentsInNotebook++;
                    var displayName = preferredName ?? Path.GetFileName(sourcePath) ?? "(unnamed attachment)";
                    Log.Warning($"Missing attachment in '{page.TitleWithNoInvalidChars(AppSettings.MdMaxFileLength)}': OneNote local cache file for '{displayName}' is unavailable (sync incomplete).");
                    continue;
                }

                var fileAttachment = new Attachement(page)
                {
                    Id = ComputeContentHashId(cachePath),
                    ActualSourceFilePath = cachePath,
                    OriginalUserFilePath = sourcePath,
                    OneNotePreferredFileName = preferredName,
                    Type = AttachementType.File
                };

                page.Attachements.Add(fileAttachment);
            }
        }
    }
}
