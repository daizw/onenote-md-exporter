using alxnbl.OneNoteMdExporter.Infrastructure;
using Microsoft.Office.Interop.OneNote;
using Serilog;
using System;
using System.IO;
using System.Threading;
using System.Xml.Linq;

namespace alxnbl.OneNoteMdExporter.Models
{
    /// <summary>
    /// TemporaryNotebook used to temporary store XML OneNote pages at temporary section for pre-processing such as:
    /// Sections unfold, Convert OneNote tags to #hash-tags, Keep checkboxes, etc.
    /// Reference - https://github.com/idvorkin/onom/blob/master/OneNoteObjectModelTests/TemporaryNoteBookHelper.cs
    /// </summary>
    public class TemporaryNotebook : Notebook
    {
        public static new string Title { get; } = "__TempExporterNotebook__";

        private static new string OneNoteId { get; set; }

        private static new string OneNotePath { get; set; }

        private static string SectionOneNoteId { get; set; }

        /// <summary>
        /// Reset cached COM object IDs after OneNote COM server restarts (0x800706BA).
        /// </summary>
        public static void ResetSessionState()
        {
            OneNoteId = null;
            SectionOneNoteId = null;
        }

        /// <summary>
        /// Create page clone at temporary notebook
        /// Reference - https://github.com/idvorkin/onom/blob/master/OneNoteObjectModel/OneNoteApplication.cs#L160
        /// </summary>
        /// <param name="xmlPageContent">Page to clone</param>
        /// <returns>Temporary OneNote ID of cloned page</returns>
        public static string ClonePage(XElement xmlPageContent)
        {
            Log.Debug($"Start cloning page {xmlPageContent.Attribute("ID")}");

            var oneNoteApp = OneNoteApp.Instance;

            if (OneNoteId == null)
            {
                OneNotePath = Path.Combine(Path.GetTempPath(), "OneNoteMdExporter", Title);
                Directory.CreateDirectory(OneNotePath);

                // Create Temporary notebook if not exists and open at OneNote
                oneNoteApp.OpenHierarchy(OneNotePath, null, out string tempNotebookId, CreateFileType.cftNotebook);
                OneNoteId = tempNotebookId;

                // Create new Section at Temporary notebook if not exists and open at OneNote
                var sectionName = $"{DateTime.Now:yyyy-MM-dd HH-mm}.one";
                oneNoteApp.OpenHierarchy(sectionName, OneNoteId, out string tempSectionId, CreateFileType.cftSection);
                SectionOneNoteId = tempSectionId;

                Log.Debug(@$"Created temporary section: {OneNotePath}\{sectionName}");
            }

            // When cloning a page need to remove all object ID's as OneNote needs to write them out
            foreach (var xmlElement in xmlPageContent.Descendants())
            {
                xmlElement.Attribute("objectID")?.Remove();
            }

            // Create the new Page and write it to OneNote
            oneNoteApp.CreateNewPage(SectionOneNoteId, out string tempPageId);

            // Update the XML as it still points to the page to clone
            xmlPageContent.Attribute("ID").Value = tempPageId;
            // Local scratch notebooks reject read-tracking state from shared notebooks.
            xmlPageContent.Attribute("isUnread")?.Remove();

            // Replace created temp page with our page content
            oneNoteApp.UpdatePageContent(xmlPageContent.ToString(SaveOptions.DisableFormatting));

            Log.Debug($"Page successfully cloned to the temp page {tempPageId}");

            return tempPageId;
        }

        /// <summary>
        /// Delete a temporary cloned page right after Publish(pfWord) completes so the scratch
        /// .one section does not bloat across thousands of pages.
        /// </summary>
        public static void DeleteClonedPage(string tempPageId)
        {
            if (string.IsNullOrEmpty(tempPageId) || AppSettings.Debug || AppSettings.KeepOneNoteTempFiles)
                return;

            try
            {
                OneNoteApp.Instance?.DeleteHierarchy(tempPageId, DateTime.MinValue, true);
            }
            catch (Exception ex)
            {
                Log.Debug($"Failed to delete temporary cloned page {tempPageId}: {ex.Message}");
            }
        }

        /// <summary>
        /// Close temporary notebook and delete its scratch folder without UI dialogs.
        /// </summary>
        public static void CleanUp()
        {
            if (OneNoteId != null)
            {
                try
                {
                    OneNoteApp.Instance?.CloseNotebook(OneNoteId, true);
                }
                catch (Exception ex)
                {
                    Log.Debug($"Failed to close temporary notebook {OneNoteId}: {ex.Message}");
                }

                OneNoteId = null;
                SectionOneNoteId = null;
            }

            if (!string.IsNullOrEmpty(OneNotePath) && Directory.Exists(OneNotePath))
            {
                for (int attempt = 1; attempt <= 3; attempt++)
                {
                    try
                    {
                        Directory.Delete(OneNotePath, recursive: true);
                        break;
                    }
                    catch (Exception ex) when (attempt < 3)
                    {
                        Log.Debug($"Retry {attempt} deleting temporary notebook folder '{OneNotePath}': {ex.Message}");
                        Thread.Sleep(250);
                    }
                    catch (Exception ex)
                    {
                        Log.Warning($"Could not delete temporary notebook folder '{OneNotePath}': {ex.Message}");
                    }
                }
            }
        }
    }
}
