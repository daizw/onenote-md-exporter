using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace alxnbl.OneNoteMdExporter.Services.Export
{
    public class OneNoteLinkTranslatorService
    {

        // Dictionary to store page and section mappings
        public static readonly Dictionary<string, OneNoteLinkMetadata> PageMetadata = new(StringComparer.OrdinalIgnoreCase);
        //private static readonly Dictionary<string, OneNoteLinkMetadata> SectionMetadata = new();

        public static void Reset() => PageMetadata.Clear();

        public static string ExtractProgrammaticPageId(string oneNoteHyperlink)
        {
            if (string.IsNullOrEmpty(oneNoteHyperlink))
                return null;

            var match = Regex.Match(oneNoteHyperlink, @"page-id=\{([^}]+)\}", RegexOptions.IgnoreCase);
            return match.Success ? match.Groups[1].Value : null;
        }

        /// <summary>
        /// Register a page mapping for link conversion; the key is the programmatic ID generated from OneNote
        /// </summary>
        /// <param name="pageId">OneNote page ID</param>
        /// <param name="programmaticId">Programmatic ID generated from OneNote</param>
        /// <param name="exportPath">Relative export path of the page</param>
        /// <param name="title">Page title</param>
        public void RegisterPageMapping(string nodeId, string pageId, string programmaticId, string exportPath, string title)
        {
            if (string.IsNullOrWhiteSpace(programmaticId))
                return;

            PageMetadata[programmaticId] = new OneNoteLinkMetadata
            {
                NodeId = nodeId,
                OriginalId = pageId,
                ProgrammaticId = programmaticId,
                MdFilePath = exportPath,
                Title = title
            };
        }

        ///// <summary>
        ///// Register a section mapping for link conversion; the key is the programmatic ID generated from OneNote
        ///// </summary>
        ///// <param name="sectionId">OneNote section ID</param>
        ///// <param name="programmaticId">Programmatic ID generated from OneNote</param>
        ///// <param name="exportPath">Relative export path of the section</param>
        ///// <param name="title">Section title</param>
        //public static void RegisterSectionMapping(string sectionId, string programmaticId, string exportPath, string title)
        //{
        //    SectionMetadata[programmaticId] = new OneNoteLinkMetadata
        //    {
        //        OriginalId = sectionId,
        //        ProgrammaticId = programmaticId,
        //        MdFilePath = exportPath,
        //        Title = title
        //    };
        //}



        public void initializePage(Page page, string pagePath)
        {
            string pageProgrammaticId = page.ProgrammaticId;
            try
            {
                if (string.IsNullOrEmpty(pageProgrammaticId))
                {
                    OneNoteApp.Instance.GetHyperlinkToObject(page.OneNoteId, null, out string pageLink);
                    pageProgrammaticId = ExtractProgrammaticPageId(pageLink);
                    page.ProgrammaticId = pageProgrammaticId;
                }

                RegisterPageMapping(page.Id, page.OneNoteId, pageProgrammaticId, pagePath, page.Title);
            }
            catch (Exception ex)
            {
                Log.Warning($"Failed to generate programmatic ID for page {page.Title}: {ex.Message}");
            }
        }

        /// <summary>
        /// Convert OneNote internal links to markdown references
        /// </summary>
        /// <param name="pageTxt">Markdown content</param>
        /// <returns>Updated markdown content with converted links</returns>
        public string ConvertOneNoteLinks(string pageTxt, Func<string, string, string, string> getWikilink)
            => ConvertOneNoteLinks(pageTxt, (linkText, mdFilePath, pageId, _) => getWikilink(linkText, mdFilePath, pageId));

        public string ConvertOneNoteLinks(string pageTxt, Func<string, string, string, bool, string> getWikilink)
        {
            if (string.IsNullOrEmpty(pageTxt) || AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.KeepOriginal)
            {
                return pageTxt;
            }

            // Parse [text](onenote:url) with balanced [...] and (...) so brackets in titles or parentheses in OneNote paths never truncate the URL.
            var sb = new StringBuilder(pageTxt.Length);
            int cursor = 0;

            while (cursor < pageTxt.Length)
            {
                int marker = pageTxt.IndexOf("](onenote:", cursor, StringComparison.OrdinalIgnoreCase);
                if (marker < 0)
                {
                    sb.Append(pageTxt, cursor, pageTxt.Length - cursor);
                    break;
                }

                // Walk backwards from ']' at marker to find the matching opening '[' on the same line/span.
                int openBracket = FindMatchingOpenBracket(pageTxt, marker, cursor);
                if (openBracket < 0 || (openBracket > 0 && pageTxt[openBracket - 1] == '!'))
                {
                    sb.Append(pageTxt, cursor, marker + 2 - cursor);
                    cursor = marker + 2;
                    continue;
                }

                // Walk forwards from '(' at marker + 1 to find the matching closing ')'.
                int urlStart = marker + 2; // points to 'o' in "onenote:..."
                int closeParen = FindMatchingCloseParen(pageTxt, marker + 1);
                if (closeParen < 0)
                {
                    sb.Append(pageTxt, cursor, marker + 2 - cursor);
                    cursor = marker + 2;
                    continue;
                }

                sb.Append(pageTxt, cursor, openBracket - cursor);

                var linkText = pageTxt.Substring(openBracket + 1, marker - openBracket - 1);
                var onenoteUrl = pageTxt.Substring(urlStart + "onenote:".Length, closeParen - (urlStart + "onenote:".Length));

                if (AppSettings.OneNoteLinksHandling == OneNoteLinksHandlingEnum.Remove)
                {
                    sb.Append(linkText);
                }
                else
                {
                    var programmaticId = ExtractProgrammaticPageId(onenoteUrl);
                    if (!string.IsNullOrEmpty(programmaticId) && PageMetadata.TryGetValue(programmaticId, out var pageMetadata))
                    {
                        Log.Debug($"ConvertOneNoteLinks - Found page: {pageMetadata.MdFilePath}, pageId: {programmaticId}");
                        bool inPipeTable = IsOnPipeTableRow(pageTxt, openBracket);
                        sb.Append(getWikilink(linkText, pageMetadata.MdFilePath, pageMetadata.NodeId, inPipeTable));
                    }
                    else
                    {
                        Log.Warning($"Unresolved OneNote link '{linkText}' (cross-notebook or section link flattened to text).");
                        sb.Append(linkText);
                    }
                }

                cursor = closeParen + 1;
            }

            return sb.ToString();
        }

        private static bool IsOnPipeTableRow(string s, int pos)
        {
            int lineStart = pos > 0 ? s.LastIndexOf('\n', pos - 1) + 1 : 0;
            for (int i = lineStart; i < pos; i++)
            {
                if (s[i] == ' ' || s[i] == '\t')
                    continue;
                return s[i] == '|';
            }
            return false;
        }

        private static int FindMatchingOpenBracket(string s, int closeBracketPos, int minPos)
        {
            int depth = 1;
            for (int i = closeBracketPos - 1; i >= minPos; i--)
            {
                char c = s[i];
                if (c == '\n' || c == '\r')
                    return -1;
                if (i > minPos && s[i - 1] == '\\')
                    continue;
                if (c == ']')
                    depth++;
                else if (c == '[')
                {
                    depth--;
                    if (depth == 0)
                        return i;
                }
            }
            return -1;
        }

        private static int FindMatchingCloseParen(string s, int openParenPos)
        {
            int depth = 1;
            for (int i = openParenPos + 1; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '\n' || c == '\r')
                    return -1;
                if (c == '\\' && i + 1 < s.Length)
                {
                    i++;
                    continue;
                }
                if (c == '(')
                    depth++;
                else if (c == ')')
                {
                    depth--;
                    if (depth == 0)
                        return i;
                }
            }
            return -1;
        }
    }
}
