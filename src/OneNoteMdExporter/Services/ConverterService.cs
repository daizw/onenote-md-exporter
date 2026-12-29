using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using Serilog;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Web;
using System.Linq;

namespace alxnbl.OneNoteMdExporter.Services
{
    public static class ConverterService
    {
        private const int PandocTimeoutMs = 300_000;

        private static string ResolvePandocPath()
        {
            var baseDirPandoc = Path.Combine(AppContext.BaseDirectory, "pandoc", "pandoc.exe");
            if (File.Exists(baseDirPandoc))
                return baseDirPandoc;

            var cwdPandoc = Path.Combine("pandoc", "pandoc.exe");
            if (File.Exists(cwdPandoc))
                return cwdPandoc;

            return "pandoc.exe";
        }

        /// <summary>
        /// Convert DocX file into MD using PanDoc
        /// </summary>
        /// <param name="page">OneNote  page to convert</param>
        /// <param name="inputFilePath">docx file exported from OneNote page</param>
        /// <param name="tmpFolderPath">path to the folder container attachments</param>
        public static string ConvertDocxToMd(Page page, string inputFilePath, string tmpFolderPath)
        {
            var tmpDir = Path.Combine(tmpFolderPath, "pandoc");
            if (Directory.Exists(tmpDir))
                Directory.Delete(tmpDir, true);
            Directory.CreateDirectory(tmpDir);

            var pandocPath = ResolvePandocPath();

            var mdFilePath = Path.Combine(tmpDir, page.TitleWithNoInvalidChars(AppSettings.MdMaxFileLength) + ".md");
 
            var arguments = $"\"{Path.GetFullPath(inputFilePath)}\" " +
                            $"--to={AppSettings.PanDocMarkdownFormat} " +
                            $"-o \"{Path.GetFullPath(mdFilePath)}\" " +
                            $"--wrap=none " + // Mandatory to avoid random quote block to be added to markdown
                            $"--extract-media=\"{tmpDir}\"";

            var startInfo = new ProcessStartInfo
            {
                FileName = pandocPath,
                Arguments = arguments,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8
            };

            Log.Debug($"{page.Id} : Start Pandoc");

            try
            {
                using Process exeProcess = Process.Start(startInfo);
                // Drain both pipes asynchronously BEFORE WaitForExit to prevent OS pipe-buffer deadlock on noisy pages.
                var stdOutTask = exeProcess.StandardOutput.ReadToEndAsync();
                var stdErrTask = exeProcess.StandardError.ReadToEndAsync();

                if (!exeProcess.WaitForExit(PandocTimeoutMs))
                {
                    try { exeProcess.Kill(entireProcessTree: true); } catch { }
                    throw new TimeoutException($"Pandoc timed out after {PandocTimeoutMs / 1000}s while converting page '{page.Title}'.");
                }
                exeProcess.WaitForExit();

                var pandocOut = stdOutTask.GetAwaiter().GetResult();
                var pandocError = stdErrTask.GetAwaiter().GetResult();

                if (exeProcess.ExitCode == 0)
                {
                    Log.Debug($"{page.Id} : Pandoc success");

                    if (AppSettings.Debug && !string.IsNullOrEmpty(pandocOut))
                        Log.Debug($"Pandoc output: {pandocOut}");

                    File.Delete(inputFilePath);

                    var mdFileContent = File.ReadAllText(mdFilePath, Encoding.UTF8);

                    return mdFileContent;
                }
                else
                {
                    Log.Error($"{page.Id} : Pandoc error");
                    Log.Error("Pandoc error output: {0}", pandocError);

                    throw new Exception("Error during PanDoc execution");
                }
            }
            catch (System.ComponentModel.Win32Exception)
            {
                throw new Exception(@"pandoc.exe not found in \pandoc\ subfolder. Have you unzip the pandoc archive ?");
            }
        }

        /// <summary>
        /// Apply post-conversion to md file
        /// </summary>
        /// <param name="mdFileContent"></param>
        public static void PageMdPostConversion(ref string mdFileContent)
        {
            if (string.IsNullOrEmpty(mdFileContent))
                return;

            if (AppSettings.PostProcessingRemoveOneNoteHeader)
            {
                mdFileContent = RemoveOneNoteHeader(mdFileContent);
            }

            // Shield fenced code blocks (``` / ~~~) so line-break, quote, and span transforms never corrupt code snippets.
            var codeBlocks = new List<string>();
            mdFileContent = ProtectFencedCodeBlocks(mdFileContent, codeBlocks);

            if (AppSettings.DeduplicateLinebreaks)
            {
                mdFileContent = DeduplicateLinebreaks(mdFileContent);
            }

            mdFileContent = RemoveHtmlCommentBlocks(mdFileContent);

            mdFileContent = RemoveUTF8NonBreakingSpace(mdFileContent);

            if (AppSettings.PostProcessingRemoveQuotationBlocks)
            {
                mdFileContent = RemoveQuotationBlocks(mdFileContent);
            }

            if (AppSettings.MaxTwoLineBreaksInARow)
            {
                mdFileContent = MaxTwoLineBreaksInARow(mdFileContent);
            }

            if (AppSettings.UseHtmlStyling)
                mdFileContent = UnEscapeStylingSpan(mdFileContent);

            mdFileContent = InsertMdHighlight(mdFileContent);

            mdFileContent = InsertMdTodoMarks(mdFileContent);

            mdFileContent = NormalizeHtmlTableBlocks(mdFileContent);

            mdFileContent = RestoreFencedCodeBlocks(mdFileContent, codeBlocks);
        }

        private static string ProtectFencedCodeBlocks(string text, List<string> store)
        {
            return Regex.Replace(
                text,
                @"^([ \t]*)(`{3,}|~{3,})[^\r\n]*\r?\n[\s\S]*?\r?\n\1\2[ \t]*(?=\r?\n|$)",
                match =>
                {
                    var idx = store.Count;
                    store.Add(match.Value);
                    return $"\u0000CODEBLOCK_{idx}\u0000";
                },
                RegexOptions.Multiline);
        }

        private static string RestoreFencedCodeBlocks(string text, List<string> store)
        {
            if (store.Count == 0)
                return text;

            return Regex.Replace(
                text,
                "\u0000CODEBLOCK_(\\d+)\u0000",
                match =>
                {
                    var idx = int.Parse(match.Groups[1].Value);
                    return idx >= 0 && idx < store.Count ? store[idx] : match.Value;
                });
        }

        /// <summary>
        /// Ensure each raw HTML &lt;table&gt;...&lt;/table&gt; block produced by Pandoc (the fallback for
        /// complex/merged-cell tables that GFM pipe tables cannot represent) is surrounded by blank lines,
        /// so it is recognised as an HTML block by strict GFM/CommonMark renderers. Content-preserving:
        /// the table markup itself is left untouched.
        /// </summary>
        private static string NormalizeHtmlTableBlocks(string pageTxt)
        {
            var nl = Environment.NewLine;

            // Guarantee a blank line before each opening <table ...> ...
            pageTxt = Regex.Replace(
                pageTxt,
                @"(?<!\n[ \t]*\n)[ \t]*(?<tag><table\b[^>]*>)",
                nl + nl + "${tag}",
                RegexOptions.IgnoreCase);

            // ... and a blank line after each closing </table>.
            pageTxt = Regex.Replace(
                pageTxt,
                @"(?<tag></table>)[ \t]*(?!\n[ \t]*\n)",
                "${tag}" + nl + nl,
                RegexOptions.IgnoreCase);

            // Collapse any runs of 3+ newlines we may have just introduced back down to a single blank line.
            pageTxt = Regex.Replace(pageTxt, @"(\r?\n){3,}", nl + nl);

            return pageTxt;
        }

        private static string InsertMdTodoMarks(string mdFileContent)
        {
            // Collapse "- «☐» " (when an indented todo also received a bullet) into a single "- [ ] " list item.
            mdFileContent = Regex.Replace(mdFileContent, @"(?m)^([ \t]*)-\s+«☐»[ \t]*", "$1- [ ] ");
            mdFileContent = Regex.Replace(mdFileContent, @"(?m)^([ \t]*)-\s+«☑»[ \t]*", "$1- [x] ");
            return Regex.Replace(mdFileContent, @"«☐»[ \t]*", "- [ ] ")
                        .Replace("«☑» ", "- [x] ")
                        .Replace("«☑»", "- [x] ");
        }

        private static string RemoveOneNoteHeader(string pageTxt)
        {
            // Matches OneNote's 3-line DocX header (Title, Date, Time) across 24h ("14:35"), 12h ("9:05 AM"), and CJK ("上午 9:05") locales.
            return Regex.Replace(
                pageTxt,
                @"^[^\r\n]+(?:\r?\n|\r){1,2}[^\r\n]+(?:\r?\n|\r){1,2}(?:(?:上午|下午|[AaPp]\.?[Mm]\.?)[ \t]*)?\d{1,2}:\d{2}(?:[ \t]*[AaPp]\.?[Mm]\.?)?[ \t]*(?:\r?\n|\r)+",
                string.Empty);
        }

        private static string RemoveUTF8NonBreakingSpace(string pageTxt)
        {
            // Replace U+00A0 non-breaking space with normal space so adjacent words do not glue together; do NOT strip U+00C2 ('Â').
            return pageTxt.Replace('\u00A0', ' ');
        }

        private static string RemoveHtmlCommentBlocks(string pageTxt)
        {
            // Pandoc produce <!-- --> tags
            var pageTxtModified = Regex.Replace(pageTxt, @"(\n|\r|\r\n)( )*\<!--( )*--\>( )*", "");

            return pageTxtModified;
        }

        

        private static string DeduplicateLinebreaks(string pageTxt)
        {
            // PanDoc seems to produce 2 linebreaks characters for each linebreak in original DocX file
            // Replace all pair of linebreak by a single linebreak
            var pageTxtModified = Regex.Replace(pageTxt, @"(\n>?\n|\r>?\r|\r\n>?\r\n)", Environment.NewLine);

            return pageTxtModified;
        }

        private static string MaxTwoLineBreaksInARow(string pageTxt)
        {
            // Max 2 consecutive linebreaks
            var pageTxtModified = Regex.Replace(pageTxt, @"((\n[ \t]*\n+)|(\r[ \t]*\r+)|(\r\n[ \t]*(\r\n)+))",
                Environment.NewLine + Environment.NewLine, RegexOptions.Multiline);

            return pageTxtModified;
        }

        private static string RemoveQuotationBlocks(string pageTxt)
        {
            string regex = @"(\n|\r|\r\n)>(\n|\r|\r\n)";
            var pageTxtModified = Regex.Replace(pageTxt, regex, delegate (Match match)
            {
                return Environment.NewLine;
            });

            string regex2 = @"(\n|\r|\r\n)>[ ]?";
            pageTxtModified = Regex.Replace(pageTxtModified, regex2, delegate (Match match)
            {
                return Environment.NewLine;
            });


            return pageTxtModified;
        }

        /// <summary>
        /// Replace PanDoc html tags <span class="mark">text</span> by ==text== 
        /// </summary>
        /// <param name="pageTxt"></param>
        /// <returns></returns>
        private static string InsertMdHighlight(string pageTxt)
        {
            // match and replace each span block of a row
            string regex = @"\<span class=\""mark\""\>(?<text>((?!\</span\>).)*)\</span\>"; // https://stackoverflow.com/questions/406230/regular-expression-to-match-a-line-that-doesnt-contain-a-word
            var pageTxtModified = Regex.Replace(pageTxt, regex, delegate (Match match)
            {
                return "==" + (match.Groups["text"]?.Value ?? "") + "==";
            });

            return pageTxtModified;
        }

        private static string UnEscapeStylingSpan(string pageTxt)
        {
            // Unescape the highlighting span tags (after Pandoc conversion)
            string highlightRegex = @"«span\s+style='([^']*)'»([\s\S]*?)«\/span»";
            var pageTxtModified = Regex.Replace(pageTxt, highlightRegex, delegate (Match match)
            {
                return $"<span style='{match.Groups[1]}'>{match.Groups[2]}</span>";
            });

            return pageTxtModified;
        }
    }
}
