using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using alxnbl.OneNoteMdExporter.Services;
using alxnbl.OneNoteMdExporter.Services.Export;
using NUnit.Framework;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Xml.Linq;

namespace alxnbl.OneNoteMdExporter.IntTests
{
    [TestFixture]
    public class CorePipelineUnitTests
    {
        private string _tempDir;

        [SetUp]
        public void SetUp()
        {
            _tempDir = Path.Combine(Path.GetTempPath(), "OneNoteMdExporterTests_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(_tempDir);

            // Reset mutable static settings to predictable defaults before each test
            AppSettings.MdMaxFileLength = 50;
            AppSettings.PageTitleMaxLength = 200;
            AppSettings.ProcessingOfPageHierarchy = PageHierarchyEnum.HierarchyAsFolderTree;
            AppSettings.ResourceFolderLocation = ResourceFolderLocationEnum.RootFolder;
            AppSettings.ResourceFolderName = "resources";
            AppSettings.OneNoteLinksHandling = OneNoteLinksHandlingEnum.ConvertToWikilink;
            AppSettings.PostProcessingMdImgRef = true;
            AppSettings.PostProcessingRemoveQuotationBlocks = true;
            AppSettings.PostProcessingRemoveOneNoteHeader = true;
            AppSettings.DeduplicateLinebreaks = true;
            AppSettings.MaxTwoLineBreaksInARow = true;
            AppSettings.UseHtmlStyling = true;
            AppSettings.IndentingStyle = IndentingStyleEnum.ConvertToBullets;
            AppSettings.AddFrontMatterHeader = true;
            OneNoteLinkTranslatorService.Reset();
        }

        [TearDown]
        public void TearDown()
        {
            if (Directory.Exists(_tempDir))
                Directory.Delete(_tempDir, recursive: true);
        }

        [Test]
        public void SanitizeFileNameSegment_HandlesEmojiSurrogates_TrailingDots_AndReservedNames()
        {
            // Emoji "🚀" is 2 UTF-16 chars (\uD83D\uDE80) at indices 3..4; slicing at length 4 must NOT leave a lone high surrogate.
            var emojiTitle = "ABC🚀DEF";
            var truncated = emojiTitle.SanitizeFileNameSegment(4);
            Assert.That(truncated, Is.EqualTo("ABC"));
            foreach (var ch in truncated)
                Assert.That(char.IsSurrogate(ch), Is.False);

            // Trailing dots/spaces exposed AFTER truncation must be stripped.
            Assert.That("12345.   extra".SanitizeFileNameSegment(6), Is.EqualTo("12345"));
            Assert.That("...".SanitizeFileNameSegment(50, "Untitled"), Is.EqualTo("Untitled"));
            Assert.That("   ".SanitizeFileNameSegment(50, "Untitled"), Is.EqualTo("Untitled"));

            // Windows reserved device names must be suffixed.
            Assert.That("AUX".SanitizeFileNameSegment(50), Is.EqualTo("AUX_"));
            Assert.That("com1".SanitizeFileNameSegment(50), Is.EqualTo("com1_"));

            // Long notebook title (> 50 chars) produces identical path in GetNotebookPath() and GetPath(MdMaxFileLength).
            var nb = new Notebook { Title = new string('N', 75) + "..." };
            Assert.That(nb.GetNotebookPath(), Is.EqualTo(nb.GetPath(AppSettings.MdMaxFileLength)));
        }

        [Test]
        public void AttachPagesToSection_ResetsL2Cursor_AndToleratesOrphanIndentedPages()
        {
            var nb = new Notebook { Title = "Team" };
            var section = new Section(nb) { Title = "Architecture" };

            var orphanL2 = new Page(section) { Title = "Orphan L2", PageLevel = 2 };
            var pA = new Page(section) { Title = "Page A", PageLevel = 1 };
            var pA1 = new Page(section) { Title = "Page A.1", PageLevel = 2 };
            var pB = new Page(section) { Title = "Page B", PageLevel = 1 };
            var pBDirectL3 = new Page(section) { Title = "Page B.sub3", PageLevel = 3 };

            Assert.DoesNotThrow(() =>
                OneNoteExtensions.AttachPagesToSection(section, new List<Page> { orphanL2, pA, pA1, pB, pBDirectL3 }));

            Assert.That(orphanL2.ParentPage, Is.Null);
            Assert.That(pA1.ParentPage, Is.SameAs(pA));
            // Crucial regression check: pBDirectL3 must attach to pB, NOT stale pA1!
            Assert.That(pBDirectL3.ParentPage, Is.SameAs(pB));
        }

        [Test]
        public void IncrementalState_DisambiguatesDuplicatesDeterministically_AndCleansRenamedPage()
        {
            var exporter = new TestableMdExportService();
            var nb = new Notebook { Title = "TeamNotebook", OneNoteId = "{NB-1}" };
            nb.ExportFolder = Path.Combine(_tempDir, "Exports", "md", nb.GetNotebookPath());
            var notebookRoot = Path.Combine(nb.ExportFolder, nb.GetNotebookPath());
            Directory.CreateDirectory(notebookRoot);

            var section = new Section(nb) { Title = "Weekly" };
            nb.Childs.Add(section);

            var t1 = new DateTime(2026, 12, 28, 10, 0, 0, DateTimeKind.Utc);
            var p1 = new Page(section) { OneNoteId = "{P-1}", Title = "Sync", PageLevel = 1, LastModificationDate = t1 };
            var p2 = new Page(section) { OneNoteId = "{P-2}", Title = "Sync", PageLevel = 1, LastModificationDate = t1 };
            OneNoteExtensions.AttachPagesToSection(section, new List<Page> { p1, p2 });

            // Phase 1 uniqueness must assign Sync.md to p1 and Sync-1.md to p2 (natural order).
            exporter.EnsureSectionPagesUniqueness(section);
            var path1 = exporter.ResolvePageMdPath(p1);
            var path2 = exporter.ResolvePageMdPath(p2);
            Assert.That(Path.GetFileName(path1), Is.EqualTo("Sync.md"));
            Assert.That(Path.GetFileName(path2), Is.EqualTo("Sync-1.md"));

            Directory.CreateDirectory(Path.GetDirectoryName(path1));
            File.WriteAllText(path1, "page1-original");
            File.WriteAllText(path2, "page2-original");

            var manifest = IncrementalManifest.LoadOrCreate(notebookRoot, nb.OneNoteId);
            p1.ProgrammaticId = "guid-1";
            p2.ProgrammaticId = "guid-2";
            manifest.RecordPage(p1, Path.GetRelativePath(notebookRoot, path1), IncrementalManifest.StatusOk);
            manifest.RecordPage(p2, Path.GetRelativePath(notebookRoot, path2), IncrementalManifest.StatusOk);
            manifest.Save();

            // Reload manifest and simulate Run 2 where p1 is unchanged (even if timestamp loaded as Local) and p2 is edited.
            var reloaded = IncrementalManifest.LoadOrCreate(notebookRoot, nb.OneNoteId);
            p1.LastModificationDate = t1.ToLocalTime();
            p2.LastModificationDate = t1.AddMinutes(5);

            Assert.That(reloaded.CanSkip(p1, Path.GetRelativePath(notebookRoot, path1), path1), Is.True);
            Assert.That(reloaded.CanSkip(p2, Path.GetRelativePath(notebookRoot, path2), path2), Is.False);

            // Simulate p1 renamed in OneNote ("Sync" -> "Sync Renamed") WITHOUT timestamp bump: CanSkip MUST return false!
            p1.Title = "Sync Renamed";
            exporter.EnsureSectionPagesUniqueness(section);
            var renamedPath1 = exporter.ResolvePageMdPath(p1);
            var renamedRel1 = Path.GetRelativePath(notebookRoot, renamedPath1);
            Assert.That(reloaded.CanSkip(p1, renamedRel1, renamedPath1), Is.False);

            File.WriteAllText(renamedPath1, "page1-renamed");
            var prevRel = reloaded.RecordPage(p1, renamedRel1, IncrementalManifest.StatusOk);
            Assert.That(prevRel, Is.EqualTo(@"Weekly\Sync.md").IgnoreCase);

            // Incomplete media pages MUST NOT be skipped on subsequent incremental runs.
            reloaded.RecordPage(p2, Path.GetRelativePath(notebookRoot, path2), IncrementalManifest.StatusIncompleteMedia);
            Assert.That(reloaded.CanSkip(p2, Path.GetRelativePath(notebookRoot, path2), path2), Is.False);
        }

        [Test]
        public void TransformPageXml_ProtectsTableCellsFromSeparator_FixesParagraphIndentation_AndTags()
        {
            XNamespace ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";
            var xml = XElement.Parse($@"
<one:Page xmlns:one=""{ns}"">
  <one:TagDef index=""0"" symbol=""3"" name=""To Do"" />
  <one:TagDef index=""1"" symbol=""0"" name=""Highlight"" />
  <one:Title>
    <one:OE author=""Alice"" lastModifiedBy=""Alice""><one:T><![CDATA[Sprint Plan]]></one:T></one:OE>
  </one:Title>
  <one:Outline>
    <one:OEChildren>
      <one:OE lastModifiedBy=""Bob"" lastModifiedTime=""2026-12-29T08:00:00Z"">
        <one:T><![CDATA[First outline]]></one:T>
      </one:OE>
      <one:OE>
        <one:OEChildren>
          <one:OE>
            <one:Tag index=""0"" completed=""false"" />
            <one:Tag index=""1"" />
            <one:T><![CDATA[Bold part ]]></one:T>
            <one:T><![CDATA[and rest]]></one:T>
          </one:OE>
        </one:OEChildren>
      </one:OE>
    </one:OEChildren>
  </one:Outline>
  <one:Outline>
    <one:OEChildren>
      <one:OE>
        <one:Table>
          <one:Row>
            <one:Cell>
              <one:OEChildren>
                <one:OE><one:T><![CDATA[Cell 0,0]]></one:T></one:OE>
              </one:OEChildren>
            </one:Cell>
          </one:Row>
        </one:Table>
      </one:OE>
    </one:OEChildren>
  </one:Outline>
</one:Page>");

            ExportServiceBase.ExtractPageAuthors(xml, ns, out var author, out var lastModifiedBy);
            Assert.That(author, Is.EqualTo("Alice"));
            Assert.That(lastModifiedBy, Is.EqualTo("Bob"));

            bool changed = ExportServiceBase.TransformPageXml(xml);
            Assert.That(changed, Is.True);

            // 1. Horizontal bar in 2nd Outline must sit BEFORE the Table OE, NOT inside <one:Cell>!
            var secondOutlineChildren = xml.Elements(ns + "Outline").ElementAt(1).Element(ns + "OEChildren");
            Assert.That(secondOutlineChildren.Elements(ns + "OE").First().Value, Does.Contain("---"));
            var cellText = secondOutlineChildren.Descendants(ns + "Cell").First().Value;
            Assert.That(cellText, Is.EqualTo("Cell 0,0"));

            // 2. Indented multi-<one:T> paragraph gets exactly ONE <one:List> before first <one:T>, and highlight closes at last <one:T> without &nbsp; split.
            var indentedOe = xml.Elements(ns + "Outline").First().Descendants(ns + "OE").Last();
            Assert.That(indentedOe.Elements(ns + "List").Count(), Is.EqualTo(1));
            Assert.That(indentedOe.Elements().First().Name.LocalName, Is.EqualTo("Tag"));
            var tValues = indentedOe.Elements(ns + "T").Select(t => t.Value).ToList();
            Assert.That(string.Concat(tValues), Is.EqualTo("«☐» ==Bold part and rest=="));
        }

        [Test]
        public void PageMdPostConversion_ShieldsFencedCodeBlocks_Handles12HourHeaders_CjkSpans_AndNbsp()
        {
            var input = string.Join("\r\n", new[]
            {
                "Architecture Review",
                "Monday, December 28, 2026",
                "10:30 AM",
                "",
                "First\u00A0sentence with Â character and «span style='font-family:\"微软雅黑\";color:#ff0000;font-size:110%'»styled\r\ntext«/span».",
                "",
                "- «☐» Ship incremental fix",
                "",
                "```powershell",
                "> git status",
                "",
                "",
                "<table><tr><td>literal code</td></tr></table>",
                "```",
                "Lead-in<table><tr><td colspan=\"2\">merged</td></tr></table>Trailing"
            });

            ConverterService.PageMdPostConversion(ref input);

            // 12-hour "10:30 AM" header completely removed (no dangling "AM" glued to "First")
            Assert.That(input, Does.StartWith("First sentence with Â character"));
            // Styled span with CJK font, quotes, %, and newline cleanly unescaped
            Assert.That(input, Does.Contain("<span style='font-family:\"微软雅黑\";color:#ff0000;font-size:110%'>styled\r\ntext</span>"));
            Assert.That(input, Does.Not.Contain("«span"));
            // Indented bullet + todo collapsed into single GFM task item
            Assert.That(input, Does.Contain("- [ ] Ship incremental fix"));
            Assert.That(input, Does.Not.Contain("- - [ ]"));
            // Code block preserved verbatim (including "> git status", double blank line, and unexpanded <table>)
            Assert.That(input, Does.Contain("```powershell\r\n> git status\r\n\r\n\r\n<table><tr><td>literal code</td></tr></table>\r\n```"));
            // Outside code block, HTML table got blank-line separation
            Assert.That(input, Does.Contain("Lead-in\r\n\r\n<table><tr><td colspan=\"2\">merged</td></tr></table>\r\n\r\nTrailing"));
        }

        [Test]
        public void MediaAndLinks_ExtractsMultipleImagesInCell_ConvertsEmfToPng_HandlesSameLineAttachments_AndLinks()
        {
            var exporter = new TestableMdExportService();
            var nb = new Notebook { Title = "TeamWiki", OneNoteId = "{NB-1}" };
            nb.ExportFolder = Path.Combine(_tempDir, "Exports", "md", nb.GetNotebookPath());
            var notebookRoot = Path.Combine(nb.ExportFolder, nb.GetNotebookPath());

            var sec1 = new Section(nb) { Title = "Specs" };
            var sec2 = new Section(nb) { Title = "Meetings" };
            nb.Childs.Add(sec1);
            nb.Childs.Add(sec2);

            var parentPage = new Page(sec1) { OneNoteId = "{P-PARENT}", Title = "RFC (2026)", PageLevel = 1 };
            var childPage = new Page(sec1) { OneNoteId = "{P-CHILD}", Title = "Auth [v2]", PageLevel = 2, ProgrammaticId = "GUID-CHILD" };
            OneNoteExtensions.AttachPagesToSection(sec1, new List<Page> { parentPage, childPage });

            var sourcePage = new Page(sec2) { OneNoteId = "{P-SRC}", Title = "Weekly Sync", PageLevel = 1, ProgrammaticId = "GUID-SRC" };
            OneNoteExtensions.AttachPagesToSection(sec2, new List<Page> { sourcePage });

            exporter.EnsureSectionPagesUniqueness(sec1);
            exporter.EnsureSectionPagesUniqueness(sec2);
            exporter.RegisterNotebookLinks(new[] { parentPage, childPage, sourcePage });

            // Create 2 temporary images: 1 PNG and 1 real Windows EMF metafile
            var workTmp = Path.Combine(_tempDir, "pandoc_media");
            Directory.CreateDirectory(workTmp);
            var pngTmp = Path.Combine(workTmp, "img1.png");
            using (var bmp = new Bitmap(8, 8))
            {
                bmp.SetPixel(0, 0, Color.Blue);
                bmp.Save(pngTmp, ImageFormat.Png);
            }

            var emfTmp = Path.Combine(workTmp, "diagram.emf");
            CreateSimpleEmf(emfTmp);

            var md = $"<table><tr><td><img src=\"{pngTmp}\" /> and <img width=\"20\" src=\"{emfTmp}\"> and <img src=\"https://example.com/logo.png\" /></td></tr></table>";
            exporter.ExtractImagesToResourceFolder(sourcePage, ref md);

            // Both local images in the same <td> extracted, EMF converted to .png, remote URL untouched!
            Assert.That(sourcePage.ImageAttachements.Count, Is.EqualTo(2));
            Assert.That(sourcePage.ImageAttachements.All(a => Path.GetExtension(exporter.ResolveAttachmentPath(a)) == ".png"), Is.True);
            Assert.That(md, Does.Contain("https://example.com/logo.png"));
            Assert.That(md, Does.Not.Contain("diagram.emf"));

            // Broken-image detector: finds zero broken refs (ignores code blocks), catches missing ref
            Directory.CreateDirectory(Path.GetDirectoryName(exporter.ResolvePageMdPath(sourcePage)));
            var mdWithCodeExample = md + $"\r\n`![](fake-in-inline-code.png)`\r\n![](../../resources/missing.png)";
            var broken = ExportServiceBase.FindBrokenImageReferences(mdWithCodeExample, exporter.ResolvePageMdPath(sourcePage), nb.ExportFolder).ToList();
            Assert.That(broken, Is.EqualTo(new[] { "../../resources/missing.png" }));

            // Two file attachments on the SAME line + duplicate display names
            var att1 = new Attachement(sourcePage) { Id = "1111", OneNotePreferredFileName = "spec [draft].pdf", Type = AttachementType.File };
            var att2 = new Attachement(sourcePage) { Id = "2222", OneNotePreferredFileName = "data (q1).xlsx", Type = AttachementType.File };
            var lineWithTwoAtts = @"Files: \<\<spec [draft].pdf\>\> and \<\<data (q1).xlsx\>\>";
            ExportServiceBase.InsertPageMdAttachmentReference(ref lineWithTwoAtts, att1, _ => "../resources/1111.pdf");
            ExportServiceBase.InsertPageMdAttachmentReference(ref lineWithTwoAtts, att2, _ => "../resources/2222.xlsx");
            Assert.That(lineWithTwoAtts, Is.EqualTo(@"Files: [spec \[draft\].pdf](../resources/1111.pdf) and [data (q1).xlsx](../resources/2222.xlsx)"));

            // OneNote internal link with nested brackets in label + parentheses in URL, both outside and inside a GFM pipe table!
            var translator = new OneNoteLinkTranslatorService();
            var rawLinks = string.Join("\r\n", new[]
            {
                "See [[RFC] Auth Spec](onenote:https://contoso.sharepoint.com/Team (2026)/Specs.one#Auth&page-id={GUID-CHILD}&end)",
                "| Item | Doc |",
                "| --- | --- |",
                "| 1 | [Spec](onenote:https://contoso.sharepoint.com/Team (2026)/Specs.one#Auth&page-id={GUID-CHILD}) |"
            });

            AppSettings.OneNoteLinksHandling = OneNoteLinksHandlingEnum.ConvertToWikilink;
            var wikiOut = exporter.TranslateLinksForPage(sourcePage, translator, rawLinks);
            Assert.That(wikiOut, Does.Contain("[[Specs/RFC (2026)/Auth [v2]|[RFC] Auth Spec]]"));
            // Inside GFM pipe table row, separator pipe is escaped as \| so table columns don't break!
            Assert.That(wikiOut, Does.Contain(@"| 1 | [[Specs/RFC (2026)/Auth [v2]\|Spec]] |"));

            AppSettings.OneNoteLinksHandling = OneNoteLinksHandlingEnum.ConvertToMarkdown;
            var mdLinkOut = exporter.TranslateLinksForPage(sourcePage, translator, rawLinks);
            Assert.That(mdLinkOut, Does.Contain(@"[\[RFC\] Auth Spec](../Specs/RFC%20%282026%29/Auth%20[v2].md)"));
        }

        [Test]
        public void FrontMatterAndRenameCleanup_SerializesTeamMetadata_AndRemovesOnlyStaleMovedFile()
        {
            var exporter = new TestableMdExportService();
            var nb = new Notebook { Title = "ProjectTeam", OneNoteId = "{NB-PROJ}" };
            nb.ExportFolder = Path.Combine(_tempDir, "Exports", "md", nb.GetNotebookPath());
            var notebookRoot = Path.Combine(nb.ExportFolder, nb.GetNotebookPath());

            var grp = new Section(nb) { Title = "2026 H2", IsSectionGroup = true };
            var sec = new Section(grp) { Title = "Ranking", IsSectionGroup = false };
            nb.Childs.Add(grp);
            grp.Childs.Add(sec);

            var page = new Page(sec)
            {
                OneNoteId = "{P-RANK}",
                Title = "Model v3: Deep Dive & Metrics",
                Author = "Alice Wang",
                LastModifiedBy = "Bob Chen",
                CreationDate = new DateTime(2026, 12, 1, 9, 0, 0, DateTimeKind.Utc),
                LastModificationDate = new DateTime(2026, 12, 29, 10, 0, 0, DateTimeKind.Utc)
            };
            OneNoteExtensions.AttachPagesToSection(sec, new List<Page> { page });

            var withFrontMatter = MdExportService.AddFrontMatterHeader(page, "Body text");
            Assert.That(withFrontMatter, Does.Contain("title: 'Model v3: Deep Dive & Metrics'").Or.Contain("title: \"Model v3: Deep Dive & Metrics\""));
            Assert.That(withFrontMatter, Does.Contain("section: 2026 H2/Ranking"));
            Assert.That(withFrontMatter, Does.Contain("author: Alice Wang"));
            Assert.That(withFrontMatter, Does.Contain("lastModifiedBy: Bob Chen"));
            Assert.That(withFrontMatter, Does.EndWith("Body text"));

            // Verify physical disk cleanup when a page moves from OldSub/Note.md to Ranking/Model v3...md
            exporter.InitTestManifest(notebookRoot, nb.OneNoteId);
            var oldRel = Path.Combine("2026 H2", "OldSub", "OldNote.md");
            var oldAbs = Path.Combine(notebookRoot, oldRel);
            Directory.CreateDirectory(Path.GetDirectoryName(oldAbs));
            File.WriteAllText(oldAbs, "stale content");

            // Seed manifest with old path, then record export at new path
            exporter.CurrentManifest.RecordPage(page, oldRel, IncrementalManifest.StatusOk);
            var newAbs = exporter.ResolvePageMdPath(page);
            Directory.CreateDirectory(Path.GetDirectoryName(newAbs));
            File.WriteAllText(newAbs, withFrontMatter);

            var activeSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { Path.GetFullPath(newAbs) };
            exporter.SimulateRecordPageExport(page, success: true, hadIncompleteMedia: false, activeSet);
            exporter.SimulateFlushManifest();

            Assert.That(File.Exists(oldAbs), Is.False, "Stale file at previous path should be removed after rename/move");
            Assert.That(Directory.Exists(Path.GetDirectoryName(oldAbs)), Is.False, "Empty stale subdirectory should be pruned");
            Assert.That(File.Exists(newAbs), Is.True, "New exported file must remain intact");
        }

        private static void CreateSimpleEmf(string emfPath)
        {
            using var refBmp = new Bitmap(16, 16);
            using var refGraphics = Graphics.FromImage(refBmp);
            IntPtr hdc = refGraphics.GetHdc();
            try
            {
                using var stream = File.Create(emfPath);
                using var metafile = new Metafile(stream, hdc, new Rectangle(0, 0, 16, 16), MetafileFrameUnit.Pixel);
                using var g = Graphics.FromImage(metafile);
                g.FillRectangle(Brushes.Red, 0, 0, 16, 16);
            }
            finally
            {
                refGraphics.ReleaseHdc(hdc);
            }
        }

        private sealed class TestableMdExportService : MdExportService
        {
            public IncrementalManifest CurrentManifest => Manifest;
            public void InitTestManifest(string notebookRoot, string notebookId)
            {
                Directory.CreateDirectory(notebookRoot);
                var m = IncrementalManifest.LoadOrCreate(notebookRoot, notebookId);
                typeof(ExportServiceBase)
                    .GetProperty("Manifest", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)
                    ?.SetValue(this, m);
            }
            public void SimulateRecordPageExport(Page page, bool success, bool hadIncompleteMedia, HashSet<string> active)
                => RecordPageExport(page, success, hadIncompleteMedia, active);
            public void SimulateFlushManifest() => FlushManifest();
            public string ResolvePageMdPath(Page page) => GetPageMdFilePath(page);
            public string ResolveAttachmentPath(Attachement att) => GetAttachmentFilePath(att);
            public void RegisterNotebookLinks(IEnumerable<Page> pages) => RegisterPagesForLinkTranslation(pages);
            public string TranslateLinksForPage(Page sourcePage, OneNoteLinkTranslatorService svc, string md)
                => svc.ConvertOneNoteLinks(md, (txt, path, id, inTable) => GetPageWikilink(sourcePage, txt, path, id, inTable));
        }
    }
}
