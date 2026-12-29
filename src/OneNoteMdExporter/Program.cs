using alxnbl.OneNoteMdExporter.Helpers;
using alxnbl.OneNoteMdExporter.Infrastructure;
using alxnbl.OneNoteMdExporter.Models;
using CommandLine;
using Serilog;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;

namespace alxnbl.OneNoteMdExporter
{
    public class Program
    {
        private const string loggerFilename = "logs.txt";

        public class Options
        {
            [Option('n', "notebook", Required = false, HelpText = "The name of the notebook to export")]
            public string NotebookName { get; set; }

            [Option('f', "format", Required = false, HelpText = "The format of export : 1 for Markdown folder ; 2 for Joplin folder")]
            public string ExportFormat { get; set; }

            [Option('s', "section", Required = false, HelpText = "The name of the section to export, apply only if notebook parameter used")]
            public string SectionName { get; set; }

            [Option('p', "page", Required = false, HelpText = "The name of the section page to export, apply only if section parameter used")]
            public string PageName { get; set; }

            [Option("no-input", Required = false, HelpText = "Do not request user input")]
            public bool NoInput { get; set; }

            [Option("all-notebooks", Required = false, HelpText = "Exports all notebooks, if specified with --notebook, notebook name is ignored")]
            public bool AllNotebooks { get; set; }

            [Option("debug", Required = false, HelpText = "Debug mode")]
            public bool Debug { get; set; }

            [Option("ignore-errors", Required = false, HelpText = "Export all notebook event in case of error")]
            public bool IgnoreErrors { get; set; }

            [Option("incremental", Required = false, HelpText = "Incremental export: write to a stable folder and skip pages unchanged in OneNote since the last run (uses onenote-export-manifest.json). Resumes interrupted exports instead of restarting from scratch.")]
            public bool Incremental { get; set; }

            [Option('o', "output", Required = false, HelpText = "Custom root output folder (defaults to Exports folder)")]
            public string OutputFolder { get; set; }
        }

        public static int Main(params string[] args)
        {
            // Fix console encoding
            Console.OutputEncoding = System.Text.Encoding.UTF8;

            // Run main app code
            int exitCode = 0;
            Parser.Default.ParseArguments<Options>(args)
                   .WithParsed(options =>
                   {
                       if (string.IsNullOrEmpty(options.NotebookName))
                           options.SectionName = string.Empty;
                       if (string.IsNullOrEmpty(options.SectionName))
                           options.PageName = string.Empty;

                       exitCode = RunOptions(options);
                   })
                   .WithNotParsed(errors =>
                   {
                       exitCode = errors.Any(e => e.Tag != ErrorType.HelpRequestedError && e.Tag != ErrorType.VersionRequestedError) ? 1 : 0;
                   });
            return exitCode;
        }

        private static void ApplyCliOverrides(Options opts)
        {
            if (opts.Debug)
                AppSettings.Debug = true;
            AppSettings.IncrementalExport = opts.Incremental;
            if (!string.IsNullOrWhiteSpace(opts.OutputFolder))
                AppSettings.OutputFolder = opts.OutputFolder;
        }

        private static int RunOptions(Options opts)
        {
            AppSettings.LoadAppSettings();
            ApplyCliOverrides(opts);

            InitLogger();
            Log.Debug("Debug mode: {DebugMode}", AppSettings.Debug);

            try
            {
                AppDomain.CurrentDomain.ProcessExit += new EventHandler((_, _) =>
                {
                    if (!AppSettings.Debug && !AppSettings.KeepOneNoteTempFiles)
                        TemporaryNotebook.CleanUp();
                    OneNoteApp.CleanUp();
                });
                OneNoteApp.RenewInstance();
                Log.Debug("OneNote instance renewed successfully");
            }
            catch (Exception ex)
            {
                Log.Error(Localizer.GetString("ErrorPreventToCommunicateWithOneNote"));
                Log.Debug("Exception details: {Exception}", ex.ToString());

                if (!opts.NoInput && !opts.IgnoreErrors)
                {
                    Log.Information(Localizer.GetString("PressEnter"));
                    Console.ReadLine();
                }

                return 2;
            }

            try
            {
                WelcomeScreen(opts);

                IList<Notebook> notebookToProcess;

                if (!opts.AllNotebooks)
                {
                    if (string.IsNullOrEmpty(opts.NotebookName))
                    {
                        // Request user to select notebooks to export
                        notebookToProcess = NotebookSelectionForm();
                    }
                    else
                    {
                        // Notebook name provided in args
                        notebookToProcess = GetNotebookFromName(opts.NotebookName);
                    }
                }
                else
                {
                    // if all-notebooks specified get all notebooks.
                    notebookToProcess = OneNoteApp.Instance.GetNotebooks();
                }

                if (notebookToProcess.Count == 0)
                {
                    if (!opts.NoInput)
                        Thread.Sleep(3000);
                    return 2;
                }

                ExportFormat exportFormat = ExportFormatSelectionForm(opts.ExportFormat);

                if (exportFormat == ExportFormat.Undefined)
                {
                    if (!opts.NoInput)
                        Thread.Sleep(3000);
                    return 1;
                }

                if (!opts.NoInput)
                {
                    UpdateSettingsForm();
                    ApplyCliOverrides(opts);
                }

                var exportService = ExportServiceFactory.GetExportService(exportFormat);
                bool anyNotebookFatalError = false;
                int totalPagesOnError = 0;

                foreach (Notebook notebook in notebookToProcess)
                {
                    Log.Information("\n***************************************");
                    Log.Information(Localizer.GetString("StartExportingNotebook"), notebook.Title);
                    Log.Information("***************************************");

                    var result = exportService.ExportNotebook(notebook, opts.SectionName, opts.PageName);
                    totalPagesOnError += result.PagesOnError;

                    if (!string.IsNullOrEmpty(result.NoteBookExportErrorMessage))
                    {
                        anyNotebookFatalError = true;
                        Console.BackgroundColor = ConsoleColor.DarkMagenta;
                        Log.Error(result.NoteBookExportErrorMessage);
                        Console.BackgroundColor = ConsoleColor.Black;

                        if (!opts.NoInput)
                        {
                            Log.Information(Localizer.GetString("PressEnter"));
                            Console.ReadLine();
                        }
                    }
                    else if (result.PagesOnError > 0)
                    {
                        Log.Information("");
                        Console.BackgroundColor = ConsoleColor.DarkMagenta;
                        Log.Warning(string.Format(Localizer.GetString("ExportEndedWithErrors"), Path.GetFullPath(notebook.ExportFolder), result.PagesOnError, loggerFilename));
                        Console.BackgroundColor = ConsoleColor.Black;
                        Log.Information("");

                        if (!opts.NoInput)
                        {
                            Log.Information(Localizer.GetString("PressEnter"));
                            Console.ReadLine();
                        }
                    }
                    else
                    {
                        Log.Information("");
                        Log.Information(Localizer.GetString("ExportSuccessful"), Path.GetFullPath(notebook.ExportFolder));
                        Log.Information("");
                    }
                }

                if (!opts.NoInput)
                {
                    if (notebookToProcess.Count == 1 && !string.IsNullOrEmpty(notebookToProcess.First().ExportFolder))
                        Process.Start("explorer.exe", Path.GetFullPath(notebookToProcess.First().ExportFolder) + Path.DirectorySeparatorChar);

                    Log.Information(Localizer.GetString("EndOfExport"));
                    Console.ReadLine();
                }

                if (anyNotebookFatalError)
                    return 2;
                if (totalPagesOnError > 0 && !opts.IgnoreErrors)
                    return 3;
                return 0;
            }
            finally
            {
                if (!AppSettings.Debug && !AppSettings.KeepOneNoteTempFiles)
                {
                    TemporaryNotebook.CleanUp();
                }

                OneNoteApp.CleanUp();
                Log.CloseAndFlush();
            }
        }

        private static void UpdateSettingsForm()
        {
            Log.Information(Localizer.GetString("DoYouWantToUpdateSettings"));

            var editSettings = Console.ReadLine();

            if (string.Equals(editSettings, Localizer.GetString("YesAnswer"), StringComparison.CurrentCultureIgnoreCase))
            {
                var process = new Process();
                process.StartInfo.FileName = "notepad.exe";
                process.StartInfo.Arguments = $"\"{Path.GetFullPath(AppSettings.ResolveAppSettingsPath())}\"";
                process.Start();
                process.WaitForExit();
                AppSettings.LoadAppSettings();
            }
        }

        private static void WelcomeScreen(Options opts)
        {
            var assemblyVersion = Assembly.GetExecutingAssembly().GetName().Version;

            Log.Debug($"CurrentCulture : {CultureInfo.CurrentCulture}");
            Log.Debug($"OneNoteMdExporter version {assemblyVersion}");

            Log.Information("-----------------------");
            Log.Information("- OneNote Md Exporter -");
            Log.Information($"       v{assemblyVersion}");
            Log.Information("-----------------------\n");

            Log.Information(Localizer.GetString("WelcomeMessage"));
            Console.BackgroundColor = ConsoleColor.DarkMagenta;
            Log.Information(Localizer.GetString("WelcomeMessageWarn"));
            Console.BackgroundColor = ConsoleColor.Black;
            Log.Information(Localizer.GetString("PressEnter"));


            if (!opts.NoInput)
                Console.ReadLine();
        }

        private static ExportFormat ExportFormatSelectionForm(string optsExportFormat = "")
        {
            if (string.IsNullOrEmpty(optsExportFormat))
            {
                Log.Information(Localizer.GetString("ChooseExportFormat"));
                Log.Information(Localizer.GetString("ChooseExportFormat1"));
                Log.Information(Localizer.GetString("ChooseExportFormat2"));

                optsExportFormat = Console.ReadLine();

                Log.Information("");
            }

            ExportFormat exportFormat;

            // Select 1st option by default
            if (optsExportFormat == "")
            {
                exportFormat = ExportFormat.Markdown;
                Console.CursorTop -= 2;
                Console.WriteLine("1\n");
            }
            else if (!Enum.TryParse(optsExportFormat, true, out exportFormat))
            {
                Log.Information(Localizer.GetString("BadInput"));
                return ExportFormat.Undefined;
            }

            Log.Debug($"Format chosen: {exportFormat}");

            return exportFormat;
        }

        private static List<Notebook> GetNotebookFromName(string notebookName)
        {
            var notebook = OneNoteApp.Instance.GetNotebooks().Where(n => n.Title == notebookName).ToList(); // can be optimized

            if (notebook.Count == 0)
                Log.Information(Localizer.GetString("NotebookNameNotFound"), notebookName);

            return notebook;
        }

        private static IList<Notebook> NotebookSelectionForm()
        {
            var notebooks = OneNoteApp.Instance.GetNotebooks();

            Log.Information("\n***************************************");
            Log.Information(Localizer.GetString("NotebookFounds"), notebooks.Count);
            Log.Information("***************************************\n");

            Log.Information(Localizer.GetString("PleaseChooseNotebookToExport"));
            
            Log.Information(Localizer.GetString("ExportAllNotebooks"));

            for (int i = 1; i <= notebooks.Count; i++)
            {
                Log.Information(Localizer.GetString("ExportNotebookPositionX"), i, notebooks.ElementAt(i - 1).Title);
            }

            var input = Console.ReadLine();
            var inputInt = input.Split(",").Select(s => int.TryParse(s, out var notebookNbr) ? notebookNbr : -1).Where(i => i >= 0).ToList();

            if (inputInt.Contains(0))
            {
                return notebooks;
            }
            else
            {
                var notebooksResult = inputInt.Where(i => i <= notebooks.Count).Select(i => notebooks.ElementAt(i - 1)).ToList();

                if (notebooksResult.Count == 0)
                    Log.Information(Localizer.GetString("NotebookNotFound"));

                return notebooksResult;
            }
        }

        private static void InitLogger()
        {
            var logLevel = AppSettings.Debug ? Serilog.Events.LogEventLevel.Debug : Serilog.Events.LogEventLevel.Information;
            
            Log.Logger = new LoggerConfiguration()
               .MinimumLevel.Is(logLevel)  // Set the minimum level for all sinks
               .WriteTo.File(loggerFilename, restrictedToMinimumLevel: logLevel, outputTemplate: "[{Timestamp:HH:mm:ss} {Level:u3}] {Message:lj}{NewLine}{Exception}")
               .WriteTo.Console(restrictedToMinimumLevel: logLevel, outputTemplate: "{Message:lj}{NewLine}")
               .CreateLogger();

            Log.Debug("Logger initialized with level: {LogLevel}", logLevel);
        }
    }
}
