using System.Reflection;

namespace PSTConverter;

/// <summary>Process exit codes, documented in the help text.</summary>
internal static class ExitCodes
{
    public const int Success = 0;
    public const int Failed = 1;
    public const int CompletedWithSkips = 2;
}

/// <summary>Runs the command line: help, the folder prompt, progress, messages and exit codes.</summary>
internal static class Cli
{
    public static string Version
    {
        get
        {
            var informational = typeof(Cli).Assembly
                .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "0.0.0";
            var plus = informational.IndexOf('+');
            return plus < 0 ? informational : informational[..plus];
        }
    }

    public static string HelpText => $"""
        PSTConverter {Version}
        Converts a folder of .eml and .msg emails, .vcf contacts and .ics calendars into
        an Outlook .pst file, or into .eml, .msg, .html or .mbox files.

        Usage:
          PSTConverter <folder> [options]

        Options:
          -t, --format <name>    pst (default), eml, msg, html or mbox
          -o, --output <path>    Where to save: a .pst file, or a folder for the other formats
                                 (default: next to the input folder, named after it)
          -f, --folder <name>    Name of the top folder inside the .pst or .mbox (default: the input folder's name)
          -r, --recursive        Include subfolders and recreate them in the output
              --only <folder>    Convert only this subfolder and those below it; repeat for more
          -l, --list             List the folders and how many files each holds, then stop
          -s, --split <size>     Start a new .pst at this size, such as 1GB or 500MB
              --overwrite        Replace an existing .pst, or write into a folder that has files
          -q, --quiet            Show only skipped files and the summary
          -v, --version          Show the version
          -h, --help             Show this help

        Examples:
          PSTConverter ~/Mail/Notifications
          PSTConverter ~/Mail --list
          PSTConverter ~/Mail --only Inbox --only "Clients/2026" --split 2GB
          PSTConverter "C:\Users\me\Desktop\Notifications" --format html -o "D:\Backup\Notifications"

        Exit codes: 0 all converted, 1 nothing converted, 2 converted with some files skipped.
        """;

    /// <param name="interactive">True when a person started the tool without arguments, for example by double-clicking it.</param>
    public static int Run(IReadOnlyList<string> args, TextReader input, TextWriter output, TextWriter errors, bool interactive)
    {
        var promptedForFolder = false;
        if (args.Count == 0 && interactive)
        {
            output.Write("Folder with your .eml or .msg files: ");
            var folder = input.ReadLine()?.Trim().Trim('"');
            if (string.IsNullOrEmpty(folder))
            {
                output.WriteLine();
                output.WriteLine(HelpText);
                return ExitCodes.Failed;
            }

            args = [folder];
            promptedForFolder = true;
        }

        var exitCode = Execute(args, output, errors);

        if (promptedForFolder)
        {
            output.WriteLine("Press Enter to close.");
            input.ReadLine();
        }

        return exitCode;
    }

    private static int Execute(IReadOnlyList<string> args, TextWriter output, TextWriter errors)
    {
        switch (ArgumentParser.Parse(args))
        {
            case HelpRequested:
                output.WriteLine(HelpText);
                return ExitCodes.Success;
            case VersionRequested:
                output.WriteLine(Version);
                return ExitCodes.Success;
            case ParseError error:
                errors.WriteLine(error.Message);
                return ExitCodes.Failed;
            case ParsedOptions { ListOnly: true, Options: var options }:
                return List(options, output, errors);
            case ParsedOptions parsed:
                return Convert(parsed, output, errors);
            default:
                throw new InvalidOperationException("Unhandled parse result.");
        }
    }

    private static int List(ConverterOptions options, TextWriter output, TextWriter errors)
    {
        try
        {
            var root = MailboxScanner.Scan(options.InputDirectory);
            foreach (var folder in root.SelfAndDescendants())
            {
                var depth = folder.RelativePath.Length == 0 ? 0 : folder.RelativePath.Count(c => c == '/') + 1;
                var name = depth == 0 ? folder.Name : folder.RelativePath;
                output.WriteLine($"{new string(' ', depth * 2)}{name}  ({Plural(folder.Files.Count, "file")}{(folder.Children.Count > 0 ? $", {folder.TotalCount} with subfolders" : string.Empty)})");
            }

            return ExitCodes.Success;
        }
        catch (ConversionException ex)
        {
            errors.WriteLine(ex.Message);
            return ExitCodes.Failed;
        }
    }

    private static int Convert(ParsedOptions parsed, TextWriter output, TextWriter errors)
    {
        var options = parsed.Options;
        try
        {
            if (parsed.Only.Count > 0)
            {
                options = options with { IncludedFolders = MailboxScanner.Expand(MailboxScanner.Scan(options.InputDirectory), parsed.Only) };
            }

            var result = new MailConverter(new ConsoleProgress(output, errors, options.Quiet)).Convert(options);

            if (result.Folders.Count > 1)
            {
                WriteReport(result.Folders, output);
            }

            if (result.OutputFiles.Count == 1)
            {
                output.WriteLine($"Done. Saved {Plural(result.Added, "file")} to {result.OutputFiles[0]}.");
            }
            else
            {
                output.WriteLine($"Done. Saved {Plural(result.Added, "file")}, split into {result.OutputFiles.Count} files:");
                foreach (var file in result.OutputFiles)
                {
                    output.WriteLine($"  {file}");
                }
            }

            if (result.Skipped.Count == 0)
            {
                return ExitCodes.Success;
            }

            errors.WriteLine($"Skipped {Plural(result.Skipped.Count, "file")} that couldn't be read; see the lines starting \"Skipped\" above.");
            return result.Added == 0 ? ExitCodes.Failed : ExitCodes.CompletedWithSkips;
        }
        catch (ConversionException ex)
        {
            errors.WriteLine(ex.Problem switch
            {
                ConversionProblem.NoMail when !options.Recursive => $"{ex.Message} Add --recursive to include subfolders.",
                ConversionProblem.MissingFolder when parsed.Only.Count > 0 => $"{ex.Message} Run with --list to see the folders.",
                ConversionProblem.OutputExists => $"{ex.Message} Choose another place with --output, or add --overwrite.",
                _ => ex.Message,
            });
            return ExitCodes.Failed;
        }
        catch (UnauthorizedAccessException ex)
        {
            errors.WriteLine($"We don't have permission to read or write a file: {ex.Message}");
            return ExitCodes.Failed;
        }
        catch (IOException ex)
        {
            errors.WriteLine($"We couldn't write {options.OutputPath}: {ex.Message} Close it in Outlook if it's open, then try again.");
            return ExitCodes.Failed;
        }
    }

    private static void WriteReport(IReadOnlyList<FolderReport> folders, TextWriter output)
    {
        var width = Math.Max("Folder".Length, folders.Max(f => f.Folder.Length));
        output.WriteLine();
        output.WriteLine($"{"Folder".PadRight(width)}  {"Found",6}  {"Saved",6}");
        foreach (var folder in folders)
        {
            output.WriteLine($"{folder.Folder.PadRight(width)}  {folder.Found,6}  {folder.Saved,6}");
        }

        output.WriteLine();
    }

    private static string Plural(int count, string noun) => count == 1 ? $"1 {noun}" : $"{count} {noun}s";

    /// <summary>Writes each converted or skipped file as it happens, on the converting thread.</summary>
    private sealed class ConsoleProgress(TextWriter output, TextWriter errors, bool quiet) : IProgress<ConversionProgress>
    {
        public void Report(ConversionProgress value)
        {
            if (value.Skipped is { } skipped)
            {
                errors.WriteLine($"Skipped {skipped.RelativePath}: {skipped.Reason}");
            }
            else if (!quiet)
            {
                output.WriteLine($"Added {value.Done} of {value.Total}: {value.RelativePath}");
            }
        }
    }
}
