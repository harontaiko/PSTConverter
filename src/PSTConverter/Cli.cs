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
        Converts a folder of .eml and .msg files into an Outlook .pst file.

        Usage:
          PSTConverter <folder> [options]

        Options:
          -o, --output <file>    Where to save the .pst (default: next to the folder, named after it)
          -f, --folder <name>    Name of the folder inside the .pst (default: the input folder's name)
          -r, --recursive        Include subfolders and recreate them inside the .pst
              --overwrite        Replace the output file if it already exists
          -q, --quiet            Show only skipped files and the summary
          -v, --version          Show the version
          -h, --help             Show this help

        Examples:
          PSTConverter ~/Mail/Notifications
          PSTConverter "C:\Users\me\Desktop\Notifications" -o "D:\Backup\Notifications.pst" --recursive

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
            case ParsedOptions { Options: var options }:
                return Convert(options, output, errors);
            default:
                throw new InvalidOperationException("Unhandled parse result.");
        }
    }

    private static int Convert(ConverterOptions options, TextWriter output, TextWriter errors)
    {
        try
        {
            var result = new PstConverter(new ConsoleProgress(output, errors, options.Quiet)).Convert(options);

            if (result.OutputFiles.Count == 1)
            {
                output.WriteLine($"Done. Added {Plural(result.Added, "message")} to {result.OutputFiles[0]}.");
            }
            else
            {
                output.WriteLine($"Done. Added {Plural(result.Added, "message")}. That's too much for one .pst, so it's split into {result.OutputFiles.Count} files:");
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
                ConversionProblem.OutputExists => $"{ex.Message} Choose another name with --output, or add --overwrite to replace it.",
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
            errors.WriteLine($"We couldn't write {options.OutputFile}: {ex.Message} Close it in Outlook if it's open, then try again.");
            return ExitCodes.Failed;
        }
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
