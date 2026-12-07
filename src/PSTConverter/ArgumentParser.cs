namespace PSTConverter;

/// <summary>Result of reading the command line.</summary>
internal abstract record ParseResult;

/// <summary>The command line asked for a conversion with these options.</summary>
internal sealed record ParsedOptions(ConverterOptions Options) : ParseResult;

/// <summary>The command line asked for help.</summary>
internal sealed record HelpRequested : ParseResult;

/// <summary>The command line asked for the version.</summary>
internal sealed record VersionRequested : ParseResult;

/// <summary>The command line couldn't be understood; the message says how to fix it.</summary>
internal sealed record ParseError(string Message) : ParseResult;

/// <summary>Turns command-line arguments into conversion options.</summary>
internal static class ArgumentParser
{
    public static ParseResult Parse(IReadOnlyList<string> args)
    {
        string? input = null;
        string? output = null;
        string? folder = null;
        var recursive = false;
        var overwrite = false;
        var quiet = false;

        for (var i = 0; i < args.Count; i++)
        {
            var arg = args[i];
            switch (arg)
            {
                case "-h" or "--help" or "/?":
                    return new HelpRequested();
                case "-v" or "--version":
                    return new VersionRequested();
                case "-r" or "--recursive":
                    recursive = true;
                    break;
                case "--overwrite" or "--force":
                    overwrite = true;
                    break;
                case "-q" or "--quiet":
                    quiet = true;
                    break;
                case "-o" or "--output" or "-f" or "--folder":
                    if (i + 1 >= args.Count || string.IsNullOrWhiteSpace(args[i + 1]))
                    {
                        return new ParseError($"{arg} needs a value. Run with --help to see how to use it.");
                    }

                    if (arg is "-o" or "--output")
                    {
                        output = args[++i];
                    }
                    else
                    {
                        folder = args[++i];
                    }

                    break;
                default:
                    if (arg.StartsWith('-'))
                    {
                        return new ParseError($"Unknown option {arg}. Run with --help to see the options.");
                    }

                    if (input is not null)
                    {
                        return new ParseError($"Give one input folder only; got \"{input}\" and \"{arg}\".");
                    }

                    input = arg;
                    break;
            }
        }

        if (string.IsNullOrWhiteSpace(input))
        {
            return new ParseError("Give the folder that holds your .eml or .msg files. Run with --help for an example.");
        }

        var defaults = ConverterOptions.ForFolder(input);
        return new ParsedOptions(defaults with
        {
            OutputFile = output is null ? defaults.OutputFile : Path.GetFullPath(output),
            FolderName = string.IsNullOrWhiteSpace(folder) ? defaults.FolderName : folder.Trim(),
            Recursive = recursive,
            Overwrite = overwrite,
            Quiet = quiet,
        });
    }
}
