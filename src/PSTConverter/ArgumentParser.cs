using System.Globalization;

namespace PSTConverter;

/// <summary>Result of reading the command line.</summary>
internal abstract record ParseResult;

/// <summary>The command line asked for a conversion, or with <paramref name="ListOnly"/> for a list of folders.</summary>
/// <param name="Only">Folders given with --only; empty means all.</param>
internal sealed record ParsedOptions(ConverterOptions Options, IReadOnlyList<string> Only, bool ListOnly) : ParseResult;

/// <summary>The command line asked for help.</summary>
internal sealed record HelpRequested : ParseResult;

/// <summary>The command line asked for the version.</summary>
internal sealed record VersionRequested : ParseResult;

/// <summary>The command line couldn't be understood; the message says how to fix it.</summary>
internal sealed record ParseError(string Message) : ParseResult;

/// <summary>Turns command-line arguments into conversion options.</summary>
internal static class ArgumentParser
{
    private static readonly HashSet<string> OptionsWithValues = ["-o", "--output", "-f", "--folder", "-t", "--format", "-s", "--split", "--only"];

    public static ParseResult Parse(IReadOnlyList<string> args)
    {
        string? input = null;
        string? output = null;
        string? folder = null;
        long? split = null;
        var format = OutputFormat.Pst;
        var only = new List<string>();
        var recursive = false;
        var overwrite = false;
        var quiet = false;
        var list = false;

        for (var i = 0; i < args.Count; i++)
        {
            var arg = args[i];
            if (OptionsWithValues.Contains(arg))
            {
                if (i + 1 >= args.Count || string.IsNullOrWhiteSpace(args[i + 1]))
                {
                    return new ParseError($"{arg} needs a value. Run with --help to see how to use it.");
                }

                var value = args[++i];
                switch (arg)
                {
                    case "-o" or "--output":
                        output = value;
                        break;
                    case "-f" or "--folder":
                        folder = value.Trim();
                        break;
                    case "-t" or "--format":
                        if (!OutputFormats.TryParse(value, out format))
                        {
                            return new ParseError($"Unknown format {value}. Use one of: {string.Join(", ", OutputFormats.All.Select(f => f.CommandName()))}.");
                        }

                        break;
                    case "-s" or "--split":
                        if (ParseSize(value) is not { } size)
                        {
                            return new ParseError($"Couldn't read the size {value}. Write it like 500MB or 2GB.");
                        }

                        split = size;
                        break;
                    default:
                        only.Add(value);
                        recursive = true;
                        break;
                }

                continue;
            }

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
                case "-l" or "--list":
                    list = true;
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

        if (split is not null && format != OutputFormat.Pst)
        {
            return new ParseError("--split works only with the pst format.");
        }

        var defaults = ConverterOptions.ForFolder(input, format);
        return new ParsedOptions(
            defaults with
            {
                OutputPath = output is null ? defaults.OutputPath : Path.GetFullPath(output),
                FolderName = string.IsNullOrWhiteSpace(folder) ? defaults.FolderName : folder,
                Recursive = recursive || list,
                Overwrite = overwrite,
                Quiet = quiet,
                SplitSizeBytes = split,
            },
            only,
            list);
    }

    /// <summary>Reads sizes such as "500MB", "1.5 GB" or "2g"; units are binary (1 GB = 1024 MB).</summary>
    internal static long? ParseSize(string value)
    {
        var text = value.Trim().ToUpperInvariant().Replace(" ", string.Empty).TrimEnd('B');
        var multiplier = text.Length > 0 ? text[^1] switch
        {
            'K' => 1L << 10,
            'M' => 1L << 20,
            'G' => 1L << 30,
            _ => 0L,
        } : 0L;

        if (multiplier == 0 || !double.TryParse(text[..^1], NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var number) || number <= 0)
        {
            return null;
        }

        var bytes = (long)(number * multiplier);
        return bytes >= 1L << 20 ? bytes : null;
    }
}
