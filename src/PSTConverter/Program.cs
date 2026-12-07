// Entry point for the command line; all behaviour lives in Cli so it can be tested.
using PSTConverter;

return Cli.Run(
    args,
    Console.In,
    Console.Out,
    Console.Error,
    interactive: !Console.IsInputRedirected && !Console.IsOutputRedirected);
