using PSTConverter;

return Cli.Run(
    args,
    Console.In,
    Console.Out,
    Console.Error,
    interactive: !Console.IsInputRedirected && !Console.IsOutputRedirected);
