namespace OfficeConversion.Conversion;

internal sealed record LibreOfficeCommand(
    string ExecutablePath,
    string WorkingDirectory,
    IReadOnlyList<string> Arguments);

internal sealed record LibreOfficeProcessResult(
    int ExitCode,
    string StandardOutput,
    string StandardError);

internal interface ILibreOfficeProcessRunner
{
    LibreOfficeProcessResult Run(
        LibreOfficeCommand command,
        TimeSpan timeout,
        CancellationToken cancellationToken);
}
