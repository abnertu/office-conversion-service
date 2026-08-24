using System.ComponentModel;
using System.Diagnostics;

namespace OfficeConversion.Conversion;

internal sealed class LibreOfficeProcessRunner(
    ILogger<LibreOfficeProcessRunner> logger) : ILibreOfficeProcessRunner
{
    private static readonly TimeSpan TerminationWait = TimeSpan.FromSeconds(5);

    public LibreOfficeProcessResult Run(
        LibreOfficeCommand command,
        TimeSpan timeout,
        CancellationToken cancellationToken)
    {
        var startInfo = new ProcessStartInfo(command.ExecutablePath)
        {
            WorkingDirectory = command.WorkingDirectory,
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };

        foreach (var argument in command.Arguments)
        {
            startInfo.ArgumentList.Add(argument);
        }

        using var process = new Process { StartInfo = startInfo };
        try
        {
            if (!process.Start())
            {
                throw new InvalidOperationException("Unable to start LibreOffice.");
            }
        }
        catch (Win32Exception exception)
        {
            throw new InvalidOperationException(
                "Unable to start the configured LibreOffice executable.",
                exception);
        }

        logger.LogInformation(
            "Started LibreOffice process {ProcessId}",
            process.Id);

        var standardOutput = process.StandardOutput.ReadToEndAsync();
        var standardError = process.StandardError.ReadToEndAsync();
        using var timeoutSource = new CancellationTokenSource(timeout);
        using var linkedSource = CancellationTokenSource.CreateLinkedTokenSource(
            cancellationToken,
            timeoutSource.Token);

        try
        {
            process.WaitForExitAsync(linkedSource.Token).GetAwaiter().GetResult();
        }
        catch (OperationCanceledException) when (linkedSource.IsCancellationRequested)
        {
            Terminate(process);

            if (cancellationToken.IsCancellationRequested)
            {
                throw new OperationCanceledException(cancellationToken);
            }

            throw new TimeoutException("LibreOffice conversion timed out.");
        }

        return new LibreOfficeProcessResult(
            process.ExitCode,
            standardOutput.GetAwaiter().GetResult(),
            standardError.GetAwaiter().GetResult());
    }

    private void Terminate(Process process)
    {
        try
        {
            if (process.HasExited)
            {
                return;
            }

            logger.LogWarning(
                "Terminating LibreOffice process tree {ProcessId}",
                process.Id);
            process.Kill(entireProcessTree: true);
            process.WaitForExit(TerminationWait);
        }
        catch (Exception exception)
        {
            logger.LogError(
                exception,
                "Unable to terminate LibreOffice process tree {ProcessId}",
                process.Id);
        }
    }
}
