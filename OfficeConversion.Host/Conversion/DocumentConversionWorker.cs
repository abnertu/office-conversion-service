namespace OfficeConversion.Conversion;

internal sealed class DocumentConversionWorker(
    DocumentConversionQueue queue,
    IDocumentConverter converter,
    ILogger<DocumentConversionWorker> logger) : IHostedService
{
    private readonly TaskCompletionSource _stopped =
        new(TaskCreationOptions.RunContinuationsAsynchronously);

    private Thread? _thread;

    public Task StartAsync(CancellationToken cancellationToken)
    {
        _thread = new Thread(ProcessQueue)
        {
            IsBackground = true,
            Name = "Document Conversion Worker"
        };
        _thread.Start();

        return Task.CompletedTask;
    }

    public async Task StopAsync(CancellationToken cancellationToken)
    {
        queue.CompleteAdding();
        await _stopped.Task.WaitAsync(cancellationToken);
    }

    private void ProcessQueue()
    {
        try
        {
            foreach (var job in queue.GetConsumingEnumerable())
            {
                queue.MarkDequeued();

                if (job.CancellationToken.IsCancellationRequested)
                {
                    job.Completion.TrySetCanceled(job.CancellationToken);
                    continue;
                }

                try
                {
                    converter.Convert(
                        job.InputPath,
                        job.OutputPath,
                        job.Target,
                        job.CancellationToken);
                    job.Completion.TrySetResult();
                }
                catch (Exception exception)
                {
                    logger.LogError(
                        exception,
                        "Document conversion to {Target} failed",
                        job.Target);
                    job.Completion.TrySetException(exception);
                }
            }
        }
        catch (Exception exception)
        {
            logger.LogCritical(
                exception,
                "The document conversion worker stopped unexpectedly");
        }
        finally
        {
            _stopped.TrySetResult();
        }
    }
}
