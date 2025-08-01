using PDFMergerSplitter.Interfaces;

namespace PDFMergerSplitter.Services
{
    public class QueuedHostedService : BackgroundService
    {
        private readonly ILogger<QueuedHostedService> _logger;
        private readonly IServiceScopeFactory _scopeFactory; // Inject IServiceScopeFactory
        public IBackgroundTaskQueue TaskQueue { get; }

        public QueuedHostedService(
            IBackgroundTaskQueue taskQueue,
            ILogger<QueuedHostedService> logger,
            IServiceScopeFactory scopeFactory) // Inject IServiceScopeFactory
        {
            TaskQueue = taskQueue;
            _logger = logger;
            _scopeFactory = scopeFactory; // Store it
        }

        protected override async Task ExecuteAsync(CancellationToken stoppingToken)
        {
            _logger.LogInformation("Queued Hosted Service is running.");
            await BackgroundProcessing(stoppingToken);
        }

        private async Task BackgroundProcessing(CancellationToken stoppingToken)
        {
            while (!stoppingToken.IsCancellationRequested)
            {
                try
                {
                    var workItemLambda = await TaskQueue.DequeueAsync(stoppingToken);

                    // Create a new scope for executing this specific work item
                    using (var scope = _scopeFactory.CreateScope())
                    {
                        _logger.LogInformation("Executing work item from queue within a new scope.");
                        // Pass the scope's ServiceProvider to the lambda
                        await workItemLambda(scope.ServiceProvider, stoppingToken);
                    }
                }
                catch (OperationCanceledException)
                {
                    // Prevent throwing if stoppingToken was signaled
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error occurred executing work item.");
                }
            }
        }

        public override async Task StopAsync(CancellationToken stoppingToken)
        {
            _logger.LogInformation("Queued Hosted Service is stopping.");
            await base.StopAsync(stoppingToken);
        }
    }
}