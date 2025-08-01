using Microsoft.Extensions.Options;
using PDFMergerSplitter.Helpers;
using PDFMergerSplitter.Models;

namespace PDFMergerSplitter.Services
{
    public class GraphSubscriptionManager : IHostedService, IDisposable
    {
        private readonly ILogger<GraphSubscriptionManager> _logger;
        // Inject IServiceScopeFactory instead of MicrosoftGraphHelper directly
        private readonly IServiceScopeFactory _scopeFactory;
        private readonly GraphWebhookOptions _webhookOptions;
        private Timer? _timer;
        private string? _activeSubscriptionId = null;

        public GraphSubscriptionManager(
            ILogger<GraphSubscriptionManager> logger,
            IServiceScopeFactory scopeFactory, // Inject IServiceScopeFactory
            IOptions<GraphWebhookOptions> webhookOptions)
        {
            _logger = logger;
            _scopeFactory = scopeFactory; // Store it
            _webhookOptions = webhookOptions.Value;
        }

        public Task StartAsync(CancellationToken cancellationToken)
        {
            _logger.LogInformation("Graph Subscription Manager is starting.");

            _timer = new Timer(async state => await DoWorkAsync(state), (object?)null, TimeSpan.Zero, TimeSpan.FromHours(6));
            return Task.CompletedTask;
        }

        // Make DoWork async Task
        private async Task DoWorkAsync(object? state)
        {
            _logger.LogInformation("Graph Subscription Manager work check initiated.");

            // Create a new scope for this operation
            using (var scope = _scopeFactory.CreateScope())
            {
                // Resolve MicrosoftGraphHelper from this new scope
                var graphHelper = scope.ServiceProvider.GetRequiredService<MicrosoftGraphHelper>();

                try
                {
                    var resourceToSubscribe = $"/drives/{_webhookOptions.SourceDriveId}/root";
                    var existingSubscriptions = await graphHelper.ListSubscriptionsAsync();
                    var targetNotificationUrl = $"{_webhookOptions.NotificationHostUrl.TrimEnd('/')}/api/notifications";
                    _activeSubscriptionId = null;
                    GraphSubscriptionResponse? existingSub = (GraphSubscriptionResponse?)null;

                    foreach (var sub in existingSubscriptions)
                    {
                        if (sub.Resource.Equals(resourceToSubscribe, StringComparison.OrdinalIgnoreCase) &&
                            sub.NotificationUrl.Equals(targetNotificationUrl, StringComparison.OrdinalIgnoreCase))
                        {
                            _logger.LogInformation("Found existing subscription: {SubscriptionId}, Expires: {Expiry}", sub.Id, sub.ExpirationDateTime);
                            existingSub = sub;
                            _activeSubscriptionId = sub.Id;
                            break;
                        }
                    }

                    if (existingSub != null)
                    {
                        if (DateTime.TryParse(existingSub.ExpirationDateTime, out DateTime expiryDateTime))
                        {
                            var minutesToExpiry = (expiryDateTime - DateTime.UtcNow).TotalMinutes;
                            if (minutesToExpiry < _webhookOptions.SubscriptionMinutesBeforeExpiryToRenew)
                            {
                                _logger.LogInformation("Renewing subscription {SubscriptionId}. Expires in {MinutesToExpiry} minutes.", existingSub.Id, minutesToExpiry);
                                var newExpiry = DateTime.UtcNow.AddDays(2).AddHours(22);
                                await graphHelper.RenewSubscriptionAsync(existingSub.Id, newExpiry);
                                _logger.LogInformation("Subscription {SubscriptionId} renewed. New expiry: {NewExpiry}", existingSub.Id, newExpiry);
                            }
                            else
                            {
                                _logger.LogInformation("Subscription {SubscriptionId} is current. Expires in {MinutesToExpiry} minutes.", existingSub.Id, minutesToExpiry);
                            }
                        }
                    }
                    else
                    {
                        _logger.LogInformation("No existing subscription found for resource {Resource}. Creating new one.", resourceToSubscribe);
                        var subscriptionRequest = new GraphSubscriptionRequest
                        {
                            ChangeType = "updated",
                            NotificationUrl = targetNotificationUrl,
                            Resource = resourceToSubscribe,
                            ExpirationDateTime = DateTime.UtcNow.AddDays(2).ToString("o"),
                            ClientState = _webhookOptions.SubscriptionClientState,
                            LatestSupportedTlsVersion = "v1_2"
                        };
                        var newSub = await graphHelper.CreateSubscriptionAsync(subscriptionRequest);
                        _activeSubscriptionId = newSub.Id;
                        _logger.LogInformation("Created new subscription {SubscriptionId} for resource {Resource}. Expires: {Expiry}",
                            newSub.Id, newSub.Resource, newSub.ExpirationDateTime);
                    }
                }
                catch (Exception ex)
                {
                    _logger.LogError(ex, "Error in Graph Subscription Manager DoWorkAsync.");
                }
            } // Scope is disposed here, along with the scoped graphHelper instance
        }

        public Task StopAsync(CancellationToken cancellationToken)
        {
            _logger.LogInformation("Graph Subscription Manager is stopping.");
            _timer?.Change(Timeout.Infinite, 0);
            // Optional: If you want to delete the subscription on shutdown,
            // you'd also need to create a scope here to get graphHelper.
            // For simplicity, omitting that part for now unless it's a strict requirement.
            return Task.CompletedTask;
        }

        public void Dispose()
        {
            _timer?.Dispose();
        }
    }
}
