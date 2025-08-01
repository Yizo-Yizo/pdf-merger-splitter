using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Options;
using PDFMergerSplitter.Interfaces;
using PDFMergerSplitter.Models;
using Newtonsoft.Json;
using System.Collections.Concurrent;
using System.Text;
using PDFMergerSplitter.Helpers;

namespace PDFMergerSplitter.Controllers
{
    [Route("api/[controller]")]
    [ApiController]
    public class NotificationsController : ControllerBase
    {
        private readonly ILogger<NotificationsController> _logger;
        private readonly GraphWebhookOptions _webhookOptions;
        private readonly IBackgroundTaskQueue _taskQueue; // For background processing
        private readonly IPdfProcessingService _pdfProcessingService; // Service to handle actual splitting
        private static ConcurrentDictionary<string, string> _deltaLinks = new ConcurrentDictionary<string, string>();
        public NotificationsController(
            ILogger<NotificationsController> logger,
            IOptions<GraphWebhookOptions> webhookOptions,
            IBackgroundTaskQueue taskQueue,
            IPdfProcessingService pdfProcessingService)
        {
            _logger = logger;
            _webhookOptions = webhookOptions.Value;
            _taskQueue = taskQueue;
            _pdfProcessingService = pdfProcessingService;
        }

        [HttpPost]

        public async Task<IActionResult> Post([FromQuery] string? validationToken = null)
        {
            _logger.LogInformation("api/notifications POST endpoint was hit. validationToken query param: '{ValidationToken}'", validationToken ?? "null");

            // 1. Handle Validation Request
            if (!string.IsNullOrEmpty(validationToken))
            {
                _logger.LogInformation("Received validation token: {ValidationToken}", validationToken);
                Response.ContentType = "text/plain";
                return Ok(validationToken);
            }

            // 2. Handle Actual Notification
            using var reader = new StreamReader(Request.Body, Encoding.UTF8);
            var requestBody = await reader.ReadToEndAsync();
            _logger.LogInformation("Received notification: {RequestBody}", requestBody);

            try
            {
                var payload = JsonConvert.DeserializeObject<GraphNotificationPayload>(requestBody);

                if (payload?.Value == null)
                {
                    _logger.LogWarning("Notification payload or its value is null.");
                    return Accepted(); // Acknowledge to prevent Graph retries for bad payload
                }

                foreach (var notification in payload.Value)
                {
                    _logger.LogInformation(
                        "Evaluating notification: ChangeType='{ChangeType}', Resource='{Resource}', SubscriptionId='{SubscriptionId}'",
                        notification.ChangeType, notification.Resource, notification.SubscriptionId
                    );

                    // Expected resource path for the drive root we're monitoring
                    var expectedDriveRootResourcePath = $"/drives/{_webhookOptions.SourceDriveId}/root";

                    // If it's an "updated" notification on our monitored drive root
                    if (notification.ChangeType == "updated" &&
                        notification.Resource.Equals(expectedDriveRootResourcePath, StringComparison.OrdinalIgnoreCase))
                    {
                        _logger.LogInformation("Monitored Drive Root '{DriveRootPath}' updated. Queuing delta sync for the root.", expectedDriveRootResourcePath);

                        await _taskQueue.QueueBackgroundWorkItemAsync(
                            async (serviceProvider, cancellationToken) =>
                            {
                                var graphHelper = serviceProvider.GetRequiredService<MicrosoftGraphHelper>();
                                var pdfProcessor = serviceProvider.GetRequiredService<IPdfProcessingService>();
                                var logger = serviceProvider.GetRequiredService<ILogger<NotificationsController>>();

                                

                                try
                                {
                                    // Store deltaLink based on driveId or a constant key for "driveRoot"
                                    string deltaLinkKey = $"driveRoot_{_webhookOptions.SourceDriveId}";
                                    _deltaLinks.TryGetValue(deltaLinkKey, out string? currentDeltaLink);

                                    logger.LogInformation("(From Queue) Starting delta sync for Drive Root: {SourceDriveId}", _webhookOptions.SourceDriveId);

                                    var (changedItems, newDeltaLink) = await graphHelper.GetDriveRootChangesUsingDeltaAsync(
                                        _webhookOptions.SharePointSiteId, // SiteId might not be needed if using /drives/{id}/root/delta
                                        _webhookOptions.SourceDriveId,
                                        currentDeltaLink);

                                    if (!string.IsNullOrEmpty(newDeltaLink))
                                    {
                                        _deltaLinks[deltaLinkKey] = newDeltaLink;
                                        logger.LogInformation("Updated deltaLink for Drive Root {SourceDriveId} to: {NewDeltaLink}", _webhookOptions.SourceDriveId, newDeltaLink);
                                    }

                                    // Inside the queued task in NotificationsController.Post, within the foreach loop:

                                    foreach (var item in changedItems)
                                    {
                                        // Get the configured SourceFolderPath, ensure it's lower case and correctly formatted
                                        // It should just be "Monkeytoe/From" from your appsettings
                                        string configuredRelativePath = _webhookOptions.SourceFolderPath.ToLowerInvariant().Trim('/'); // "monkeytoe/from"

                                        string? itemRelativePath = null;
                                        if (item.ParentReference?.Path != null)
                                        {
                                            string fullItemParentPath = item.ParentReference.Path.ToLowerInvariant();
                                            int rootColonIndex = fullItemParentPath.IndexOf("/root:");
                                            if (rootColonIndex != -1)
                                            {
                                                // Get the path part AFTER "/root:", e.g., "/monkeytoe/from"
                                                // Add 6 to skip "/root:" itself. Then trim leading/trailing slashes.
                                                itemRelativePath = fullItemParentPath.Substring(rootColonIndex + "/root:".Length).Trim('/');
                                            }
                                        }

                                        logger.LogInformation("[DELTA ITEM] Name: {ItemName}, ID: {ItemId}, IsFolder: {IsFolder}, ItemRelativePath: '{ActualRelativePath}', ExpectedRelativePath: '{ExpectedRelativePath}'",
                                            item.Name,
                                            item.Id,
                                            item.Folder != null,
                                            itemRelativePath ?? "null",
                                            configuredRelativePath
                                        );

                                        if (item.Folder?.ChildCount == null && // It's a file if it doesn't have a child count
                                            item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) && // It's a PDF
                                            itemRelativePath != null && itemRelativePath.Equals(configuredRelativePath, StringComparison.OrdinalIgnoreCase)) // Compare relative paths
                                        {
                                            logger.LogInformation("(From Queue) MATCH! Processing PDF: {ItemName} from path {ItemPath}", item.Name, item.ParentReference?.Path);
                                            await pdfProcessor.ProcessPdfFromDriveItemAsync(
                                                _webhookOptions.SharePointSiteId,
                                                _webhookOptions.SourceDriveId,
                                                item.Id,
                                                _webhookOptions.DestinationDriveId,
                                                _webhookOptions.DestinationFolderPath);
                                        }
                                        else if (item.Folder?.ChildCount == null && item.Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                                        {
                                            logger.LogInformation("(From Queue) PDF found in delta but NOT in target folder: {ItemName}, ItemRelativePath: '{ActualRelativePath}', ExpectedRelativePath: '{ExpectedRelativePath}'",
                                                item.Name, itemRelativePath ?? "null", configuredRelativePath);
                                        }
                                    }

                                    logger.LogInformation("(From Queue) Drive Root delta sync and processing completed for Drive: {SourceDriveId}", _webhookOptions.SourceDriveId);
                                }
                                catch (Exception ex)
                                {
                                    logger.LogError(ex, "(From Queue) Error during Drive Root delta sync or processing for Drive: {SourceDriveId}", _webhookOptions.SourceDriveId);
                                }
                            });
                    }
                    else
                    {
                        _logger.LogInformation("Notification did not meet criteria for Drive Root delta sync. ChangeType: {ChangeType}, Resource: {Resource}",
                            notification.ChangeType, notification.Resource);
                    }

                }
            }
            catch (JsonException jsonEx)
            {
                _logger.LogError(jsonEx, "Error deserializing notification payload.");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error processing notification.");
                // Still return Accepted to Graph to avoid excessive retries for errors we can't immediately fix.
            }

            return Accepted(); // Always return 202 Accepted quickly to Microsoft Graph
        }
    }
}
