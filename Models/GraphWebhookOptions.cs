namespace PDFMergerSplitter.Models
{
    public class GraphWebhookOptions
    {
        public string NotificationHostUrl { get; set; } = string.Empty;
        public string SharePointSiteId { get; set; } = string.Empty;
        public string SourceDriveId { get; set; } = string.Empty;
        public string DestinationDriveId { get; set; } = string.Empty;
        public string DestinationFolderPath { get; set; } = string.Empty;
        public string SourceFolderPath { get; set; } = string.Empty;
        public string MergedFolderPath { get; set; } = string.Empty;
        public string SubscriptionClientState { get; set; } = string.Empty;
        public int SubscriptionMinutesBeforeExpiryToRenew { get; set; }
    }
}
