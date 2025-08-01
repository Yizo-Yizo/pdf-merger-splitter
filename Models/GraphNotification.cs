namespace PDFMergerSplitter.Models
{
    public class GraphNotification
    {
        public string SubscriptionId { get; set; } = string.Empty;
        public DateTime SubscriptionExpirationDateTime { get; set; }
        public string ChangeType { get; set; } = string.Empty; // "created", "updated", "deleted"
        public string Resource { get; set; } = string.Empty; // e.g., "drives('drive-id')/items('item-id')"
        public ResourceData ResourceData { get; set; } = new ResourceData();
        public string ClientState { get; set; } = string.Empty; // Should match your secret
        public string TenantId { get; set; } = string.Empty;
    }
}
