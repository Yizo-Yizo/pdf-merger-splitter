// In Models/GraphSubscriptionRequest.cs
using Newtonsoft.Json; 
using System;

namespace PDFMergerSplitter.Models
{
    public class GraphSubscriptionRequest
    {
        [JsonProperty("changeType")] 
        public string ChangeType { get; set; } = "updated";

        [JsonProperty("notificationUrl")]
        public string NotificationUrl { get; set; } = string.Empty;

        [JsonProperty("resource")]
        public string Resource { get; set; } = string.Empty;

        // CHANGE: Use string to control the format precisely
        [JsonProperty("expirationDateTime")]
        public string ExpirationDateTime { get; set; } = string.Empty;

        [JsonProperty("clientState")]
        public string ClientState { get; set; } = string.Empty;

        [JsonProperty("latestSupportedTlsVersion")]
        public string LatestSupportedTlsVersion { get; set; } = "v1_2";
    }
}