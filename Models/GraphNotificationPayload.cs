using Newtonsoft.Json;

namespace PDFMergerSplitter.Models
{
    public class GraphNotificationPayload
    {
        [JsonProperty("value")]
        public GraphNotification[] Value { get; set; } = new GraphNotification[0];
    }
}
