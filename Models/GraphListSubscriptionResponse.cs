using Newtonsoft.Json;

namespace PDFMergerSplitter.Models
{
    public class GraphListSubscriptionResponse
    {
        [JsonProperty("value")]
        public List<GraphSubscriptionResponse> Value { get; set; } = new List<GraphSubscriptionResponse>();
    }
}
