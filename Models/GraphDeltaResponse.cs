using Newtonsoft.Json;

namespace PDFMergerSplitter.Models
{
    public class GraphDeltaResponse<T>
    {
        [JsonProperty("@odata.context")]
        public string OdataContext { get; set; } = string.Empty;

        [JsonProperty("@odata.nextLink")]
        public string OdataNextLink { get; set; } = string.Empty;

        [JsonProperty("@odata.deltaLink")]
        public string OdataDeltaLink { get; set; } = string.Empty;

        [JsonProperty("value")]
        public List<T> Value { get; set; } = new List<T>();
    }
}
