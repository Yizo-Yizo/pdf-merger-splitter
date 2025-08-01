using Newtonsoft.Json;

namespace PDFMergerSplitter.Models
{
    public class ResourceData
    {
        [JsonProperty("@odata.type")]
        public string ODataType { get; set; } = string.Empty;
        [JsonProperty("@odata.id")]
        public string ODataId { get; set; } = string.Empty;
        [JsonProperty("id")]
        public string Id { get; set; } = string.Empty;
    }
}
