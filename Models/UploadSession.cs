using Newtonsoft.Json;

namespace PDFMergerSplitter.Models
{
    public class UploadSession
    {
        [JsonProperty("uploadUrl")]
        public string UploadUrl { get; set; } = string.Empty;

        [JsonProperty("expirationDateTime")]
        public string ExpirationDateTime { get; set; } = string.Empty;

        [JsonProperty("nextExpectedRanges")]
        public List<string> NextExpectedRanges { get; set; } = new List<string>();
    }
}
