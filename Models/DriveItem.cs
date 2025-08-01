using Newtonsoft.Json;
using Microsoft.Graph.Models;

namespace PDFMergerSplitter.Models
{
    public class DriveItem
    {
        [JsonProperty("id")]
        public string Id { get; set; } = string.Empty;

        [JsonProperty("name")]
        public string Name { get; set; } = string.Empty;

        [JsonProperty("folder", NullValueHandling = NullValueHandling.Ignore)]
        public Folder Folder { get; set; } = new Folder();

        [JsonProperty("parentReference", NullValueHandling = NullValueHandling.Ignore)]
        public ItemReference ParentReference { get; set; } = new ItemReference();

        [JsonProperty("deleted")]
        public DeletedState Deleted { get; set; } = new DeletedState();

        [JsonProperty("webUrl")]
        public string WebUrl { get; set; } = string.Empty;

        [JsonProperty("size")]
        public long Size { get; set; }

        [JsonProperty("@microsoft.graph.downloadUrl")]
        public string DownloadUrl { get; set; } = string.Empty;

        [System.Text.Json.Serialization.JsonExtensionData]
        public Dictionary<string, object> AdditionalData { get; set; } = new Dictionary<string, object>();
    }

    public class DeletedState
    {
        [JsonProperty("state")]
        public string State { get; set; } = string.Empty;
    }
}
