namespace PDFMergerSplitter.Models
{
    public class PdfSplitRequest
    {
        public string SiteId { get; set; } = string.Empty;
        public string DriveId { get; set; } = string.Empty;
        public string SourceItemId { get; set; } = string.Empty; // ID of the PDF in "Monkeytoe/From"
        public string DestinationFolderPath { get; set; } = string.Empty; // e.g., "Monkeytoe/To"
    }
}
