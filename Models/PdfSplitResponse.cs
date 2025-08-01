namespace PDFMergerSplitter.Models
{
    public class PdfSplitResponse
    {
        public string Message { get; set; } = string.Empty;
        public List<string> CreatedFileNames { get; set; } = new List<string>();
    }
}
