using System.ComponentModel.DataAnnotations;

namespace PDFMergerSplitter.Models
{
    public class PdfMergeRequest
    {
        [Required(ErrorMessage = "At least one source PDF filename is required.")]
        [MinLength(1, ErrorMessage = "At least one source PDF filename is required.")]
        public List<string> SourcePdfFileNamesInOrder { get; set; } = new List<string>();
    }


}
public class PdfMergeResponse
{
    public string Message { get; set; } = string.Empty;
    public string MergedFileSharePointPath { get; set; } = string.Empty; // e.g., "Monkeytoe/Merged/combined.pdf"
    public string MergedFileGraphId { get; set; } = string.Empty;
}
