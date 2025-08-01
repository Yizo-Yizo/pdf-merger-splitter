namespace PDFMergerSplitter.Interfaces
{
    public interface IPdfMergeService
    {
        Task<PdfMergeResponse> MergePdfsAsync(List<string> sourcePdfFileNames, string outputMergedFileName);
    }
}
