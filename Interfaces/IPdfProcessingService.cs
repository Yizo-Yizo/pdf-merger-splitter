namespace PDFMergerSplitter.Interfaces
{
    public interface IPdfProcessingService
    {
        Task ProcessPdfFromDriveItemAsync(
            string siteId,
            string sourceDriveId,
            string sourceGraphDriveItemId,
            string destinationDriveId,
            string destinationFolderPath);
    }
}
