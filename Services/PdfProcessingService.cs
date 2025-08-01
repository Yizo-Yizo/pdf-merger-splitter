using PDFMergerSplitter.Helpers;
using PDFMergerSplitter.Interfaces;
using PDFMergerSplitter.Models; // Assuming your DriveItem model is here
using iText.IO.Exceptions;

// NEW: Add the required iText 7/8 using statements
using iText.Kernel.Pdf;
using iText.Kernel.Exceptions;

namespace PDFMergerSplitter.Services
{
    public class PdfProcessingService : IPdfProcessingService
    {
        private readonly MicrosoftGraphHelper _graphHelper;
        private readonly ILogger<PdfProcessingService> _logger;

        public PdfProcessingService(MicrosoftGraphHelper graphHelper, ILogger<PdfProcessingService> logger)
        {
            _graphHelper = graphHelper;
            _logger = logger;
        }

        public async Task ProcessPdfFromDriveItemAsync(
            string siteId,
            string sourceDriveId,
            string sourceGraphDriveItemId,
            string destinationDriveId,
            string destinationFolderPath)
        {
            _logger.LogInformation(
                "Starting PDF processing for Site: {SiteId}, SourceDrive: {SourceDriveId}, Item: {SourceGraphDriveItemId}, DestDrive: {DestDriveId}, DestPath: {DestPath}",
                siteId, sourceDriveId, sourceGraphDriveItemId, destinationDriveId, destinationFolderPath);

            string originalFileNameWithoutExtension = "source_pdf";
            Stream? sourcePdfStream = null;

            try
            {
                // Step 1: Get file metadata (remains unchanged)
                _logger.LogInformation("Fetching metadata for Graph DriveItem ID: {GraphDriveItemId}", sourceGraphDriveItemId);
                var fileMetadata = await _graphHelper.GetFileMetadataByIdAsync(siteId, sourceDriveId, sourceGraphDriveItemId);
                if (fileMetadata != null && !string.IsNullOrEmpty(fileMetadata.Name))
                {
                    originalFileNameWithoutExtension = Path.GetFileNameWithoutExtension(fileMetadata.Name);
                    _logger.LogInformation("Original file name: {FileName}", fileMetadata.Name);
                }
                else
                {
                    _logger.LogWarning("Could not retrieve file metadata for Graph DriveItem ID {GraphDriveItemId}. Using default name.", sourceGraphDriveItemId);
                }

                // Step 2: Download the source PDF (remains unchanged)
                _logger.LogInformation("Downloading PDF (Graph DriveItem ID: {GraphDriveItemId})...", sourceGraphDriveItemId);
                sourcePdfStream = await _graphHelper.GetFileStreamByIdAsync(siteId, sourceDriveId, sourceGraphDriveItemId);

                if (sourcePdfStream == null || sourcePdfStream.Length == 0)
                {
                    _logger.LogError("Downloaded PDF stream is null or empty for Graph DriveItem ID: {GraphDriveItemId}.", sourceGraphDriveItemId);
                    return;
                }
                _logger.LogInformation("PDF (Graph DriveItem ID: {GraphDriveItemId}) downloaded successfully.", sourceGraphDriveItemId);

                // --- START OF UPDATED BLOCK ---
                // Step 3: Split the PDF using iText 7/8
                using (MemoryStream pdfMemoryStream = new MemoryStream())
                {
                    await sourcePdfStream.CopyToAsync(pdfMemoryStream);
                    pdfMemoryStream.Position = 0;

                    _logger.LogInformation("Starting PDF split for Graph DriveItem ID: {GraphDriveItemId}.", sourceGraphDriveItemId);

                    // Create a source PdfDocument from the downloaded stream
                    using (var sourcePdfDoc = new PdfDocument(new PdfReader(pdfMemoryStream)))
                    {
                        int pageCount = sourcePdfDoc.GetNumberOfPages();
                        _logger.LogInformation("PDF has {PageCount} pages.", pageCount);

                        for (int i = 1; i <= pageCount; i++)
                        {
                            string outputFileName = $"{originalFileNameWithoutExtension}_page_{i.ToString("D4")}.pdf";
                            _logger.LogInformation("Processing page {PageNumber} to file {FileName}", i, outputFileName);

                            using (MemoryStream singlePageStream = new MemoryStream())
                            {
                                // Create a writer and a new destination document for the single page
                                var writer = new PdfWriter(singlePageStream);
                                writer.SetCloseStream(false); // Keep stream open for upload

                                using (var destPdfDoc = new PdfDocument(writer))
                                {
                                    // This is the core command to copy a single page
                                    sourcePdfDoc.CopyPagesTo(i, i, destPdfDoc);
                                } // destPdfDoc is closed here, flushing the content

                                singlePageStream.Position = 0; // Rewind the stream for uploading

                                _logger.LogInformation("Uploading {FileName} to Dest Drive: {DestDriveId}, Path: {DestPath}",
                                    outputFileName, destinationDriveId, destinationFolderPath);

                                await _graphHelper.UploadStreamToSharePointAsync(
                                    singlePageStream,
                                    destinationFolderPath,
                                    outputFileName,
                                    siteId,
                                    destinationDriveId);

                                _logger.LogInformation("{FileName} uploaded successfully to destination.", outputFileName);
                            }
                        }
                    }
                }
                // --- END OF UPDATED BLOCK ---
                _logger.LogInformation("PDF splitting and uploading completed for Graph DriveItem ID: {GraphDriveItemId}.", sourceGraphDriveItemId);
            }
            // UPDATE: Catch the modern iText exception
            catch (PdfException pdfEx)
            {
                _logger.LogError(pdfEx, "Invalid PDF format for Graph DriveItem ID {GraphDriveItemId}.", sourceGraphDriveItemId);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "An error occurred while processing PDF for Graph DriveItem ID {GraphDriveItemId}.", sourceGraphDriveItemId);
            }
            finally
            {
                sourcePdfStream?.Dispose();
            }
        }
    }
}