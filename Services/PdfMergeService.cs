// Services/PdfMergeService.cs
using Microsoft.Extensions.Options;
using PDFMergerSplitter.Helpers;
using PDFMergerSplitter.Interfaces;
using PDFMergerSplitter.Models;
using Microsoft.Extensions.Logging; // Ensure this is present
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using iText.Kernel.Pdf;
using iText.Kernel.Utils;

namespace PDFMergerSplitter.Services
{
    public class PdfMergeService : IPdfMergeService
    {
        private readonly MicrosoftGraphHelper _graphHelper;
        private readonly GraphWebhookOptions _spOptions;
        private readonly ILogger<PdfMergeService> _logger;

        public PdfMergeService(
            MicrosoftGraphHelper graphHelper,
            IOptions<GraphWebhookOptions> spOptionsAccessor,
            ILogger<PdfMergeService> logger)
        {
            _graphHelper = graphHelper;
            _spOptions = spOptionsAccessor.Value;
            _logger = logger;
        }

        public async Task<PdfMergeResponse> MergePdfsAsync(List<string> sourcePdfFileNames, string outputMergedFileName)
        {
            if (sourcePdfFileNames == null || !sourcePdfFileNames.Any())
            {
                throw new ArgumentException("Source PDF file names cannot be null or empty.", nameof(sourcePdfFileNames));
            }
            if (string.IsNullOrWhiteSpace(outputMergedFileName))
            {
                throw new ArgumentException("Merged output file name cannot be empty.", nameof(outputMergedFileName));
            }
            if (!outputMergedFileName.EndsWith(".pdf", System.StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException("Output file name must end with .pdf");
            }

            // This list can be removed, as the new `using` pattern handles disposal better.
            // var pdfReaders = new List<PdfReader>(); 
            var sourcePageStreams = new List<MemoryStream>();

            try
            {
                _logger.LogInformation("Starting PDF merge for output file: {OutputFileName}", outputMergedFileName);
                _logger.LogInformation("Source files will be read from Drive: {DriveId}, Folder: {FolderPath}",
                    _spOptions.DestinationDriveId, _spOptions.DestinationFolderPath);

                // Step 1: Download all source PDFs (This part is correct and remains unchanged)
                foreach (var fileName in sourcePdfFileNames)
                {
                    var fullRelativePathToSourceFile = Path.Combine(_spOptions.DestinationFolderPath, fileName).Replace("\\", "/");
                    _logger.LogInformation("Downloading source PDF: {RelativePath}", fullRelativePathToSourceFile);
                    Stream? downloadedStream = null;
                    try
                    {
                        downloadedStream = await _graphHelper.GetFileStreamByRelativePathAsync(
                            _spOptions.SharePointSiteId,
                            _spOptions.DestinationDriveId,
                            fullRelativePathToSourceFile);

                        var memoryStream = new MemoryStream();
                        await downloadedStream.CopyToAsync(memoryStream);
                        memoryStream.Position = 0;
                        sourcePageStreams.Add(memoryStream);
                        _logger.LogInformation("Successfully downloaded and buffered {FileName}", fileName);
                    }
                    finally
                    {
                        downloadedStream?.Dispose();
                    }
                }

                // --- START OF CHANGED BLOCK ---
                // Step 2: Merge the PDFs using the modern iText 7/8 API
                // Step 2: Merge the PDFs using the modern iText 7/8 API
                using (var outputMergedStream = new MemoryStream())
                {
                    // Create a PdfWriter for the output stream.
                    // THIS IS THE FIX: Separate the creation and the configuration.
                    var writer = new PdfWriter(outputMergedStream);
                    writer.SetCloseStream(false); // This method returns void.

                    // Create the destination PDF document using the configured writer
                    using (var pdfDoc = new PdfDocument(writer))
                    {
                        // Create a PdfMerger instance
                        var merger = new PdfMerger(pdfDoc);

                        foreach (var pageStream in sourcePageStreams)
                        {
                            pageStream.Position = 0; // Reset stream position before reading

                            // Create a source document from the memory stream
                            using (var sourcePdf = new PdfDocument(new PdfReader(pageStream)))
                            {
                                // This single line merges all pages from the source into the destination
                                merger.Merge(sourcePdf, 1, sourcePdf.GetNumberOfPages());
                                _logger.LogInformation("Merged {NumPages} page(s) from a source PDF.", sourcePdf.GetNumberOfPages());
                            }
                        }
                    }

                    outputMergedStream.Position = 0;
                    _logger.LogInformation("PDFs merged successfully into memory stream. Size: {Size} bytes", outputMergedStream.Length);

                    // Step 3: Upload the merged PDF (This part is correct and remains unchanged)
                    var mergedFileDestinationFolder = _spOptions.MergedFolderPath.Trim('/');
                    _logger.LogInformation("Uploading merged file {MergedOutputFileName} to folder {MergedFileFolder} in drive {DestinationDriveId}",
                        outputMergedFileName,
                        mergedFileDestinationFolder,
                        _spOptions.DestinationDriveId);

                    var uploadedItem = await _graphHelper.UploadStreamToSharePointAsync(
                        outputMergedStream,
                        mergedFileDestinationFolder,
                        outputMergedFileName,
                        _spOptions.SharePointSiteId,
                        _spOptions.DestinationDriveId);

                    _logger.LogInformation("Merged PDF uploaded successfully. Graph ID: {GraphId}", uploadedItem.Id);

                    var fullMergedPath = Path.Combine(mergedFileDestinationFolder, outputMergedFileName).Replace("\\", "/");
                    return new PdfMergeResponse
                    {
                        Message = "PDFs merged and uploaded successfully.",
                        MergedFileSharePointPath = fullMergedPath,
                        MergedFileGraphId = uploadedItem.Id
                    };
                }
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Error during PDF merge process for output file {OutputFileName}.", outputMergedFileName);
                throw;
            }
            finally
            {
                // The new `using` pattern for source documents handles closing readers.
                // We only need to dispose of the memory streams we explicitly created.
                foreach (var stream in sourcePageStreams)
                {
                    try { stream.Dispose(); } catch (Exception ex) { _logger.LogWarning(ex, "Error disposing source page stream."); }
                }
            }
        }
    }
}