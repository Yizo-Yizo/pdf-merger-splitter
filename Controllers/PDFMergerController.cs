using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using PDFMergerSplitter.Interfaces;
using PDFMergerSplitter.Models;
using PDFMergerSplitter.Services;

namespace PDFMergerSplitter.Controllers
{
    [Route("api/[controller]")]
    [ApiController]
    [Authorize(Policy = "ClientAppIdPolicy")]
    public class PDFMergerController : ControllerBase
    {
        private readonly IPdfMergeService _pdfMergeService;
        private readonly ILogger<PDFMergerController> _logger;

        public PDFMergerController(IPdfMergeService pdfMergeService, ILogger<PDFMergerController> logger)
        {
            _pdfMergeService = pdfMergeService;
            _logger = logger;
        }

        [HttpPost("Merge")]
        public async Task<IActionResult> MergePdfs([FromBody] PdfMergeRequest clientRequest)
        {
            if (!ModelState.IsValid)
            {
                _logger.LogWarning("MergePdfs request failed model validation.");
                return BadRequest(ModelState);
            }

            string firstFileName = clientRequest.SourcePdfFileNamesInOrder.First();
            string derivedOutputFileName;

            int pageSuffixIndex = firstFileName.LastIndexOf("_page_");

            if (pageSuffixIndex > 0)
            {
                string baseName = firstFileName.Substring(0, pageSuffixIndex);
                derivedOutputFileName = baseName + ".pdf";
            }
            else
            {
                _logger.LogWarning("'_page_' suffix not found in the first filename '{FirstFileName}'. Using base name and ensuring .pdf extension.", firstFileName);
                derivedOutputFileName = Path.GetFileNameWithoutExtension(firstFileName) + ".pdf";
            }

            _logger.LogInformation("Received request to merge {FileCount} PDFs. First file: '{FirstFile}'. Derived output: '{OutputFileName}'",
                clientRequest.SourcePdfFileNamesInOrder.Count, firstFileName, derivedOutputFileName);

            try
            {
                // CHANGED: Call the service with the new signature. No intermediate model is needed.
                var response = await _pdfMergeService.MergePdfsAsync(
                    clientRequest.SourcePdfFileNamesInOrder,
                    derivedOutputFileName
                );
                return Ok(response);
            }
            catch (ArgumentException argEx)
            {
                _logger.LogWarning(argEx, "Invalid argument for PDF merge.");
                return BadRequest(new { Message = argEx.Message });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "An error occurred while merging PDFs for output file {OutputFileName}.", derivedOutputFileName);
                return StatusCode(StatusCodes.Status500InternalServerError, new { Message = "An unexpected error occurred during PDF merge." });
            }
        }
    }
}
    