using Microsoft.AspNetCore.Mvc;
using BlazorDemo.OfficeFileApi.Models.PdfProcessing.DocumentConversion;
#region Code
using DevExpress.Pdf;
#endregion Code

namespace BlazorDemo.OfficeFileApi.Controllers.PdfProcessing.DocumentConversion {
    [ApiController]
    [Route("api/pdfprocessing")]
    public class PdfToCompatibleController : PdfControllerBase {
        const string NoFileMessage = "No file uploaded. Send the PDF document to convert.";

        [HttpPost("document-conversion/pdf-to-compatible")]
        public async Task<IActionResult> ConvertPdfToCompatible(
            IFormFile file,
            [FromForm] PdfToCompatibleModel model) {
            if(file == null || file.Length == 0)
                return BadRequest(NoFileMessage);

            var outputStreams = await ConvertUploadedFile(file, model.CompatibilityLevel);
            return CreateOutputFile(outputStreams[0], model.OutputFormat, model.OutputName);
        }
        [HttpPost("document-conversion/pdf-to-compatible-report")]
        public async Task<IActionResult> GetPdfConversionReport(
            IFormFile file,
            [FromForm] PdfToCompatibleModel model) {
            if(file == null || file.Length == 0)
                return BadRequest(NoFileMessage);

            var outputStreams = await ConvertUploadedFile(file, model.CompatibilityLevel);
            return CreateOutputFile(outputStreams[1], "txt", "Conversion Report");
        }
        async Task<IReadOnlyList<Stream>> ConvertUploadedFile(IFormFile file, PdfCompatibility compatibilityLevel) {
            using var documentStream = new MemoryStream();
            await file.CopyToAsync(documentStream);
            documentStream.Position = 0;
            return ConvertToCompatible(documentStream, compatibilityLevel);
        }
        #region Code
        IReadOnlyList<Stream> ConvertToCompatible(Stream documentStream, PdfCompatibility compatibilityLevel) {
            using var converter = new PdfDocumentConverter(documentStream);

            var outputStream = new MemoryStream();
            var reportStream = new MemoryStream();
            var streamWriter = new StreamWriter(reportStream);

            converter.Convert(compatibilityLevel);
            converter.SaveDocument(outputStream);

            streamWriter.WriteLine($"Conversion Status : {converter.ConversionReport.ConversionStatus}");
            if(converter.ConversionReport.Issues.Any()) {
                streamWriter.WriteLine("Found Issues :");
                streamWriter.Write(string.Join("\r\n", converter.ConversionReport.Issues.Select(x => $"{x.Severity} : {x.Message}")));
            }

            streamWriter.Flush();

            reportStream.Position = 0;
            outputStream.Position = 0;
            
            return new List<Stream> { outputStream, reportStream };
        }
        #endregion Code
    }
}
