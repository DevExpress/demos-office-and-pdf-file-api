using Microsoft.AspNetCore.Mvc;
using BlazorDemo.OfficeFileApi.Controllers.PdfProcessing;
using BlazorDemo.OfficeFileApi.Models.NewPdfDocumentApi.DocumentConversion;
#region Code
using DevExpress.Docs.Pdf;
#endregion Code

namespace BlazorDemo.OfficeFileApi.Controllers.NewPdfDocumentApi.DocumentConversion {
    [ApiController]
    [Route("api/newpdfdocumentapi")]
    public class PdfConvertToConformanceController : PdfControllerBase {
        const string NoFileMessage = "No file uploaded. Send the PDF document to convert.";

        [HttpPost("pdf-document-conversion/convert-to-conformance")]
        public async Task<IActionResult> ConvertToConformance(
            IFormFile file,
            [FromForm] PdfConvertToConformanceModel model) {
            if(file == null || file.Length == 0)
                return BadRequest(NoFileMessage);

            var outputStreams = await ConvertUploadedFile(file, model.Compatibility);
            return CreateOutputFile(outputStreams[0], model.OutputFormat, model.OutputName);
        }

        [HttpPost("pdf-document-conversion/convert-to-conformance-report")]
        public async Task<IActionResult> GetPdfConversionReport(
            IFormFile file,
            [FromForm] PdfConvertToConformanceModel model) {
            if(file == null || file.Length == 0)
                return BadRequest(NoFileMessage);

            var outputStreams = await ConvertUploadedFile(file, model.Compatibility);
            return CreateOutputFile(outputStreams[1], "txt", "Conversion Report");
        }

        async Task<IReadOnlyList<Stream>> ConvertUploadedFile(IFormFile file, PdfACompatibility compatibility) {
            using var documentStream = new MemoryStream();
            await file.CopyToAsync(documentStream);
            documentStream.Position = 0;
            return ConvertToPdfA(documentStream, compatibility);
        }

        #region Code
        IReadOnlyList<Stream> ConvertToPdfA(Stream documentStream, PdfACompatibility compatibility) {
            using var document = new PdfDocument(documentStream);

            var outputStream = new MemoryStream();
            var reportStream = new MemoryStream();
            var streamWriter = new StreamWriter(reportStream);

            var result = document.ConvertToPdfA(compatibility);
            document.Save(outputStream);

            streamWriter.WriteLine($"Conversion Status : {result.Status}");
            if(result.Issues.Any()) {
                streamWriter.WriteLine("Found Issues :");
                streamWriter.Write(string.Join("\r\n", result.Issues.Select(x => $"{x.Severity} : {x.Message}")));
            }

            streamWriter.Flush();

            reportStream.Position = 0;
            outputStream.Position = 0;

            return new List<Stream> { outputStream, reportStream };
        }
        #endregion Code
    }
}
