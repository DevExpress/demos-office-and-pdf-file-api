using Microsoft.AspNetCore.Mvc;
using BlazorDemo.OfficeFileApi.Models.OCR.Recognition;
using BlazorDemo.OfficeFileApi.Services;
#region Code
using System.Text;
using DevExpress.Docs.Ocr;
using DevExpress.Drawing;
#endregion

namespace BlazorDemo.OfficeFileApi.Controllers.OCR.Recognition {
    [ApiController]
    [Route("api/ocr")]
    public class OcrRecognizeImagesController : OcrControllerBase {
        readonly OcrProviderService ocrProviders;

        public OcrRecognizeImagesController(OcrProviderService ocrProviders) {
            this.ocrProviders = ocrProviders;
        }

        [HttpPost("recognition/recognize-images")]
        public async Task<IActionResult> RecognizeImages(IList<IFormFile> files, [FromForm] OcrRecognizeImagesModel model) {
            var imageStreams = new List<MemoryStream>();
            try {
                foreach(IFormFile file in files) {
                    var imageStream = new MemoryStream();
                    await file.CopyToAsync(imageStream);
                    imageStream.Position = 0;
                    imageStreams.Add(imageStream);
                }

                var outputStream = RecognizeImages(imageStreams, model.DetectPageOrientation, model.OutputFormat,
                    HttpContext.RequestAborted);
                return CreateOutputFile(outputStream, model.OutputFormat, model.OutputName);
            } finally {
                foreach(MemoryStream imageStream in imageStreams)
                    imageStream.Dispose();
            }
        }

        #region Code
        MemoryStream RecognizeImages(IEnumerable<Stream> imageStreams, bool detectPageOrientation, string outputFormat,
            CancellationToken cancellationToken) {
            var provider = ocrProviders.GetProvider(detectPageOrientation);
            var engine = new OcrEngine(provider);

            var images = new List<DXImage>();
            try {
                foreach(Stream imageStream in imageStreams)
                    images.Add(DXImage.FromStream(imageStream));

                var results = engine.RecognizeImages(images, cancellationToken: cancellationToken);

                var outputStream = new MemoryStream();
                if(outputFormat == "pdf") {
                    using var document = results.ToPdf(new PdfGenerationOptions { AdjustContentRotation = detectPageOrientation });
                    document.Save(outputStream);
                }
                else {
                    var imageResults = results.ImageResults;
                    var content = outputFormat == "json"
                        ? Serialize(new { images = ToImages(imageResults) })
                        : ToText(imageResults);
                    outputStream.Write(new UTF8Encoding(false).GetBytes(content));
                }
                return outputStream;
            } finally {
                foreach(DXImage image in images)
                    image.Dispose();
            }
        }
        #endregion
    }
}
