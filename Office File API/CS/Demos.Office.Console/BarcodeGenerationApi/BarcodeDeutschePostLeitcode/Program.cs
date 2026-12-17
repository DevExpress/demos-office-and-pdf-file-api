using System.Drawing;
using DevExpress.Docs.Barcode;
using DevExpress.Drawing;

internal static class Program {
    const string DefaultData = "1234567890123";
    const string OutputDirectoryName = "Output";
    const string OutputFileName = "deutsche-post-leitcode.png";

    static int Main() {
        try {
            var options = new DeutschePostLeitcodeOptions {
                BackColor = Color.White,
                ForeColor = Color.Black,
                ShowText = false
            };
            var outputDirectory = Path.Combine(AppContext.BaseDirectory, OutputDirectoryName);
            Directory.CreateDirectory(outputDirectory);
            var outputPath = Path.Combine(outputDirectory, OutputFileName);
            using(var stream = File.Create(outputPath))
            using(var generator = new BarcodeGenerator(options))
                generator.Export(DefaultData, stream, DXImageFormat.Png);
            Console.WriteLine($"Created {outputPath}");
            return 0;
        }
        catch(Exception exception) {
            Console.Error.WriteLine(exception);
            return 1;
        }
    }
}
