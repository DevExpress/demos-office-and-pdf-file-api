using System.Drawing;
using DevExpress.Docs.Barcode;
using DevExpress.Drawing;

internal static class Program {
    const string DefaultData = "Code39 ext: !@#$%";
    const string OutputDirectoryName = "Output";
    const string OutputFileName = "code39-extended.png";

    static int Main() {
        try {
            var options = new Code39ExtendedOptions {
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
