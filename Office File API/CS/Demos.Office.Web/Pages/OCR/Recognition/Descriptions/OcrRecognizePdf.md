This module uses the **DevExpress OCR engine (OcrEngine)** and the **New DevExpress PDF Document API (PdfDocument)** to recognize text in PDF documents. You can process the predefined sample file or supply your own document. To do the latter, select **Upload a File** in the file selection drop-down menu.

In the **Recognition Mode** drop-down menu, select whether to recognize **Rendered pages** (works for any PDF) or only **Embedded images** (scanned documents). Use the **Pages** and **Custom Page Range** settings to specify the pages to process. Select **Detect page orientation** to automatically detect and correct page rotation before recognition.

Use the **Recognize and export to...** drop-down button to select the output format, process the document, and download the result:

* **PDF** - a searchable PDF document that contains the processed pages and an invisible layer with the recognized text.
* **TXT** - recognized text as a plain text file.
* **JSON** - recognized text fragments with words, confidence values, and bounds (in PDF points).
