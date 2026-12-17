This module uses the **DevExpress OCR engine (OcrEngine)** to recognize text in images (PNG, JPEG, BMP, TIFF). You can process the predefined sample file or supply your own images. To do the latter, select **Upload a File** in the file selection drop-down menu.

Use the **Detect page orientation** option to automatically detect and correct the image rotation before recognition. Use the **Recognize and export to...** drop-down button to select the output format and download the result:

* **PDF** - a searchable PDF document with one page for each image: the original image and an invisible layer with the recognized text.
* **TXT** - recognized text as a plain text file.
* **JSON** - recognized text fragments for each image, with words, confidence values, and bounds (in image pixels).
