using System.IO;

namespace TrackingDocGenerator.Services
{
    public class PdfExporter
    {
        private const int WdExportFormatPdf = 17;
        private const bool OpenAfterExport = false;
        private const int WdExportOptimizeForPrint = 0;

        /// <summary>
        /// Saves a .docx as a PDF with Microsoft Word. The PDF keeps the exact label positions,
        /// as long as it is printed at "Actual size" (100%), not "Fit to page".
        /// </summary>
        public void Export(string docxPath, string pdfPath)
        {
            string fullPdfPath = Path.GetFullPath(pdfPath);
            WordAutomation.WithDocument(docxPath, document =>
                document.ExportAsFixedFormat(fullPdfPath, WdExportFormatPdf, OpenAfterExport, WdExportOptimizeForPrint));
        }
    }
}
