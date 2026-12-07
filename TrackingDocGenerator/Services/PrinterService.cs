using System;
using System.Drawing.Printing;

namespace TrackingDocGenerator.Services
{
    public class PrinterService
    {
        // Virtual printers that open a "Save as" window: hidden Word would wait for it forever.
        private static readonly string[] VirtualPrinterMarks = { "PDF", "XPS", "OneNote", "Fax" };

        /// <summary>
        /// Prints a .docx file on the default printer with Microsoft Word, at 100% scale.
        /// </summary>
        public void Print(string docxPath)
        {
            string printer = new PrinterSettings().PrinterName; // the Windows default printer
            if (string.IsNullOrEmpty(printer))
                throw new InvalidOperationException("No printer is installed on this computer. Use the PDF button instead.");

            foreach (string mark in VirtualPrinterMarks)
            {
                if (printer.IndexOf(mark, StringComparison.OrdinalIgnoreCase) >= 0)
                    throw new InvalidOperationException(
                        $"The default printer is \"{printer}\", which does not print on paper. " +
                        "Make a real printer the default in Windows settings, or use the PDF button.");
            }

            // Background = false: wait until the job is sent to the printer.
            WordAutomation.WithDocument(docxPath, document => document.PrintOut(false));
        }
    }
}
