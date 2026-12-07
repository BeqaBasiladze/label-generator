using System;
using System.IO;
using System.Runtime.InteropServices;

namespace TrackingDocGenerator.Services
{
    public class PrinterService
    {
        private const int WdAlertsNone = 0;
        private const int WdDoNotSaveChanges = 0;

        /// <summary>
        /// Prints a .docx file on the default printer with Microsoft Word.
        /// Word runs hidden with its dialogs turned off: label sheets have no page margins,
        /// and the "margins outside the printable area" question would otherwise block printing.
        /// </summary>
        public void Print(string docxPath)
        {
            if (string.IsNullOrEmpty(docxPath) || !File.Exists(docxPath))
                throw new FileNotFoundException("The document to print was not found.", docxPath);

            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
                throw new InvalidOperationException("Microsoft Word is required for printing, but it is not installed.");

            dynamic word = null;
            try
            {
                word = Activator.CreateInstance(wordType);
                word.Visible = false;
                word.DisplayAlerts = WdAlertsNone;

                dynamic document = word.Documents.Open(Path.GetFullPath(docxPath), false, true); // ConfirmConversions, ReadOnly
                try
                {
                    document.PrintOut(false); // Background = false: wait until the job is sent to the printer
                }
                finally
                {
                    document.Close(WdDoNotSaveChanges);
                }
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException("Word could not print the document: " + ex.Message, ex);
            }
            finally
            {
                if (word != null)
                {
                    word.Quit(WdDoNotSaveChanges);
                    Marshal.ReleaseComObject(word);
                }
            }
        }
    }
}
