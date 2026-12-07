using System;
using System.Diagnostics;
using System.IO;

namespace TrackingDocGenerator.Services
{
    public class PrinterService
    {
        /// <summary>
        /// Sends a .docx file to the default printer through the program
        /// associated with .docx files (usually Microsoft Word).
        /// </summary>
        public void Print(string docxPath)
        {
            if (string.IsNullOrEmpty(docxPath) || !File.Exists(docxPath))
                throw new FileNotFoundException("The document to print was not found.", docxPath);

            var info = new ProcessStartInfo
            {
                Verb = "Print",
                FileName = docxPath,
                UseShellExecute = true,
                CreateNoWindow = true,
                WindowStyle = ProcessWindowStyle.Hidden
            };

            try
            {
                using (var process = new Process { StartInfo = info })
                {
                    // Start() returns false when an already running Word instance handles the request.
                    if (process.Start())
                        process.WaitForExit(10000);
                }
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    "Printing failed. Make sure Microsoft Word (or another program that can print .docx files) is installed.", ex);
            }
        }
    }
}
