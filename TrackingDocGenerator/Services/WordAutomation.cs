using System;
using System.IO;
using System.Runtime.InteropServices;

namespace TrackingDocGenerator.Services
{
    /// <summary>
    /// Opens a .docx in a hidden Microsoft Word instance, runs an action on it and closes Word.
    /// Word's dialogs are turned off, so nothing can block the app while Word is invisible.
    /// </summary>
    internal static class WordAutomation
    {
        private const int WdAlertsNone = 0;
        private const int WdDoNotSaveChanges = 0;

        public static void WithDocument(string docxPath, Action<dynamic> action)
        {
            if (string.IsNullOrEmpty(docxPath) || !File.Exists(docxPath))
                throw new FileNotFoundException("The document was not found.", docxPath);

            Type wordType = Type.GetTypeFromProgID("Word.Application");
            if (wordType == null)
                throw new InvalidOperationException("Microsoft Word is required, but it is not installed.");

            // Kept as object, not dynamic: a dynamic call on Word after Quit() fails with an RPC error.
            object wordObject = null;
            try
            {
                wordObject = Activator.CreateInstance(wordType);
                dynamic word = wordObject;
                word.Visible = false;
                word.DisplayAlerts = WdAlertsNone;

                dynamic document = word.Documents.Open(Path.GetFullPath(docxPath), false, true); // ConfirmConversions, ReadOnly
                try
                {
                    action(document);
                }
                finally
                {
                    document.Close(WdDoNotSaveChanges);
                }
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException("Word could not process the document: " + ex.Message, ex);
            }
            finally
            {
                if (wordObject != null)
                {
                    try
                    {
                        ((dynamic)wordObject).Quit(WdDoNotSaveChanges);
                    }
                    catch (COMException)
                    {
                        // Word has already exited; nothing left to close.
                    }
                    Marshal.ReleaseComObject(wordObject);
                }
            }
        }
    }
}
