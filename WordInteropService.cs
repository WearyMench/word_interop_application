using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Diagnostics;
using System.Threading;

namespace WordInteropApp
{
    /// <summary>
    /// Service class for automating Microsoft Word document processing tasks
    /// Uses late binding (dynamic types) for .NET Core compatibility
    /// </summary>
    public class WordInteropService : IDisposable
    {
        private dynamic? _wordApp;
        private bool _disposed = false;
        private const int WdSaveOptionsDoNotSaveChanges = 0;
        private const int WdSaveOptionsSaveChanges = -1;
        private const int WdSaveFormatDocument = 0; // .doc (Word 97-2003)
        private const int WdFormatXMLDocument = 16; // .docx (Word 2007+)
        private const int WdFormatDocumentDefault = 12; // Default format
        private const int WdFindWrapContinue = 1;
        private const int WdReplaceAll = 2;
        private const int WdCollapseEnd = 0;
        private const int WdStatisticPages = 2;
        private const int WdExportFormatPDF = 17;
        private const int WdExportOptimizeForPrint = 0;
        private const int WdExportCreateWordBookmarks = 0;

        /// <summary>
        /// Initializes a new instance of WordInteropService and starts Word application
        /// </summary>
        public WordInteropService()
        {
            try
            {
                Type? wordType = Type.GetTypeFromProgID("Word.Application");
                if (wordType == null)
                    throw new InvalidOperationException("Word.Application type not found. Ensure Microsoft Word is installed.");
                
                _wordApp = Activator.CreateInstance(wordType);
                if (_wordApp != null)
                {
                    _wordApp.Visible = false; // Set to true if you want to see Word during processing
                    _wordApp.DisplayAlerts = 0; // wdAlertsNone - suppress alerts
                    _wordApp.ScreenUpdating = false; // Disable screen updating for better performance
                }
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("Failed to initialize Word application. Ensure Microsoft Word is installed.", ex);
            }
        }

        /// <summary>
        /// Creates a new Word document
        /// </summary>
        /// <param name="content">Initial content to add to the document</param>
        /// <returns>Document object (dynamic)</returns>
        public dynamic CreateDocument(string? content = null)
        {
            if (_wordApp == null)
                throw new InvalidOperationException("Word application is not initialized.");

            dynamic doc = _wordApp.Documents.Add();
            
            if (!string.IsNullOrEmpty(content))
            {
                doc.Content.Text = content;
            }

            return doc;
        }

        /// <summary>
        /// Opens an existing Word document
        /// </summary>
        /// <param name="filePath">Path to the Word document</param>
        /// <param name="readOnly">Whether to open in read-only mode</param>
        /// <returns>Document object (dynamic)</returns>
        public dynamic OpenDocument(string filePath, bool readOnly = false)
        {
            if (_wordApp == null)
                throw new InvalidOperationException("Word application is not initialized.");

            if (!File.Exists(filePath))
                throw new FileNotFoundException($"Document not found: {filePath}");

            dynamic doc = _wordApp.Documents.Open(
                FileName: filePath,
                ReadOnly: readOnly
            );

            return doc;
        }

        /// <summary>
        /// Saves a document to the specified path
        /// </summary>
        /// <param name="document">Document to save</param>
        /// <param name="filePath">Path where to save the document</param>
        /// <param name="format">Save format (if -1, auto-detect from extension)</param>
        public void SaveDocument(dynamic document, string filePath, int format = -1)
        {
            if (document == null)
                throw new ArgumentNullException(nameof(document));

            // Create directory if it doesn't exist
            var directory = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            // Auto-detect format from file extension if not specified
            if (format == -1)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                switch (extension)
                {
                    case ".docx":
                        format = WdFormatXMLDocument; // 16
                        break;
                    case ".doc":
                        format = WdSaveFormatDocument; // 0
                        break;
                    case ".docm":
                        format = 13; // wdFormatXMLDocumentMacroEnabled
                        break;
                    case ".rtf":
                        format = 6; // wdFormatRTF
                        break;
                    case ".txt":
                        format = 2; // wdFormatText
                        break;
                    case ".html":
                    case ".htm":
                        format = 10; // wdFormatHTML
                        break;
                    default:
                        format = WdFormatXMLDocument; // Default to .docx
                        break;
                }
            }

            try
            {
                document.SaveAs2(
                    FileName: filePath,
                    FileFormat: format
                );
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Failed to save document to {filePath}. Error: {ex.Message}", ex);
            }
        }

        /// <summary>
        /// Closes a document
        /// </summary>
        /// <param name="document">Document to close</param>
        /// <param name="saveChanges">Whether to save changes before closing</param>
        public void CloseDocument(dynamic document, bool saveChanges = false)
        {
            if (document == null)
                return;

            try
            {
                document.Close(
                    SaveChanges: saveChanges ? WdSaveOptionsSaveChanges : WdSaveOptionsDoNotSaveChanges
                );
            }
            catch { }
            finally
            {
                try
                {
                    Marshal.ReleaseComObject(document);
                }
                catch { }
            }
        }

        /// <summary>
        /// Gets the text content of a document
        /// </summary>
        /// <param name="document">Document to read</param>
        /// <returns>Text content of the document</returns>
        public string GetDocumentText(dynamic document)
        {
            if (document == null)
                throw new ArgumentNullException(nameof(document));

            return document.Content.Text;
        }

        /// <summary>
        /// Replaces text in a document
        /// </summary>
        /// <param name="document">Document to modify</param>
        /// <param name="findText">Text to find</param>
        /// <param name="replaceText">Text to replace with</param>
        /// <param name="matchCase">Whether to match case</param>
        /// <param name="matchWholeWord">Whether to match whole words only</param>
        /// <returns>Number of replacements made</returns>
        public int ReplaceText(dynamic document, string findText, string replaceText, 
            bool matchCase = false, bool matchWholeWord = false)
        {
            if (document == null)
                throw new ArgumentNullException(nameof(document));

            dynamic find = document.Content.Find;
            find.ClearFormatting();
            find.Text = findText;
            find.Replacement.Text = replaceText;
            find.MatchCase = matchCase;
            find.MatchWholeWord = matchWholeWord;
            find.Forward = true;
            find.Wrap = WdFindWrapContinue;
            find.Format = false;

            return find.Execute(Replace: WdReplaceAll) ? 1 : 0;
        }

        /// <summary>
        /// Inserts text at a specific position in the document
        /// </summary>
        /// <param name="document">Document to modify</param>
        /// <param name="text">Text to insert</param>
        /// <param name="position">Position to insert at (0-based)</param>
        public void InsertText(dynamic document, string text, int position = -1)
        {
            if (document == null)
                throw new ArgumentNullException(nameof(document));

            dynamic range;
            if (position >= 0 && position < document.Content.Text.Length)
            {
                range = document.Range(position, position);
            }
            else
            {
                range = document.Content;
                range.Collapse(WdCollapseEnd);
            }

            range.Text = text;
        }

        /// <summary>
        /// Applies formatting to text in a document
        /// </summary>
        /// <param name="document">Document to format</param>
        /// <param name="findText">Text to format</param>
        /// <param name="fontName">Font name</param>
        /// <param name="fontSize">Font size</param>
        /// <param name="bold">Bold formatting</param>
        /// <param name="italic">Italic formatting</param>
        public void FormatText(dynamic document, string findText, 
            string? fontName = null, float? fontSize = null, 
            bool? bold = null, bool? italic = null)
        {
            if (document == null)
                throw new ArgumentNullException(nameof(document));

            if (string.IsNullOrEmpty(findText))
                return;

            try
            {
                dynamic find = document.Content.Find;
                find.ClearFormatting();
                find.Text = findText;
                find.Forward = true;
                find.Wrap = 0; // wdFindStop - stop at end of document to avoid infinite loops
                find.Format = false;

                // Limit iterations to prevent infinite loops
                int maxIterations = 1000;
                int iterationCount = 0;

                while (iterationCount < maxIterations)
                {
                    bool found = find.Execute();
                    if (!found)
                        break;

                    try
                    {
                        dynamic range = find.Parent;
                        if (!string.IsNullOrEmpty(fontName))
                            range.Font.Name = fontName;
                        if (fontSize.HasValue)
                            range.Font.Size = fontSize.Value;
                        if (bold.HasValue)
                            range.Font.Bold = bold.Value ? 1 : 0;
                        if (italic.HasValue)
                            range.Font.Italic = italic.Value ? 1 : 0;
                    }
                    catch
                    {
                        // Continue to next match if formatting fails
                    }

                    iterationCount++;
                }
            }
            catch (Exception ex)
            {
                // Log error but don't throw - formatting is not critical
                System.Diagnostics.Debug.WriteLine($"Error formatting text: {ex.Message}");
            }
        }

        /// <summary>
        /// Gets the number of pages in a document
        /// </summary>
        /// <param name="document">Document to check</param>
        /// <returns>Number of pages</returns>
        public int GetPageCount(dynamic document)
        {
            if (document == null)
                throw new ArgumentNullException(nameof(document));

            return document.ComputeStatistics(WdStatisticPages);
        }

        /// <summary>
        /// Exports document to PDF
        /// </summary>
        /// <param name="document">Document to export</param>
        /// <param name="pdfPath">Path for the PDF file</param>
        public void ExportToPdf(dynamic document, string pdfPath)
        {
            if (document == null)
                throw new ArgumentNullException(nameof(document));

            // Create directory if it doesn't exist
            var directory = Path.GetDirectoryName(pdfPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            document.ExportAsFixedFormat(
                OutputFileName: pdfPath,
                ExportFormat: WdExportFormatPDF,
                OpenAfterExport: false,
                OptimizeFor: WdExportOptimizeForPrint,
                BitmapMissingFonts: true,
                DocStructureTags: true,
                CreateBookmarks: WdExportCreateWordBookmarks
            );
        }

        /// <summary>
        /// Disposes resources and closes Word application
        /// </summary>
        public void Dispose()
        {
            Dispose(true);
            GC.SuppressFinalize(this);
        }

        protected virtual void Dispose(bool disposing)
        {
            if (!_disposed && disposing)
            {
                CleanupWordApplication();
                _disposed = true;
            }
        }

        private void CleanupWordApplication()
        {
            if (_wordApp == null)
                return;

            try
            {
                // Try to close documents gracefully
                try
                {
                    dynamic documents = _wordApp.Documents;
                    int count = 0;
                    try
                    {
                        count = documents.Count;
                    }
                    catch { }

                    // Close documents in reverse order
                    for (int i = count; i >= 1; i--)
                    {
                        try
                        {
                            dynamic doc = documents[i];
                            doc.Close(SaveChanges: WdSaveOptionsDoNotSaveChanges);
                            Marshal.ReleaseComObject(doc);
                        }
                        catch { }
                    }
                    
                    try
                    {
                        Marshal.ReleaseComObject(documents);
                    }
                    catch { }
                }
                catch { }

                // Try to quit Word gracefully
                try
                {
                    _wordApp.Quit(SaveChanges: WdSaveOptionsDoNotSaveChanges);
                }
                catch { }

                // Release COM object
                try
                {
                    Marshal.ReleaseComObject(_wordApp);
                }
                catch { }
            }
            catch { }
            finally
            {
                _wordApp = null;
                
                // Force garbage collection
                try
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                }
                catch { }

                // Wait a bit for Word to close
                Thread.Sleep(500);

                // Force kill any remaining Word processes
                KillWordProcesses();
            }
        }

        private static void KillWordProcesses()
        {
            try
            {
                Process[] wordProcesses = Process.GetProcessesByName("WINWORD");
                foreach (Process process in wordProcesses)
                {
                    try
                    {
                        if (!process.HasExited)
                        {
                            process.Kill();
                            process.WaitForExit(2000); // Wait up to 2 seconds
                        }
                        process.Dispose();
                    }
                    catch { }
                }
            }
            catch { }
        }

        ~WordInteropService()
        {
            Dispose(false);
        }
    }
}
