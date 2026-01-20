using System;
using System.IO;

namespace WordInteropApp
{
    class Program
    {
        static void Main(string[] args)
        {
            // Setup console cancel handler
            Console.CancelKeyPress += (sender, e) =>
            {
                e.Cancel = true;
                Console.WriteLine("\n\nCancelling... Cleaning up Word processes...");
                CleanupAllWordProcesses();
                Environment.Exit(0);
            };

            // Run diagnostic test first if requested
            if (args.Length > 0 && args[0].ToLower() == "test")
            {
                try
                {
                    TestWordInterop.RunDiagnostic();
                }
                finally
                {
                    CleanupAllWordProcesses();
                }
                Console.WriteLine("\nPress any key to exit...");
                try
                {
                    Console.ReadKey();
                }
                catch (InvalidOperationException)
                {
                    // Console input not available, just exit
                }
                return;
            }

            Console.WriteLine("Word Interop Application");
            Console.WriteLine("========================");
            Console.WriteLine();
            Console.WriteLine("Tip: Run with 'test' argument to diagnose issues: dotnet run -- test");
            Console.WriteLine("Press Ctrl+C to cancel and exit safely");
            Console.WriteLine();

            try
            {
                // Example 1: Create a new document
                Console.WriteLine("Example 1: Creating a new document...");
                CreateNewDocumentExample();

                // Example 2: Process an existing document
                Console.WriteLine("\nExample 2: Processing an existing document...");
                ProcessExistingDocumentExample();

                // Example 3: Text replacement and formatting
                Console.WriteLine("\nExample 3: Text replacement and formatting...");
                TextReplacementExample();

                // Example 4: Export to PDF
                Console.WriteLine("\nExample 4: Exporting document to PDF...");
                ExportToPdfExample();

                Console.WriteLine("\nAll examples completed successfully!");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"\nError: {ex.Message}");
                if (ex.InnerException != null)
                {
                    Console.WriteLine($"Inner Exception: {ex.InnerException.Message}");
                }
                Console.WriteLine("\nRun 'dotnet run -- test' to diagnose the issue.");
            }
            finally
            {
                // Always cleanup Word processes
                CleanupAllWordProcesses();
            }

            Console.WriteLine("\nPress any key to exit...");
            try
            {
                Console.ReadKey();
            }
            catch (InvalidOperationException)
            {
                // Console input not available, just exit
            }
        }

        static void CleanupAllWordProcesses()
        {
            try
            {
                System.Diagnostics.Process[] wordProcesses = System.Diagnostics.Process.GetProcessesByName("WINWORD");
                if (wordProcesses.Length > 0)
                {
                    Console.WriteLine($"Cleaning up {wordProcesses.Length} Word process(es)...");
                    foreach (System.Diagnostics.Process process in wordProcesses)
                    {
                        try
                        {
                            if (!process.HasExited)
                            {
                                process.Kill();
                            }
                            process.Dispose();
                        }
                        catch { }
                    }
                    System.Threading.Thread.Sleep(500);
                }
            }
            catch { }
        }

        static void CreateNewDocumentExample()
        {
            WordInteropService? wordService = null;
            dynamic? doc = null;
            try
            {
                Console.WriteLine("  Initializing Word...");
                wordService = new WordInteropService();

                Console.WriteLine("  Creating document...");
                doc = wordService.CreateDocument("Hello, World!\n\nThis is a sample document created using Word Interop.");

                Console.WriteLine("  Adding content...");
                // Add more content
                wordService.InsertText(doc, "\n\nThis text was inserted programmatically.");

                Console.WriteLine("  Formatting text...");
                // Format some text (with error handling)
                try
                {
                    wordService.FormatText(doc, "Hello, World!", fontName: "Arial", fontSize: 16, bold: true);
                    Console.WriteLine("  ✓ Formatting completed");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  ⚠ Formatting warning: {ex.Message} (continuing...)");
                }

                Console.WriteLine("  Saving document...");
                // Save the document
                var outputPath = Path.Combine(Directory.GetCurrentDirectory(), "Output", "NewDocument.docx");
                wordService.SaveDocument(doc, outputPath);
                wordService.CloseDocument(doc, saveChanges: false);
                doc = null;

                Console.WriteLine($"  ✓ Document created and saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  ✗ Error in CreateNewDocumentExample: {ex.Message}");
                throw;
            }
            finally
            {
                if (doc != null)
                {
                    try
                    {
                        if (wordService != null)
                            wordService.CloseDocument(doc, saveChanges: false);
                    }
                    catch { }
                }
                wordService?.Dispose();
            }
        }

        static void ProcessExistingDocumentExample()
        {
            var samplePath = Path.Combine(Directory.GetCurrentDirectory(), "Output", "SampleDocument.docx");
            WordInteropService? wordService = null;
            dynamic? doc = null;
            dynamic? sampleDoc = null;

            try
            {
                wordService = new WordInteropService();

                // Create sample document if it doesn't exist
                if (!File.Exists(samplePath))
                {
                    sampleDoc = wordService.CreateDocument(
                        "This is a sample document.\n\n" +
                        "It contains multiple paragraphs.\n\n" +
                        "We will process this document programmatically."
                    );
                    wordService.SaveDocument(sampleDoc, samplePath);
                    wordService.CloseDocument(sampleDoc, saveChanges: false);
                    sampleDoc = null;
                }

                // Open and process the document
                doc = wordService.OpenDocument(samplePath);
                var text = wordService.GetDocumentText(doc);
                var pageCount = wordService.GetPageCount(doc);

                Console.WriteLine($"Document opened: {samplePath}");
                Console.WriteLine($"Page count: {pageCount}");
                Console.WriteLine($"Document preview (first 100 chars): {text.Substring(0, Math.Min(100, text.Length))}...");

                wordService.CloseDocument(doc, saveChanges: false);
                doc = null;
            }
            finally
            {
                if (sampleDoc != null)
                {
                    try
                    {
                        if (wordService != null)
                            wordService.CloseDocument(sampleDoc, saveChanges: false);
                    }
                    catch { }
                }
                if (doc != null)
                {
                    try
                    {
                        if (wordService != null)
                            wordService.CloseDocument(doc, saveChanges: false);
                    }
                    catch { }
                }
                wordService?.Dispose();
            }
        }

        static void TextReplacementExample()
        {
            var docPath = Path.Combine(Directory.GetCurrentDirectory(), "Output", "ReplacementExample.docx");
            WordInteropService? wordService = null;
            dynamic? doc = null;

            try
            {
                wordService = new WordInteropService();

                // Create a document with placeholder text
                doc = wordService.CreateDocument(
                    "Dear [Name],\n\n" +
                    "Thank you for your interest in [Product].\n\n" +
                    "We are pleased to inform you that [Product] is now available.\n\n" +
                    "Best regards,\n[Company]"
                );

                // Replace placeholders
                wordService.ReplaceText(doc, "[Name]", "John Doe");
                wordService.ReplaceText(doc, "[Product]", "Word Interop Application");
                wordService.ReplaceText(doc, "[Company]", "Your Company Name");

                // Format the document (with error handling)
                try
                {
                    wordService.FormatText(doc, "Dear", fontSize: 12, bold: true);
                    wordService.FormatText(doc, "Best regards,", fontSize: 12, bold: true);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  ⚠ Formatting warning: {ex.Message} (continuing...)");
                }

                wordService.SaveDocument(doc, docPath);
                wordService.CloseDocument(doc, saveChanges: false);
                doc = null;

                Console.WriteLine($"Document with replacements saved to: {docPath}");
            }
            finally
            {
                if (doc != null)
                {
                    try
                    {
                        if (wordService != null)
                            wordService.CloseDocument(doc, saveChanges: false);
                    }
                    catch { }
                }
                wordService?.Dispose();
            }
        }

        static void ExportToPdfExample()
        {
            var docPath = Path.Combine(Directory.GetCurrentDirectory(), "Output", "PdfExportSource.docx");
            var pdfPath = Path.Combine(Directory.GetCurrentDirectory(), "Output", "ExportedDocument.pdf");
            WordInteropService? wordService = null;
            dynamic? doc = null;

            try
            {
                wordService = new WordInteropService();

                // Create a document to export
                doc = wordService.CreateDocument(
                    "Document Title\n\n" +
                    "This is a sample document that will be exported to PDF.\n\n" +
                    "The PDF export feature allows you to convert Word documents to PDF format programmatically.\n\n" +
                    "This is useful for generating reports, invoices, and other documents that need to be distributed in PDF format."
                );

                // Format the title (with error handling)
                try
                {
                    wordService.FormatText(doc, "Document Title", fontSize: 18, bold: true);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  ⚠ Formatting warning: {ex.Message} (continuing...)");
                }

                // Save as Word document first
                wordService.SaveDocument(doc, docPath);

                // Export to PDF
                wordService.ExportToPdf(doc, pdfPath);

                wordService.CloseDocument(doc, saveChanges: false);
                doc = null;

                Console.WriteLine($"PDF exported to: {pdfPath}");
            }
            finally
            {
                if (doc != null)
                {
                    try
                    {
                        if (wordService != null)
                            wordService.CloseDocument(doc, saveChanges: false);
                    }
                    catch { }
                }
                wordService?.Dispose();
            }
        }
    }
}
