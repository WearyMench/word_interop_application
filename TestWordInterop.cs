using System;

namespace WordInteropApp
{
    /// <summary>
    /// Simple test to diagnose Word Interop issues
    /// </summary>
    public class TestWordInterop
    {
        public static void RunDiagnostic()
        {
            Console.WriteLine("Word Interop Diagnostic Test");
            Console.WriteLine("============================");
            Console.WriteLine();

            try
            {
                Console.WriteLine("Step 1: Checking if Word.Application ProgID is available...");
                Type? wordType = Type.GetTypeFromProgID("Word.Application");
                
                if (wordType == null)
                {
                    Console.WriteLine("ERROR: Word.Application type not found!");
                    Console.WriteLine("Please ensure Microsoft Word is installed on this system.");
                    return;
                }
                
                Console.WriteLine($"SUCCESS: Found Word.Application type: {wordType.FullName}");
                Console.WriteLine();

                Console.WriteLine("Step 2: Attempting to create Word Application instance...");
                object? wordApp = Activator.CreateInstance(wordType);
                
                if (wordApp == null)
                {
                    Console.WriteLine("ERROR: Failed to create Word Application instance!");
                    return;
                }
                
                Console.WriteLine("SUCCESS: Word Application instance created");
                Console.WriteLine();

                Console.WriteLine("Step 3: Testing basic Word operations...");
                dynamic word = wordApp;
                
                // Test setting Visible property
                word.Visible = false;
                Console.WriteLine("SUCCESS: Set Visible property");

                // Test accessing Documents collection
                dynamic documents = word.Documents;
                Console.WriteLine($"SUCCESS: Accessed Documents collection (Count: {documents.Count})");

                // Test creating a document
                dynamic doc = documents.Add();
                Console.WriteLine("SUCCESS: Created a new document");

                // Test setting document content
                doc.Content.Text = "Test document created successfully!";
                Console.WriteLine("SUCCESS: Set document content");

                // Test closing document
                doc.Close(SaveChanges: 0); // 0 = wdDoNotSaveChanges
                Console.WriteLine("SUCCESS: Closed document");

                // Test quitting Word
                word.Quit(SaveChanges: 0);
                // Release COM objects
                System.Runtime.InteropServices.Marshal.ReleaseComObject(documents);
                System.Runtime.InteropServices.Marshal.ReleaseComObject(word);
                
                Console.WriteLine("SUCCESS: Quit Word application");
                Console.WriteLine();

                Console.WriteLine("========================================");
                Console.WriteLine("ALL TESTS PASSED!");
                Console.WriteLine("Word Interop is working correctly.");
                Console.WriteLine("========================================");
            }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                Console.WriteLine($"COM ERROR: {ex.Message}");
                Console.WriteLine($"Error Code: 0x{ex.ErrorCode:X8}");
                Console.WriteLine();
                Console.WriteLine("Possible causes:");
                Console.WriteLine("1. Microsoft Word is not installed");
                Console.WriteLine("2. Word is not properly registered in COM");
                Console.WriteLine("3. Permission issues");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"ERROR: {ex.GetType().Name}");
                Console.WriteLine($"Message: {ex.Message}");
                Console.WriteLine($"Stack Trace: {ex.StackTrace}");
                if (ex.InnerException != null)
                {
                    Console.WriteLine($"Inner Exception: {ex.InnerException.Message}");
                }
            }
        }
    }
}
